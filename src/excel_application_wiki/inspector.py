from __future__ import annotations

import collections
import datetime as dt
from pathlib import Path
from typing import Any

from .chart_cache import VALUE_CONTAINER_KINDS, parse_chart_cache, parse_chart_source
from .drawing_text import DrawingTextLimits, collect_shape_text_objects, parse_diagram_data
from .exceptions import ExcelWikiError
from .features import (
    load_persons,
    parse_connections,
    parse_external_link,
    parse_named_extension_part,
    parse_pivot_cache_definition,
    parse_pivot_table,
    parse_query_table,
    parse_sparkline_group,
    parse_threaded_comments,
)
from .formula import analyze_formula, translate_formula
from .metadata import parse_sheet_metadata, resolve_metadata_index
from .models import Diagnostic, InspectionOptions, Relationship
from .namespaces import relationship_kind
from .package import OOXMLPackage
from .power_query import analyze_data_model, analyze_power_query
from .redaction import redact_external_target
from .structured import resolve_structured_reference
from .styles import StyleTable, excel_serial_to_iso, parse_theme_colors
from .xmlutil import (
    all_text,
    attr_by_local_name,
    bool_attr,
    column_index_to_letters,
    int_attr,
    local_name,
    make_dimension,
    namespace_uri,
    parse_range,
    safe_iterparse,
    split_cell_reference,
    text_runs,
)

_FEATURE_TRUNCATION_KEYS = (
    "rows_with_metadata",
    "columns",
    "selections",
    "merged_cells",
    "hyperlinks",
    "data_validations",
    "conditional_formatting",
    "sparklines",
    "table_relationships",
    "drawing_relationships",
    "drawing_anchors",
    "drawing_references",
    "chart_relationships",
    "legacy_drawing_relationships",
)


def _empty_truncation_state() -> dict[str, bool]:
    return {
        "cells": False,
        "formulas": False,
        "drawing_text": False,
        "smartart_text": False,
        **{key: False for key in _FEATURE_TRUNCATION_KEYS},
    }


class WorkbookInspector:
    """Parse an OOXML workbook into a deterministic inspection document."""

    schema_version = "1.1"

    def __init__(
        self,
        workbook: str | Path,
        *,
        options: InspectionOptions | None = None,
    ) -> None:
        self.path = Path(workbook)
        self.options = options or InspectionOptions()
        self.diagnostics: list[Diagnostic] = []

    def inspect(self) -> dict[str, Any]:
        with OOXMLPackage(
            self.path,
            limits=self.options.limits,
            diagnostics=self.diagnostics,
        ) as package:
            workbook_part = package.office_document_part()
            workbook = self._parse_workbook(package, workbook_part)
            style_table = self._load_styles(package, workbook_part)
            shared_strings = self._load_shared_strings(package, workbook_part)
            persons = load_persons(package, workbook_part)
            workbook["persons"] = list(persons.values())
            sheets: list[dict[str, Any]] = []
            for sheet_meta in workbook["sheets"]:
                if not sheet_meta.get("part") or not package.has_part(sheet_meta["part"]):
                    sheets.append(self._missing_sheet_summary(sheet_meta))
                    continue
                try:
                    if sheet_meta["type"] == "worksheet":
                        sheets.append(
                            self._parse_worksheet(
                                package,
                                sheet_meta,
                                shared_strings,
                                style_table,
                                date1904=workbook["properties"]["date1904"],
                                defined_names=workbook.get("defined_names", []),
                                persons=persons,
                                metadata=workbook.get("metadata"),
                            )
                        )
                    else:
                        sheets.append(self._parse_non_worksheet(package, sheet_meta))
                except ExcelWikiError as exc:
                    self.diagnostics.append(
                        Diagnostic(
                            "error",
                            exc.code,
                            exc.message,
                            part=sheet_meta.get("part"),
                            location={"sheet": sheet_meta.get("name")},
                            details=exc.details,
                        )
                    )
                    failed = self._missing_sheet_summary(sheet_meta)
                    failed["parse_error"] = exc.as_dict()
                    sheets.append(failed)

            relationships = [self._relationship_record(rel) for rel in package.all_relationships()]
            parts = package.list_parts(include_hashes=self.options.include_part_hashes)
            unknown_inventory = self._build_unknown_inventory(parts, relationships)
            format_summary = self._format_summary(package, workbook, workbook_part, parts, relationships)
            extension_features: list[dict[str, Any]] = []
            for relationship in package.all_relationships():
                kind = relationship_kind(relationship.type)
                if kind not in {"slicer", "slicer_cache", "timeline", "timeline_cache"}:
                    continue
                try:
                    extension_features.append(parse_named_extension_part(package, relationship, kind=kind))
                except ExcelWikiError as exc:
                    self.diagnostics.append(
                        Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                    )
            integrations = {
                "connections": workbook.get("connections", []),
                "external_links": workbook.get("external_links", []),
                "pivot_caches": workbook.get("pivot_caches", []),
                "extensions": extension_features,
            }
            integrations["power_query"] = analyze_power_query(package, parts, integrations["connections"])
            integrations["data_model"] = analyze_data_model(package, parts)
            feature_coverage = self._feature_coverage(
                parts,
                relationships,
                sheets,
                integrations=integrations,
                workbook=workbook,
            )
            drawing_state = feature_coverage["drawings"]["state"]
            chart_cache_state = feature_coverage["charts"]["serialized_cache_values"]
            incomplete_feature_states = {
                "not_parsed",
                "partially_parsed_with_errors",
                "parsed_with_truncation",
            }
            inspection_partial = any(d.severity == "error" for d in self.diagnostics) or any(
                feature_coverage[name]["state"] in incomplete_feature_states
                for name in ("charts", "drawings", "images", "smartart")
            )
            result = {
                "schema_version": self.schema_version,
                "status": "partial" if inspection_partial else "ok",
                "generated_at": dt.datetime.now(dt.timezone.utc).isoformat(),
                "inspection_options": self.options.as_dict(),
                "source": package.source_metadata(),
                "format": format_summary,
                "package": {
                    "part_count": len(parts),
                    "relationship_count": len(relationships),
                    "parts": parts,
                    "relationships": relationships,
                    "unknown_inventory": unknown_inventory,
                },
                "workbook": workbook,
                "styles": {
                    "part": workbook.get("styles_part"),
                    "theme_part": workbook.get("theme_part"),
                    **style_table.summary(),
                },
                "shared_strings": {
                    "part": workbook.get("shared_strings_part"),
                    "count": len(shared_strings),
                },
                "sheets": sheets,
                "integrations": integrations,
                "feature_coverage": feature_coverage,
                "diagnostics": [diagnostic.as_dict() for diagnostic in self.diagnostics],
                "analysis_scope": {
                    "static_structure": "parsed",
                    "formula_execution": "not_executed",
                    "external_data_refresh": "not_executed",
                    "vba_execution": "not_executed",
                    "runtime_behavior": "partially_inferred",
                    "power_query_execution": "not_executed",
                    "data_model_refresh": "not_executed",
                    "drawing_text": (
                        "not_present"
                        if drawing_state == "not_present"
                        else (
                            "parsed_without_ocr"
                            if drawing_state == "parsed_anchors_and_text"
                            else "partially_parsed_without_ocr"
                        )
                    ),
                    "smartart_layout": "not_rendered",
                    "chart_cache": (
                        "all_serialized_values_preserved"
                        if chart_cache_state == "parsed_complete"
                        else chart_cache_state
                    ),
                },
            }
            return result

    def overview(self) -> dict[str, Any]:
        result = self.inspect()
        return {
            "schema_version": result["schema_version"],
            "status": result["status"],
            "source": result["source"],
            "format": result["format"],
            "workbook": {
                "sheet_count": len(result["workbook"]["sheets"]),
                "defined_name_count": len(result["workbook"]["defined_names"]),
                "date1904": result["workbook"]["properties"]["date1904"],
            },
            "sheets": [
                {
                    "name": sheet["name"],
                    "type": sheet["type"],
                    "state": sheet["state"],
                    "declared_dimension": sheet.get("declared_dimension"),
                    "observed_dimension": sheet.get("observed_dimension"),
                    "cell_count": sheet.get("statistics", {}).get("cell_count", 0),
                    "formula_count": sheet.get("statistics", {}).get("formula_count", 0),
                    "table_count": len(sheet.get("tables", [])),
                    "chart_count": len(sheet.get("charts", [])),
                    "validation_count": len(sheet.get("data_validations", [])),
                }
                for sheet in result["sheets"]
            ],
            "diagnostics": result["diagnostics"],
        }

    def _parse_workbook(self, package: OOXMLPackage, workbook_part: str) -> dict[str, Any]:
        root = package.parse_xml(workbook_part)
        rel_map = {relationship.id: relationship for relationship in package.relationships(workbook_part)}
        properties = {
            "date1904": False,
            "code_name": None,
            "default_theme_version": None,
        }
        workbook_views: list[dict[str, Any]] = []
        sheets: list[dict[str, Any]] = []
        defined_names: list[dict[str, Any]] = []
        calc_properties: dict[str, Any] = {}
        workbook_protection: dict[str, Any] | None = None
        pivot_caches: list[dict[str, Any]] = []

        for child in root:
            name = local_name(child.tag)
            if name == "workbookPr":
                properties = {
                    "date1904": bool_attr(child.attrib.get("date1904")),
                    "code_name": child.attrib.get("codeName"),
                    "default_theme_version": int_attr(child.attrib.get("defaultThemeVersion")),
                }
            elif name == "bookViews":
                workbook_views = [dict(view.attrib) for view in child]
            elif name == "sheets":
                for index, sheet in enumerate(child):
                    if local_name(sheet.tag) != "sheet":
                        continue
                    rel_id = attr_by_local_name(sheet, "id")
                    relationship = rel_map.get(rel_id)
                    rel_kind = relationship_kind(relationship.type) if relationship else "unknown"
                    sheet_type = {
                        "worksheet": "worksheet",
                        "chartsheet": "chartsheet",
                        "dialogsheet": "dialogsheet",
                        "macrosheet": "macrosheet",
                    }.get(rel_kind, "unknown")
                    sheets.append(
                        {
                            "name": sheet.attrib.get("name", f"Sheet{index + 1}"),
                            "order": index,
                            "sheet_id": sheet.attrib.get("sheetId"),
                            "relationship_id": rel_id,
                            "relationship_type": relationship.type if relationship else None,
                            "part": relationship.resolved_target if relationship else None,
                            "type": sheet_type,
                            "state": sheet.attrib.get("state", "visible"),
                        }
                    )
            elif name == "definedNames":
                for item in child:
                    if local_name(item.tag) != "definedName":
                        continue
                    defined_names.append(
                        {
                            "name": item.attrib.get("name"),
                            "formula": item.text or "",
                            "local_sheet_id": int_attr(item.attrib.get("localSheetId")),
                            "hidden": bool_attr(item.attrib.get("hidden")),
                            "function": bool_attr(item.attrib.get("function")),
                            "vb_procedure": bool_attr(item.attrib.get("vbProcedure")),
                            "xlm": bool_attr(item.attrib.get("xlm")),
                            "function_group_id": int_attr(item.attrib.get("functionGroupId")),
                            "comment": item.attrib.get("comment"),
                            "custom_menu": item.attrib.get("customMenu"),
                            "description": item.attrib.get("description"),
                            "help": item.attrib.get("help"),
                            "status_bar": item.attrib.get("statusBar"),
                        }
                    )
            elif name == "calcPr":
                calc_properties = dict(child.attrib)
            elif name == "workbookProtection":
                workbook_protection = dict(child.attrib)
            elif name == "pivotCaches":
                for cache in child:
                    rel_id = attr_by_local_name(cache, "id")
                    relationship = rel_map.get(rel_id)
                    pivot_caches.append(
                        {
                            "cache_id": cache.attrib.get("cacheId"),
                            "relationship_id": rel_id,
                            "part": relationship.resolved_target if relationship else None,
                        }
                    )

        styles_rel = package.find_relationship(workbook_part, "styles")
        shared_rel = package.find_relationship(workbook_part, "shared_strings")
        theme_rel = package.find_relationship(workbook_part, "theme")
        metadata_rel = package.find_relationship(workbook_part, "metadata")
        external_rels = package.find_relationships(workbook_part, "external_link")
        connection_rels = package.find_relationships(workbook_part, "connections")
        vba_rels = package.find_relationships(workbook_part, "vba_project")

        defined_name_catalog = [item.get("name") for item in defined_names if item.get("name")]
        sheet_names = [item["name"] for item in sheets]
        for item in defined_names:
            scope = item.get("local_sheet_id")
            current_sheet = (
                sheet_names[scope]
                if isinstance(scope, int) and 0 <= scope < len(sheet_names)
                else (sheet_names[0] if sheet_names else "")
            )
            analysis = analyze_formula(
                item.get("formula") or "",
                current_sheet=current_sheet,
                defined_names=defined_name_catalog,
            ).as_dict()
            item["formula_analysis"] = analysis
            item["references"] = analysis["references"]
            item["defined_name_references"] = analysis["defined_names"]

        parsed_external_links: list[dict[str, Any]] = []
        for relationship in external_rels:
            try:
                parsed_external_links.append(
                    parse_external_link(
                        package,
                        relationship,
                        redact=self.options.redact_external_targets,
                    )
                )
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                )
                parsed_external_links.append(self._relationship_summary(relationship))

        parsed_connections: list[dict[str, Any]] = []
        for relationship in connection_rels:
            if not relationship.resolved_target or not package.has_part(relationship.resolved_target):
                parsed_connections.append(self._relationship_summary(relationship))
                continue
            try:
                parsed_connections.extend(
                    parse_connections(
                        package,
                        relationship.resolved_target,
                        redact=self.options.redact_external_targets,
                    )
                )
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                )

        for cache in pivot_caches:
            part = cache.get("part")
            if part and package.has_part(part):
                try:
                    cache["definition"] = parse_pivot_cache_definition(
                        package,
                        part,
                        redact=self.options.redact_external_targets,
                    )
                except ExcelWikiError as exc:
                    self.diagnostics.append(
                        Diagnostic("warning", exc.code, exc.message, part=part, details=exc.details)
                    )

        metadata = None
        if metadata_rel and metadata_rel.resolved_target and package.has_part(metadata_rel.resolved_target):
            try:
                metadata = parse_sheet_metadata(package, metadata_rel.resolved_target)
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic("warning", exc.code, exc.message, part=metadata_rel.resolved_target, details=exc.details)
                )

        workbook_extensions: list[dict[str, Any]] = []
        for kind in ("slicer_cache", "timeline_cache"):
            for relationship in package.find_relationships(workbook_part, kind):
                try:
                    workbook_extensions.append(parse_named_extension_part(package, relationship, kind=kind))
                except ExcelWikiError as exc:
                    self.diagnostics.append(
                        Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                    )

        return {
            "part": workbook_part,
            "namespace": namespace_uri(root.tag),
            "properties": properties,
            "views": workbook_views,
            "sheets": sheets,
            "defined_names": defined_names,
            "calculation": calc_properties,
            "protection": workbook_protection,
            "pivot_caches": pivot_caches,
            "styles_part": styles_rel.resolved_target if styles_rel else None,
            "shared_strings_part": shared_rel.resolved_target if shared_rel else None,
            "theme_part": theme_rel.resolved_target if theme_rel else None,
            "metadata_part": metadata_rel.resolved_target if metadata_rel else None,
            "metadata": metadata,
            "external_links": parsed_external_links,
            "connections": parsed_connections,
            "extensions": workbook_extensions,
            "vba_projects": [self._relationship_summary(rel) for rel in vba_rels],
        }

    def _load_styles(self, package: OOXMLPackage, workbook_part: str) -> StyleTable:
        relationship = package.find_relationship(workbook_part, "styles")
        theme: dict[str, Any] = {"name": None, "colors": {}, "indexed": {}}
        theme_relationship = package.find_relationship(workbook_part, "theme")
        if theme_relationship and theme_relationship.resolved_target and package.has_part(theme_relationship.resolved_target):
            try:
                theme = parse_theme_colors(package.parse_xml(theme_relationship.resolved_target))
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        exc.code,
                        exc.message,
                        part=theme_relationship.resolved_target,
                        details=exc.details,
                    )
                )
        if relationship is None or relationship.resolved_target is None:
            self.diagnostics.append(
                Diagnostic("info", "STYLES_PART_NOT_PRESENT", "Workbook has no styles part.")
            )
            return StyleTable(diagnostics=self.diagnostics, theme=theme)
        try:
            root = package.parse_xml(relationship.resolved_target)
            return StyleTable.from_root(root, self.diagnostics, theme=theme)
        except ExcelWikiError as exc:
            self.diagnostics.append(
                Diagnostic(
                    "error",
                    exc.code,
                    exc.message,
                    part=relationship.resolved_target,
                    details=exc.details,
                )
            )
            return StyleTable(diagnostics=self.diagnostics, theme=theme)

    def _load_shared_strings(self, package: OOXMLPackage, workbook_part: str) -> list[dict[str, Any]]:
        relationship = package.find_relationship(workbook_part, "shared_strings")
        if relationship is None or relationship.resolved_target is None:
            return []
        root = package.parse_xml(relationship.resolved_target)
        strings: list[dict[str, Any]] = []
        for item in root:
            if local_name(item.tag) != "si":
                continue
            runs = text_runs(item)
            strings.append({"text": "".join(run["text"] for run in runs), "runs": runs})
        return strings

    def _parse_worksheet(
        self,
        package: OOXMLPackage,
        sheet_meta: dict[str, Any],
        shared_strings: list[dict[str, Any]],
        style_table: StyleTable,
        *,
        date1904: bool,
        defined_names: list[dict[str, Any]],
        persons: dict[str, dict[str, Any]],
        metadata: dict[str, Any] | None,
    ) -> dict[str, Any]:
        part = sheet_meta["part"]
        relationships = package.relationships(part)
        rel_map = {relationship.id: relationship for relationship in relationships}
        defined_name_catalog = [item.get("name") for item in defined_names if item.get("name")]
        tables: list[dict[str, Any]] = []
        for relationship in relationships:
            if relationship_kind(relationship.type) != "table":
                continue
            if not relationship.resolved_target or not package.has_part(relationship.resolved_target):
                continue
            try:
                tables.append(
                    self._parse_table(
                        package,
                        relationship.resolved_target,
                        relationship.id,
                        sheet_name=sheet_meta["name"],
                        defined_names=defined_name_catalog,
                    )
                )
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                )
        table_names = [
            table.get("display_name") or table.get("name")
            for table in tables
            if table.get("display_name") or table.get("name")
        ]
        shared_formula_groups: dict[int, dict[str, Any]] = {}
        shared_formula_pending: list[dict[str, Any]] = []
        statistics = {
            "cell_count": 0,
            "value_count": 0,
            "formula_count": 0,
            "blank_styled_cell_count": 0,
            "row_count": 0,
            "type_counts": collections.Counter(),
            "style_counts": collections.Counter(),
        }
        declared_dimension = None
        min_row = min_col = None
        max_row = max_col = 0
        sample_cells: list[dict[str, Any]] = []
        captured_cells: list[dict[str, Any]] = []
        formulas: list[dict[str, Any]] = []
        rows: list[dict[str, Any]] = []
        columns: list[dict[str, Any]] = []
        merges: list[str] = []
        hyperlinks: list[dict[str, Any]] = []
        data_validations: list[dict[str, Any]] = []
        conditional_formats: list[dict[str, Any]] = []
        sparkline_groups: list[dict[str, Any]] = []
        table_rel_ids: list[str] = []
        drawing_rel_ids: list[str] = []
        legacy_drawing_rel_ids: list[str] = []
        pane: dict[str, Any] | None = None
        selections: list[dict[str, Any]] = []
        auto_filter: dict[str, Any] | None = None
        sheet_protection: dict[str, Any] | None = None
        current_row = 0
        implicit_col = 1
        current_row_meta: dict[str, Any] | None = None
        sheet_data_element = None
        capture_truncated = False
        formula_truncated = False
        feature_truncated = {key: False for key in _FEATURE_TRUNCATION_KEYS}

        def has_feature_capacity(key: str, items: list[Any]) -> bool:
            if len(items) < self.options.max_feature_records_per_sheet:
                return True
            feature_truncated[key] = True
            return False

        with package.open_part(part) as stream:
            try:
                iterator = safe_iterparse(stream, events=("start", "end"), part=part)
                for event, element in iterator:
                    name = local_name(element.tag)
                    if event == "start":
                        if name == "sheetData":
                            sheet_data_element = element
                        elif name == "row":
                            current_row = int_attr(element.attrib.get("r"), current_row + 1) or current_row + 1
                            implicit_col = 1
                            current_row_meta = {
                                "row": current_row,
                                "height": element.attrib.get("ht"),
                                "hidden": bool_attr(element.attrib.get("hidden")),
                                "outline_level": int_attr(element.attrib.get("outlineLevel"), 0),
                                "style_index": int_attr(element.attrib.get("s")),
                                "custom_format": bool_attr(element.attrib.get("customFormat")),
                            }
                        continue

                    if name == "dimension":
                        declared_dimension = element.attrib.get("ref")
                    elif name == "col":
                        if has_feature_capacity("columns", columns):
                            columns.append(
                                {
                                    "min": int_attr(element.attrib.get("min")),
                                    "max": int_attr(element.attrib.get("max")),
                                    "width": element.attrib.get("width"),
                                    "hidden": bool_attr(element.attrib.get("hidden")),
                                    "outline_level": int_attr(element.attrib.get("outlineLevel"), 0),
                                    "style_index": int_attr(element.attrib.get("style")),
                                    "best_fit": bool_attr(element.attrib.get("bestFit")),
                                }
                            )
                    elif name == "pane":
                        pane = dict(element.attrib)
                    elif name == "selection":
                        if has_feature_capacity("selections", selections):
                            selections.append(dict(element.attrib))
                    elif name == "c":
                        cell = self._parse_cell(
                            element,
                            current_row=current_row,
                            implicit_col=implicit_col,
                            shared_strings=shared_strings,
                            style_table=style_table,
                            date1904=date1904,
                            sheet_name=sheet_meta["name"],
                            part=part,
                            defined_names=defined_name_catalog,
                            table_names=table_names,
                            tables=tables,
                            metadata=metadata,
                            shared_formula_groups=shared_formula_groups,
                            shared_formula_pending=shared_formula_pending,
                        )
                        implicit_col = cell["column"] + 1
                        statistics["cell_count"] += 1
                        if cell["formula"] is not None:
                            statistics["formula_count"] += 1
                            if len(formulas) < self.options.max_formula_cells_per_sheet:
                                formulas.append(cell)
                            else:
                                formula_truncated = True
                        if cell["value"]["value"] is not None:
                            statistics["value_count"] += 1
                        if cell["value"]["value"] is None and cell["raw"]["style_index"] is not None:
                            statistics["blank_styled_cell_count"] += 1
                        statistics["type_counts"][cell["value"]["kind"]] += 1
                        if cell["raw"]["style_index"] is not None:
                            statistics["style_counts"][str(cell["raw"]["style_index"])] += 1
                        row_num, col_num = cell["row"], cell["column"]
                        min_row = row_num if min_row is None else min(min_row, row_num)
                        min_col = col_num if min_col is None else min(min_col, col_num)
                        max_row, max_col = max(max_row, row_num), max(max_col, col_num)
                        if (
                            self.options.include_cells == "sample"
                            and len(sample_cells) < self.options.max_sample_cells_per_sheet
                        ):
                            sample_cells.append(cell)
                        if self.options.include_cells == "all":
                            if len(captured_cells) < self.options.max_captured_cells_per_sheet:
                                captured_cells.append(cell)
                            else:
                                capture_truncated = True
                        element.clear()
                    elif name == "row":
                        statistics["row_count"] += 1
                        if current_row_meta and any(
                            current_row_meta.get(key)
                            for key in ("height", "hidden", "outline_level", "style_index", "custom_format")
                        ):
                            # Store only rows with non-default metadata to keep output bounded.
                            if has_feature_capacity("rows_with_metadata", rows):
                                rows.append(current_row_meta)
                        current_row_meta = None
                        element.clear()
                        # ElementTree parents retain references to cleared row
                        # elements. Clearing the live sheetData container keeps
                        # worksheet memory bounded by the current row rather
                        # than the total number of rows.
                        if sheet_data_element is not None:
                            sheet_data_element.clear()
                    elif name == "mergeCell":
                        ref = element.attrib.get("ref")
                        if ref:
                            if has_feature_capacity("merged_cells", merges):
                                merges.append(ref)
                    elif name == "hyperlink":
                        if has_feature_capacity("hyperlinks", hyperlinks):
                            rel_id = attr_by_local_name(element, "id")
                            relationship = rel_map.get(rel_id)
                            if relationship and relationship.external:
                                target, target_redacted = self._external_target(relationship.target)
                            else:
                                target = relationship.resolved_target if relationship else None
                                target_redacted = False
                            hyperlinks.append(
                                {
                                    "ref": element.attrib.get("ref"),
                                    "relationship_id": rel_id,
                                    "target": target,
                                    "target_redacted": target_redacted,
                                    "external": relationship.external if relationship else False,
                                    "location": element.attrib.get("location"),
                                    "display": element.attrib.get("display"),
                                    "tooltip": element.attrib.get("tooltip"),
                                }
                            )
                    elif name == "dataValidation":
                        if has_feature_capacity("data_validations", data_validations):
                            formulas_in_validation = {
                                local_name(child.tag): child.text or ""
                                for child in element
                                if local_name(child.tag) in {"formula1", "formula2"}
                            }
                            data_validations.append(
                                {
                                    "sqref": element.attrib.get("sqref"),
                                    "type": element.attrib.get("type"),
                                    "operator": element.attrib.get("operator"),
                                    "allow_blank": bool_attr(element.attrib.get("allowBlank")),
                                    "show_input_message": bool_attr(element.attrib.get("showInputMessage")),
                                    "show_error_message": bool_attr(element.attrib.get("showErrorMessage")),
                                    "prompt_title": element.attrib.get("promptTitle"),
                                    "prompt": element.attrib.get("prompt"),
                                    "error_title": element.attrib.get("errorTitle"),
                                    "error": element.attrib.get("error"),
                                    **formulas_in_validation,
                                    "formula_analysis": {
                                        key: analyze_formula(
                                            value,
                                            current_sheet=sheet_meta["name"],
                                            defined_names=defined_name_catalog,
                                            table_names=table_names,
                                        ).as_dict()
                                        for key, value in formulas_in_validation.items()
                                    },
                                }
                            )
                        element.clear()
                    elif name == "conditionalFormatting":
                        if has_feature_capacity("conditional_formatting", conditional_formats):
                            rules: list[dict[str, Any]] = []
                            for rule in element:
                                if local_name(rule.tag) != "cfRule":
                                    continue
                                formulas_in_rule = [
                                    formula.text or ""
                                    for formula in rule
                                    if local_name(formula.tag) == "formula"
                                ]
                                dxf_id = int_attr(rule.attrib.get("dxfId"))
                                rules.append(
                                    {
                                        "type": rule.attrib.get("type"),
                                        "priority": int_attr(rule.attrib.get("priority")),
                                        "dxf_id": dxf_id,
                                        "differential_style": style_table.resolve_dxf(dxf_id),
                                        "operator": rule.attrib.get("operator"),
                                        "stop_if_true": bool_attr(rule.attrib.get("stopIfTrue")),
                                        "formulas": formulas_in_rule,
                                        "formula_analysis": [
                                            analyze_formula(
                                                formula,
                                                current_sheet=sheet_meta["name"],
                                                defined_names=defined_name_catalog,
                                                table_names=table_names,
                                            ).as_dict()
                                            for formula in formulas_in_rule
                                        ],
                                    }
                                )
                            conditional_formats.append(
                                {"sqref": element.attrib.get("sqref"), "rules": rules}
                            )
                        element.clear()
                    elif name == "sparklineGroup":
                        if has_feature_capacity("sparklines", sparkline_groups):
                            sparkline_groups.append(parse_sparkline_group(element))
                        element.clear()
                    elif name == "tablePart":
                        rel_id = attr_by_local_name(element, "id")
                        if rel_id and has_feature_capacity("table_relationships", table_rel_ids):
                            table_rel_ids.append(rel_id)
                    elif name == "drawing":
                        rel_id = attr_by_local_name(element, "id")
                        if rel_id and has_feature_capacity("drawing_relationships", drawing_rel_ids):
                            drawing_rel_ids.append(rel_id)
                    elif name == "legacyDrawing":
                        rel_id = attr_by_local_name(element, "id")
                        if rel_id and has_feature_capacity("legacy_drawing_relationships", legacy_drawing_rel_ids):
                            legacy_drawing_rel_ids.append(rel_id)
                    elif name == "autoFilter":
                        auto_filter = {"ref": element.attrib.get("ref")}
                    elif name == "sheetProtection":
                        sheet_protection = dict(element.attrib)
            except ExcelWikiError:
                raise
            except Exception as exc:
                self.diagnostics.append(
                    Diagnostic(
                        "error",
                        "XML_PARSE_ERROR",
                        f"Failed while parsing worksheet {sheet_meta['name']}: {exc}",
                        part=part,
                    )
                )

        if table_rel_ids:
            referenced = set(table_rel_ids)
            tables = [table for table in tables if table.get("relationship_id") in referenced]
        self._finalize_shared_formulas(
            shared_formula_groups,
            shared_formula_pending,
            sheet_name=sheet_meta["name"],
            defined_names=defined_name_catalog,
            table_names=table_names,
            tables=tables,
            part=part,
        )
        drawings, charts, images, smartart = self._parse_drawings(package, rel_map, drawing_rel_ids)
        feature_truncated["drawing_anchors"] = any(
            drawing.get("anchors_truncated", False)
            for drawing in drawings
        )
        feature_truncated["drawing_references"] = any(
            anchor.get("drawing_references_truncated", False)
            for drawing in drawings
            for anchor in drawing.get("anchors", [])
        )
        comments = self._parse_comments(package, part)
        threaded_comments = parse_threaded_comments(package, part, persons)
        pivot_tables: list[dict[str, Any]] = []
        query_tables: list[dict[str, Any]] = []
        sheet_extensions: list[dict[str, Any]] = []
        for relationship in relationships:
            kind = relationship_kind(relationship.type)
            if not relationship.resolved_target or not package.has_part(relationship.resolved_target):
                continue
            try:
                if kind == "pivot_table":
                    pivot_tables.append(parse_pivot_table(package, relationship.resolved_target, relationship.id))
                elif kind == "query_table":
                    query_tables.append(parse_query_table(package, relationship.resolved_target, relationship.id))
                elif kind in {"slicer", "timeline"}:
                    sheet_extensions.append(parse_named_extension_part(package, relationship, kind=kind))
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic("warning", exc.code, exc.message, part=relationship.resolved_target, details=exc.details)
                )
        observed_dimension = make_dimension(min_row, min_col, max_row, max_col)
        if declared_dimension and observed_dimension and declared_dimension != observed_dimension:
            self.diagnostics.append(
                Diagnostic(
                    "info",
                    "DECLARED_DIMENSION_MISMATCH",
                    f"Declared dimension {declared_dimension} differs from observed {observed_dimension}.",
                    part=part,
                    location={"sheet": sheet_meta["name"]},
                )
            )
        if capture_truncated:
            self.diagnostics.append(
                Diagnostic(
                    "warning",
                    "CELL_OUTPUT_TRUNCATED",
                    f"Captured cells for sheet {sheet_meta['name']} reached the configured limit.",
                    part=part,
                )
            )
        if formula_truncated:
            self.diagnostics.append(
                Diagnostic(
                    "warning",
                    "FORMULA_OUTPUT_TRUNCATED",
                    f"Formula cells for sheet {sheet_meta['name']} reached the configured limit.",
                    part=part,
                )
            )
        truncated_feature_names = sorted(key for key, value in feature_truncated.items() if value)
        if truncated_feature_names:
            self.diagnostics.append(
                Diagnostic(
                    "warning",
                    "FEATURE_OUTPUT_TRUNCATED",
                    f"Worksheet features for sheet {sheet_meta['name']} reached the configured limit.",
                    part=part,
                    location={"sheet": sheet_meta["name"]},
                    details={
                        "features": truncated_feature_names,
                        "limit_per_feature": self.options.max_feature_records_per_sheet,
                    },
                )
            )

        statistics["type_counts"] = dict(statistics["type_counts"])
        statistics["style_counts"] = dict(statistics["style_counts"])
        drawing_text_truncated = any(
            any((anchor.get("drawing_text_truncated") or {}).values())
            for drawing in drawings
            for anchor in drawing.get("anchors", [])
        )
        smartart_text_truncated = any(
            any((item.get("truncated") or {}).values())
            for item in smartart
        )
        return {
            **sheet_meta,
            "declared_dimension": declared_dimension,
            "observed_dimension": observed_dimension,
            "statistics": statistics,
            "rows_with_metadata": rows,
            "columns": columns,
            "pane": pane,
            "selections": selections,
            "merged_cells": merges,
            "hyperlinks": hyperlinks,
            "data_validations": data_validations,
            "conditional_formatting": conditional_formats,
            "sparklines": sparkline_groups,
            "auto_filter": auto_filter,
            "protection": sheet_protection,
            "tables": tables,
            "drawings": drawings,
            "charts": charts,
            "images": images,
            "smartart": smartart,
            "comments": comments,
            "threaded_comments": threaded_comments,
            "pivot_tables": pivot_tables,
            "query_tables": query_tables,
            "extensions": sheet_extensions,
            "legacy_drawings": [
                self._relationship_summary(rel_map[rel_id])
                for rel_id in legacy_drawing_rel_ids
                if rel_id in rel_map
            ],
            "sample_cells": sample_cells,
            "cells": captured_cells if self.options.include_cells == "all" else [],
            "formulas": formulas,
            "truncated": {
                "cells": capture_truncated,
                "formulas": formula_truncated,
                "drawing_text": drawing_text_truncated,
                "smartart_text": smartart_text_truncated,
                **feature_truncated,
            },
        }

    @staticmethod
    def _structured_reference_resolutions(
        structured_references: list[dict[str, Any]],
        tables: list[dict[str, Any]],
        *,
        address: str,
        sheet_name: str,
    ) -> list[dict[str, Any]]:
        if not structured_references or not tables:
            return []
        by_name = {
            str(table.get("display_name") or table.get("name") or "").casefold(): table
            for table in tables
            if table.get("display_name") or table.get("name")
        }
        containing = None
        try:
            row, column = split_cell_reference(address.replace("$", ""))
            for table in tables:
                if not table.get("ref"):
                    continue
                min_row, min_col, max_row, max_col = parse_range(table["ref"])
                if min_row <= row <= max_row and min_col <= column <= max_col:
                    containing = table
                    break
        except ValueError:
            containing = None
        resolved: list[dict[str, Any]] = []
        for structured in structured_references:
            table = containing
            if structured.get("table"):
                table = by_name.get(str(structured["table"]).casefold())
            if table is None:
                resolved.append(
                    {
                        "state": "unresolved",
                        "raw": structured.get("raw"),
                        "sheet": sheet_name,
                        "issues": ["referenced table could not be identified"],
                        "ranges": [],
                    }
                )
                continue
            resolved.append(resolve_structured_reference(structured, table, current_cell=address))
        return resolved

    @staticmethod
    def _formula_analysis_fields(
        analysis: dict[str, Any],
        *,
        tables: list[dict[str, Any]],
        address: str,
        sheet_name: str,
    ) -> dict[str, Any]:
        structured = analysis.get("structured_references", [])
        return {
            "references": analysis.get("references", []),
            "structured_references": structured,
            "structured_reference_resolutions": WorkbookInspector._structured_reference_resolutions(
                structured,
                tables,
                address=address,
                sheet_name=sheet_name,
            ),
            "defined_name_references": analysis.get("defined_names", []),
            "operators": analysis.get("operators", {}),
            "ast": analysis.get("ast"),
            "functions": analysis.get("functions", []),
            "function_counts": analysis.get("function_counts", {}),
            "scope_analysis": analysis.get("scope_analysis", {}),
            "volatility": analysis.get("volatility", {}),
            "dynamic_array": analysis.get("dynamic_array", {}),
            "dynamic_references": analysis.get("dynamic_references", {"resolved": [], "unresolved": []}),
        }

    def _parse_cell(
        self,
        element,
        *,
        current_row: int,
        implicit_col: int,
        shared_strings: list[dict[str, Any]],
        style_table: StyleTable,
        date1904: bool,
        sheet_name: str,
        part: str,
        defined_names: list[str],
        table_names: list[str],
        tables: list[dict[str, Any]],
        metadata: dict[str, Any] | None,
        shared_formula_groups: dict[int, dict[str, Any]],
        shared_formula_pending: list[dict[str, Any]],
    ) -> dict[str, Any]:
        address = element.attrib.get("r")
        if address:
            try:
                row, column = split_cell_reference(address.replace("$", ""))
            except ValueError:
                row, column = current_row, implicit_col
                address = f"{column_index_to_letters(column)}{row}"
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "INVALID_CELL_REFERENCE",
                        "Cell reference could not be parsed; positional fallback was used.",
                        part=part,
                        location={"sheet": sheet_name, "raw_reference": element.attrib.get("r")},
                    )
                )
        else:
            row, column = current_row, implicit_col
            address = f"{column_index_to_letters(column)}{row}"
        cell_type = element.attrib.get("t")
        style_index = int_attr(element.attrib.get("s"))
        cell_metadata_index = int_attr(element.attrib.get("cm"))
        value_metadata_index = int_attr(element.attrib.get("vm"))
        metadata_record = {
            "cell": resolve_metadata_index(metadata, cell_metadata_index, kind="cell"),
            "value": resolve_metadata_index(metadata, value_metadata_index, kind="value"),
        }
        formula_element = None
        value_element = None
        inline_element = None
        for child in element:
            name = local_name(child.tag)
            if name == "f":
                formula_element = child
            elif name == "v":
                value_element = child
            elif name == "is":
                inline_element = child
        raw_value = value_element.text if value_element is not None else None
        typed_value = self._typed_cell_value(
            raw_value,
            cell_type=cell_type,
            inline_element=inline_element,
            shared_strings=shared_strings,
            style_index=style_index,
            style_table=style_table,
            date1904=date1904,
            part=part,
            address=address,
        )
        formula = None
        pending_shared = False
        if formula_element is not None:
            raw_formula_text = formula_element.text or ""
            formula_type = formula_element.attrib.get("t", "normal")
            shared_index = int_attr(formula_element.attrib.get("si"))
            effective_text: str | None = raw_formula_text
            shared_metadata: dict[str, Any] | None = None
            if formula_type == "shared":
                if shared_index is None:
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            "SHARED_FORMULA_INDEX_MISSING",
                            f"Shared formula at {sheet_name}!{address} has no shared index.",
                            part=part,
                            location={"cell": address},
                        )
                    )
                elif raw_formula_text:
                    shared_formula_groups[shared_index] = {
                        "master_cell": address,
                        "formula": raw_formula_text,
                        "ref": formula_element.attrib.get("ref"),
                    }
                    shared_metadata = {
                        "role": "master",
                        "master_cell": address,
                        "expanded": False,
                    }
                else:
                    master = shared_formula_groups.get(shared_index)
                    if master:
                        effective_text = translate_formula(
                            master["formula"],
                            origin_cell=master["master_cell"],
                            target_cell=address,
                        )
                        shared_metadata = {
                            "role": "follower",
                            "master_cell": master["master_cell"],
                            "expanded": True,
                        }
                    else:
                        effective_text = None
                        pending_shared = True
                        shared_metadata = {
                            "role": "follower",
                            "master_cell": None,
                            "expanded": False,
                            "pending": True,
                        }
            analysis = analyze_formula(
                effective_text or "",
                current_sheet=sheet_name,
                defined_names=defined_names,
                table_names=table_names,
            ).as_dict()
            formula = {
                "raw_text": raw_formula_text,
                "effective_text": effective_text,
                "type": formula_type,
                "ref": formula_element.attrib.get("ref"),
                "shared_index": shared_index,
                "shared_formula": shared_metadata,
                "attributes": dict(formula_element.attrib),
                "cached_value": typed_value["value"],
                "cache_status": "present_unknown_freshness" if raw_value is not None else "missing",
                "array_formula": {
                    "ref": formula_element.attrib.get("ref"),
                    "dynamic": bool((analysis.get("dynamic_array") or {}).get("candidate")),
                }
                if formula_type == "array"
                else None,
                "data_table": dict(formula_element.attrib) if formula_type == "dataTable" else None,
                "metadata": metadata_record,
                **self._formula_analysis_fields(
                    analysis,
                    tables=tables,
                    address=address,
                    sheet_name=sheet_name,
                ),
            }
        style = style_table.resolve(style_index) if self.options.resolve_styles else {"index": style_index}
        cell_record = {
            "sheet": sheet_name,
            "address": address,
            "row": row,
            "column": column,
            "raw": {
                "type": cell_type,
                "style_index": style_index,
                "value": raw_value,
                "formula": formula_element.text if formula_element is not None else None,
                "attributes": dict(element.attrib),
            },
            "value": typed_value,
            "formula": formula,
            "metadata": metadata_record,
            "style": style,
            "provenance": {
                "part": part,
                "element": "c",
                "key": {"r": address},
            },
        }
        if pending_shared and formula is not None:
            shared_formula_pending.append(cell_record)
        return cell_record

    def _finalize_shared_formulas(
        self,
        groups: dict[int, dict[str, Any]],
        pending: list[dict[str, Any]],
        *,
        sheet_name: str,
        defined_names: list[str],
        table_names: list[str],
        tables: list[dict[str, Any]],
        part: str,
    ) -> None:
        for cell in pending:
            formula = cell.get("formula") or {}
            shared_index = formula.get("shared_index")
            master = groups.get(shared_index) if shared_index is not None else None
            if master is None:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "SHARED_FORMULA_MASTER_NOT_FOUND",
                        f"Shared formula follower {sheet_name}!{cell['address']} has no master for index {shared_index}.",
                        part=part,
                        location={"cell": cell["address"], "shared_index": shared_index},
                    )
                )
                continue
            effective_text = translate_formula(
                master["formula"],
                origin_cell=master["master_cell"],
                target_cell=cell["address"],
            )
            analysis = analyze_formula(
                effective_text,
                current_sheet=sheet_name,
                defined_names=defined_names,
                table_names=table_names,
            ).as_dict()
            formula.update(
                {
                    "effective_text": effective_text,
                    **self._formula_analysis_fields(
                        analysis,
                        tables=tables,
                        address=cell["address"],
                        sheet_name=sheet_name,
                    ),
                    "shared_formula": {
                        "role": "follower",
                        "master_cell": master["master_cell"],
                        "expanded": True,
                        "pending": False,
                    },
                }
            )

    def _typed_cell_value(
        self,
        raw_value: str | None,
        *,
        cell_type: str | None,
        inline_element,
        shared_strings: list[dict[str, Any]],
        style_index: int | None,
        style_table: StyleTable,
        date1904: bool,
        part: str,
        address: str,
    ) -> dict[str, Any]:
        if cell_type == "inlineStr":
            runs = text_runs(inline_element) if inline_element is not None else []
            return {
                "kind": "string",
                "value": "".join(run["text"] for run in runs),
                "source": "inline_string",
                "runs": runs,
            }
        if raw_value is None:
            return {"kind": "blank", "value": None, "source": "none"}
        if cell_type == "s":
            try:
                index = int(raw_value)
                string = shared_strings[index]
                return {
                    "kind": "string",
                    "value": string["text"],
                    "source": "shared_string",
                    "shared_string_index": index,
                    "runs": string["runs"],
                }
            except (ValueError, IndexError):
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "SHARED_STRING_INDEX_OUT_OF_RANGE",
                        f"Cell {address} references invalid shared string index {raw_value!r}.",
                        part=part,
                        location={"cell": address},
                    )
                )
                return {"kind": "string", "value": raw_value, "source": "invalid_shared_string_index"}
        if cell_type == "b":
            return {"kind": "boolean", "value": raw_value in {"1", "true", "TRUE"}, "source": "cell"}
        if cell_type == "e":
            return {"kind": "error", "value": raw_value, "source": "cell"}
        if cell_type in {"str", "d"}:
            return {
                "kind": "date" if cell_type == "d" else "string",
                "value": raw_value,
                "source": "cell",
            }
        try:
            number = float(raw_value)
            if number.is_integer() and not any(char in raw_value.lower() for char in (".", "e")):
                numeric: int | float = int(number)
            else:
                numeric = number
        except ValueError:
            return {"kind": "string", "value": raw_value, "source": "untyped_text"}
        style = style_table.resolve(style_index)
        classification = style.get("value_classification") if style else None
        if classification in {"date", "time", "datetime"}:
            converted, details = excel_serial_to_iso(
                numeric,
                date1904=date1904,
                classification=classification,
            )
            return {
                "kind": classification,
                "value": converted,
                "raw_number": numeric,
                "source": "number_format_inference",
                "conversion": details,
            }
        return {"kind": "number", "value": numeric, "source": "cell"}

    def _parse_table(
        self,
        package: OOXMLPackage,
        part: str,
        rel_id: str,
        *,
        sheet_name: str,
        defined_names: list[str],
    ) -> dict[str, Any]:
        root = package.parse_xml(part)
        table_name = root.attrib.get("displayName") or root.attrib.get("name") or ""
        columns: list[dict[str, Any]] = []
        auto_filter = None
        sort_state = None
        style_info = None
        for child in root:
            name = local_name(child.tag)
            if name == "tableColumns":
                for column in child:
                    if local_name(column.tag) != "tableColumn":
                        continue
                    calculated = next(
                        (item.text or "" for item in column if local_name(item.tag) == "calculatedColumnFormula"),
                        None,
                    )
                    totals_formula = next(
                        (item.text or "" for item in column if local_name(item.tag) == "totalsRowFormula"),
                        None,
                    )
                    columns.append(
                        {
                            "id": column.attrib.get("id"),
                            "name": column.attrib.get("name"),
                            "unique_name": column.attrib.get("uniqueName"),
                            "totals_row_function": column.attrib.get("totalsRowFunction"),
                            "totals_row_label": column.attrib.get("totalsRowLabel"),
                            "calculated_column_formula": calculated,
                            "calculated_column_formula_analysis": (
                                analyze_formula(
                                    calculated,
                                    current_sheet=sheet_name,
                                    defined_names=defined_names,
                                    table_names=[table_name] if table_name else [],
                                ).as_dict()
                                if calculated is not None
                                else None
                            ),
                            "totals_row_formula": totals_formula,
                            "totals_row_formula_analysis": (
                                analyze_formula(
                                    totals_formula,
                                    current_sheet=sheet_name,
                                    defined_names=defined_names,
                                    table_names=[table_name] if table_name else [],
                                ).as_dict()
                                if totals_formula is not None
                                else None
                            ),
                            "data_cell_style": column.attrib.get("dataCellStyle"),
                            "header_row_cell_style": column.attrib.get("headerRowCellStyle"),
                            "totals_row_cell_style": column.attrib.get("totalsRowCellStyle"),
                        }
                    )
            elif name == "autoFilter":
                auto_filter = {"ref": child.attrib.get("ref")}
                state = next((item for item in child if local_name(item.tag) == "sortState"), None)
                if state is not None:
                    sort_state = dict(state.attrib)
            elif name == "sortState":
                sort_state = dict(child.attrib)
            elif name == "tableStyleInfo":
                style_info = dict(child.attrib)
        query_tables = [
            self._relationship_summary(relationship)
            for relationship in package.find_relationships(part, "query_table")
        ]
        return {
            "relationship_id": rel_id,
            "part": part,
            "sheet": sheet_name,
            "id": root.attrib.get("id"),
            "name": root.attrib.get("name"),
            "display_name": root.attrib.get("displayName"),
            "ref": root.attrib.get("ref"),
            "header_row_count": int_attr(root.attrib.get("headerRowCount"), 1),
            "totals_row_count": int_attr(root.attrib.get("totalsRowCount"), 0),
            "totals_row_shown": bool_attr(root.attrib.get("totalsRowShown")),
            "insert_row": bool_attr(root.attrib.get("insertRow")),
            "published": bool_attr(root.attrib.get("published")),
            "columns": columns,
            "auto_filter": auto_filter,
            "sort_state": sort_state,
            "style_info": style_info,
            "query_tables": query_tables,
        }

    @staticmethod
    def _drawing_marker(element) -> dict[str, int | None]:
        values: dict[str, int | None] = {"column": None, "column_offset": None, "row": None, "row_offset": None}
        mapping = {"col": "column", "colOff": "column_offset", "row": "row", "rowOff": "row_offset"}
        for child in element:
            key = mapping.get(local_name(child.tag))
            if key:
                try:
                    values[key] = int(child.text or "0")
                except ValueError:
                    values[key] = None
        return values

    def _parse_drawing_anchor(
        self,
        anchor,
        index: int,
        *,
        text_limits: DrawingTextLimits,
    ) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
        anchor_type = local_name(anchor.tag)
        record: dict[str, Any] = {
            "index": index,
            "type": anchor_type,
            "edit_as": anchor.attrib.get("editAs"),
            "from": None,
            "to": None,
            "position": None,
            "extent": None,
            "object_type": None,
            "object": None,
            "chart_relationship_ids": [],
            "image_relationship_ids": [],
        }
        object_names = {"graphicFrame", "pic", "sp", "cxnSp", "grpSp", "contentPart"}
        for child in anchor:
            name = local_name(child.tag)
            if name == "from":
                record["from"] = self._drawing_marker(child)
            elif name == "to":
                record["to"] = self._drawing_marker(child)
            elif name == "pos":
                record["position"] = {
                    "x": int_attr(child.attrib.get("x")),
                    "y": int_attr(child.attrib.get("y")),
                }
            elif name == "ext":
                record["extent"] = {
                    "cx": int_attr(child.attrib.get("cx")),
                    "cy": int_attr(child.attrib.get("cy")),
                }
            elif name in object_names:
                record["object_type"] = name
                non_visual = next(
                    (item for item in child.iter() if local_name(item.tag) == "cNvPr"),
                    None,
                )
                record["object"] = {
                    "id": int_attr(non_visual.attrib.get("id")) if non_visual is not None else None,
                    "name": non_visual.attrib.get("name") if non_visual is not None else None,
                    "description": non_visual.attrib.get("descr") if non_visual is not None else None,
                    "title": non_visual.attrib.get("title") if non_visual is not None else None,
                    "hidden": bool_attr(non_visual.attrib.get("hidden")) if non_visual is not None else False,
                }

        text_projection = collect_shape_text_objects(
            anchor,
            limits=text_limits,
            include_raw_relationship_ids=True,
        )
        text_objects: list[dict[str, Any]] = []
        for item in text_projection["objects"]:
            text = item.get("text", {})
            text_objects.append(
                {
                    **{key: value for key, value in item.items() if key != "text"},
                    **text,
                }
            )
        if text_objects:
            record["text_objects"] = text_objects
        smartart_links: list[dict[str, Any]] = []
        projected_smartart_references: list[dict[str, Any]] = []
        for reference in text_projection["smartart_references"]:
            raw_relationship_ids = reference.get("_raw_relationship_ids") or reference["relationship_ids"]
            projected_reference = {
                key: value
                for key, value in reference.items()
                if key != "_raw_relationship_ids"
            }
            projected_smartart_references.append(projected_reference)
            smartart_links.append(
                {
                    "object_path": reference["object_path"],
                    "relationship_ids": projected_reference["relationship_ids"],
                    "raw_relationship_ids": raw_relationship_ids,
                }
            )
        if projected_smartart_references:
            record["smartart_relationships"] = projected_smartart_references

        remaining_reference_records = max(
            text_limits.max_records - int(text_projection["statistics"]["record_count"]),
            0,
        )
        raw_chart_relationship_ids: list[str] = []
        raw_image_relationship_ids: list[str] = []
        chart_relationship_ids_seen: set[str] = set()
        image_relationship_ids_seen: set[str] = set()
        references_truncated = bool(text_projection["statistics"].get("smartart_reference_truncated"))
        for descendant in anchor.iter():
            descendant_name = local_name(descendant.tag)
            if descendant_name == "chart":
                rel_id = attr_by_local_name(descendant, "id")
                target = raw_chart_relationship_ids
                seen = chart_relationship_ids_seen
            elif descendant_name == "blip":
                rel_id = attr_by_local_name(descendant, "embed") or attr_by_local_name(descendant, "link")
                target = raw_image_relationship_ids
                seen = image_relationship_ids_seen
            else:
                continue
            if not rel_id or rel_id in seen:
                continue
            if remaining_reference_records <= 0:
                references_truncated = True
                break
            seen.add(rel_id)
            target.append(rel_id)
            remaining_reference_records -= 1
        text_projection["statistics"]["record_count"] += len(raw_chart_relationship_ids) + len(raw_image_relationship_ids)
        if references_truncated:
            text_projection["truncated"]["records"] = True
            record["drawing_references_truncated"] = True
        remaining_characters = max(
            text_limits.max_characters - int(text_projection["statistics"]["character_count"]),
            0,
        )
        anchor_metadata_truncated = False

        def bounded(value: str | None) -> str | None:
            nonlocal remaining_characters, anchor_metadata_truncated
            if value is None:
                return None
            accepted = value[:remaining_characters]
            remaining_characters -= len(accepted)
            if len(accepted) != len(value):
                anchor_metadata_truncated = True
            return accepted

        record["edit_as"] = bounded(record["edit_as"])
        if record["object"] is not None:
            for key in ("name", "description", "title"):
                record["object"][key] = bounded(record["object"].get(key))
        projected_chart_relationship_ids = [bounded(value) or "" for value in raw_chart_relationship_ids]
        projected_image_relationship_ids = [bounded(value) or "" for value in raw_image_relationship_ids]
        record["chart_relationship_ids"] = projected_chart_relationship_ids
        record["image_relationship_ids"] = projected_image_relationship_ids
        consumed_anchor_characters = max(
            text_limits.max_characters
            - int(text_projection["statistics"]["character_count"])
            - remaining_characters,
            0,
        )
        text_projection["statistics"]["character_count"] += consumed_anchor_characters
        if anchor_metadata_truncated:
            text_projection["truncated"]["characters"] = True
        if any(text_projection["truncated"].values()):
            record["drawing_text_truncated"] = text_projection["truncated"]
        return record, text_projection, {
            "chart_relationship_ids": raw_chart_relationship_ids,
            "projected_chart_relationship_ids": projected_chart_relationship_ids,
            "image_relationship_ids": raw_image_relationship_ids,
            "projected_image_relationship_ids": projected_image_relationship_ids,
            "smartart_references": smartart_links,
        }

    def _parse_drawings(
        self,
        package: OOXMLPackage,
        sheet_rel_map: dict[str, Relationship],
        drawing_rel_ids: list[str],
    ) -> tuple[
        list[dict[str, Any]],
        list[dict[str, Any]],
        list[dict[str, Any]],
        list[dict[str, Any]],
    ]:
        drawings: list[dict[str, Any]] = []
        charts: list[dict[str, Any]] = []
        images: list[dict[str, Any]] = []
        smartart: list[dict[str, Any]] = []
        diagram_data_cache: dict[str, dict[str, Any]] = {}
        emitted_diagram_data_parts: set[str] = set()
        remaining_text_records = self.options.max_feature_records_per_sheet
        remaining_text_characters = self.options.max_drawing_text_characters_per_sheet
        remaining_anchor_records = max(self.options.max_feature_records_per_sheet, 0)
        for rel_id in drawing_rel_ids:
            relationship = sheet_rel_map.get(rel_id)
            if relationship is None:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "DRAWING_RELATIONSHIP_MISSING",
                        f"Worksheet drawing relationship {rel_id} was not found.",
                    )
                )
                drawings.append(
                    {
                        "relationship_id": rel_id,
                        "part": None,
                        "state": "missing_relationship",
                        "anchor_count": 0,
                        "chart_reference_count": 0,
                        "image_reference_count": 0,
                        "shape_count": 0,
                        "text_object_count": 0,
                        "smartart_reference_count": 0,
                        "anchors": [],
                    }
                )
                continue
            if relationship.external or not relationship.resolved_target or not package.has_part(relationship.resolved_target):
                state = "external_not_fetched" if relationship.external else "missing_part"
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "DRAWING_PART_UNAVAILABLE",
                        f"Drawing relationship {rel_id} could not be parsed ({state}).",
                        part=relationship.resolved_target,
                    )
                )
                drawings.append(
                    {
                        "relationship_id": rel_id,
                        "part": relationship.resolved_target,
                        "state": state,
                        "anchor_count": 0,
                        "chart_reference_count": 0,
                        "image_reference_count": 0,
                        "shape_count": 0,
                        "text_object_count": 0,
                        "smartart_reference_count": 0,
                        "anchors": [],
                    }
                )
                continue
            drawing_part = relationship.resolved_target
            try:
                root = package.parse_xml(drawing_part)
                drawing_rel_map = {rel.id: rel for rel in package.relationships(drawing_part)}
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        exc.code,
                        exc.message,
                        part=drawing_part,
                        details=exc.details,
                    )
                )
                drawings.append(
                    {
                        "relationship_id": rel_id,
                        "part": drawing_part,
                        "state": "parse_error",
                        "anchor_count": 0,
                        "chart_reference_count": 0,
                        "image_reference_count": 0,
                        "shape_count": 0,
                        "text_object_count": 0,
                        "smartart_reference_count": 0,
                        "anchors": [],
                    }
                )
                continue
            anchors: list[dict[str, Any]] = []
            anchor_links: dict[int, dict[str, Any]] = {}
            anchors_truncated = False
            for index, element in enumerate(
                (item for item in root if local_name(item.tag) in {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}),
                start=1,
            ):
                if remaining_anchor_records <= 0:
                    anchors_truncated = True
                    break
                anchor, projection, links = self._parse_drawing_anchor(
                    element,
                    index,
                    text_limits=DrawingTextLimits(
                        max_records=max(remaining_text_records, 0),
                        max_characters=max(remaining_text_characters, 0),
                        max_group_depth=self.options.max_drawing_group_depth,
                    ),
                )
                remaining_text_records -= int(projection["statistics"]["record_count"])
                remaining_text_characters -= int(projection["statistics"]["character_count"])
                anchors.append(anchor)
                anchor_links[index] = links
                remaining_anchor_records -= 1
            chart_anchor_map: dict[str, tuple[dict[str, Any], str]] = {}
            image_anchor_map: dict[str, tuple[dict[str, Any], str]] = {}
            for anchor in anchors:
                links = anchor_links[anchor["index"]]
                for child_rel_id, projected_rel_id in zip(
                    links["chart_relationship_ids"],
                    links["projected_chart_relationship_ids"],
                    strict=True,
                ):
                    chart_anchor_map[child_rel_id] = (anchor, projected_rel_id)
                for child_rel_id, projected_rel_id in zip(
                    links["image_relationship_ids"],
                    links["projected_image_relationship_ids"],
                    strict=True,
                ):
                    image_anchor_map[child_rel_id] = (anchor, projected_rel_id)
                if anchor.get("drawing_text_truncated"):
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            "DRAWING_TEXT_TRUNCATED",
                            "DrawingML text projection reached a configured safety limit.",
                            part=drawing_part,
                            location={"anchor_index": anchor["index"]},
                            details=anchor["drawing_text_truncated"],
                        )
                    )

                for smartart_reference in links["smartart_references"]:
                    relationship_ids = smartart_reference["raw_relationship_ids"]
                    projected_relationship_ids = smartart_reference["relationship_ids"]

                    smartart_record: dict[str, Any] = {
                        "drawing_part": drawing_part,
                        "anchor_index": anchor["index"],
                        "object_path": smartart_reference["object_path"],
                        "relationship_ids": projected_relationship_ids,
                        "data_part": None,
                        "state": "data_relationship_missing",
                        "display_order": "layout_dependent",
                        "text_points": [],
                    }
                    data_rel_id = relationship_ids.get("data")
                    data_relationship = drawing_rel_map.get(data_rel_id) if data_rel_id else None
                    if data_relationship is None:
                        smartart.append(smartart_record)
                        continue
                    if data_relationship.external:
                        smartart_record["state"] = "external_data_not_fetched"
                        smartart.append(smartart_record)
                        continue
                    if relationship_kind(data_relationship.type) != "diagram_data":
                        smartart_record["state"] = "unexpected_data_relationship_type"
                        smartart.append(smartart_record)
                        continue
                    data_part = data_relationship.resolved_target
                    smartart_record["data_part"] = data_part
                    if not data_part or not package.has_part(data_part):
                        smartart_record["state"] = "data_part_missing"
                        smartart.append(smartart_record)
                        continue
                    if data_part not in diagram_data_cache:
                        try:
                            diagram_data_cache[data_part] = parse_diagram_data(
                                package.parse_xml(data_part),
                                limits=DrawingTextLimits(
                                    max_records=max(remaining_text_records, 0),
                                    max_characters=max(remaining_text_characters, 0),
                                    max_group_depth=self.options.max_drawing_group_depth,
                                ),
                            )
                        except ExcelWikiError as exc:
                            self.diagnostics.append(
                                Diagnostic(
                                    "warning",
                                    exc.code,
                                    exc.message,
                                    part=data_part,
                                    location={"anchor_index": anchor["index"]},
                                    details=exc.details,
                                )
                            )
                            diagram_data_cache[data_part] = {
                                "state": "parse_error",
                                "display_order": "layout_dependent",
                                "text_points": [],
                            }
                    diagram_data = diagram_data_cache[data_part]
                    if data_part in emitted_diagram_data_parts and diagram_data.get("state") == "parsed":
                        smartart_record.update(
                            {
                                "state": "shared_data_part",
                                "data_model_ref": data_part,
                                "display_order": "layout_dependent",
                                "text_points": [],
                            }
                        )
                    else:
                        smartart_record.update(diagram_data)
                        emitted_diagram_data_parts.add(data_part)
                        statistics = diagram_data.get("statistics") or {}
                        remaining_text_records -= int(statistics.get("record_count", 0))
                        remaining_text_characters -= int(statistics.get("character_count", 0))
                    if any((smartart_record.get("truncated") or {}).values()):
                        self.diagnostics.append(
                            Diagnostic(
                                "warning",
                                "SMARTART_TEXT_TRUNCATED",
                                "SmartArt text projection reached a configured safety limit.",
                                part=data_part,
                                location={"anchor_index": anchor["index"]},
                                details=smartart_record["truncated"],
                            )
                        )
                    smartart.append(smartart_record)
            drawing_record = {
                "relationship_id": rel_id,
                "part": drawing_part,
                "state": "parsed",
                "anchor_count": len(anchors),
                "chart_reference_count": len(chart_anchor_map),
                "image_reference_count": len(image_anchor_map),
                "reference_failure_count": 0,
                "shape_count": sum(
                    1
                    for anchor in anchors
                    if anchor.get("object_type") in {"sp", "cxnSp", "grpSp", "contentPart"}
                ),
                "text_object_count": sum(len(anchor.get("text_objects", [])) for anchor in anchors),
                "smartart_reference_count": sum(
                    len(anchor.get("smartart_relationships", [])) for anchor in anchors
                ),
                "anchors_truncated": anchors_truncated,
                "anchors": anchors,
            }
            drawings.append(drawing_record)
            for chart_rel_id, (anchor, projected_chart_rel_id) in chart_anchor_map.items():
                chart_rel = drawing_rel_map.get(chart_rel_id)
                chart_state = None
                chart_part = chart_rel.resolved_target if chart_rel is not None else None
                if chart_rel is None:
                    chart_state = "missing_relationship"
                elif chart_rel.external:
                    chart_state = "external_not_fetched"
                elif relationship_kind(chart_rel.type) != "chart":
                    chart_state = "unexpected_relationship_type"
                elif not chart_part or not package.has_part(chart_part):
                    chart_state = "missing_part"
                if chart_state is not None:
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            "CHART_PART_UNAVAILABLE",
                            f"Chart relationship {projected_chart_rel_id} could not be parsed ({chart_state}).",
                            part=chart_part,
                            location={"anchor_index": anchor["index"]},
                        )
                    )
                    charts.append(
                        {
                            "relationship_id": projected_chart_rel_id,
                            "part": chart_part,
                            "state": chart_state,
                            "title": None,
                            "chart_types": [],
                            "series": [],
                            "additional_caches": [],
                            "cache_statistics": {"cache_count": 0, "point_count": 0},
                            "axes": [],
                            "pivot_source": None,
                            "anchor": anchor,
                        }
                    )
                    drawing_record["reference_failure_count"] += 1
                    continue
                try:
                    chart = self._parse_chart(package, chart_part, projected_chart_rel_id)
                except ExcelWikiError as exc:
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            exc.code,
                            exc.message,
                            part=chart_part,
                            location={"anchor_index": anchor["index"]},
                            details=exc.details,
                        )
                    )
                    charts.append(
                        {
                            "relationship_id": projected_chart_rel_id,
                            "part": chart_part,
                            "state": "parse_error",
                            "title": None,
                            "chart_types": [],
                            "series": [],
                            "additional_caches": [],
                            "cache_statistics": {"cache_count": 0, "point_count": 0},
                            "axes": [],
                            "pivot_source": None,
                            "anchor": anchor,
                        }
                    )
                    drawing_record["reference_failure_count"] += 1
                    continue
                chart["anchor"] = anchor
                charts.append(chart)
            for image_rel_id, (anchor, projected_image_rel_id) in image_anchor_map.items():
                image_rel = drawing_rel_map.get(image_rel_id)
                image_state = None
                if image_rel is None:
                    image_state = "missing_relationship"
                elif relationship_kind(image_rel.type) != "image":
                    image_state = "unexpected_relationship_type"
                elif not image_rel.external and (
                    not image_rel.resolved_target or not package.has_part(image_rel.resolved_target)
                ):
                    image_state = "missing_part"
                if image_state is not None:
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            "IMAGE_PART_UNAVAILABLE",
                            f"Image relationship {projected_image_rel_id} could not be parsed ({image_state}).",
                            part=image_rel.resolved_target if image_rel is not None else None,
                            location={"anchor_index": anchor["index"]},
                        )
                    )
                    images.append(
                        {
                            "relationship_id": projected_image_rel_id,
                            "part": image_rel.resolved_target if image_rel is not None else None,
                            "state": image_state,
                            "external": image_rel.external if image_rel is not None else False,
                            "target": None,
                            "target_redacted": False,
                            "content_type": None,
                            "anchor": anchor,
                        }
                    )
                    drawing_record["reference_failure_count"] += 1
                    continue
                target, target_redacted = (
                    self._external_target(image_rel.target)
                    if image_rel.external
                    else (image_rel.resolved_target, False)
                )
                images.append(
                    {
                        "relationship_id": projected_image_rel_id,
                        "part": image_rel.resolved_target,
                        "state": "external_reference" if image_rel.external else "parsed",
                        "external": image_rel.external,
                        "target": target,
                        "target_redacted": target_redacted,
                        "content_type": package.content_type(image_rel.resolved_target) if image_rel.resolved_target else None,
                        "anchor": anchor,
                    }
                )
            if drawing_record["reference_failure_count"]:
                drawing_record["state"] = "parsed_with_reference_errors"
        return drawings, charts, images, smartart

    def _parse_chart(self, package: OOXMLPackage, part: str, rel_id: str) -> dict[str, Any]:
        root = package.parse_xml(part)
        title = None
        series: list[dict[str, Any]] = []
        chart_types: set[str] = set()
        axes: list[dict[str, Any]] = []
        captured_cache_elements: set[int] = set()
        for element in root.iter():
            name = local_name(element.tag)
            if name.endswith("Chart") and name not in {"chart", "chartSpace"}:
                chart_types.add(name)
            elif name in {"catAx", "valAx", "dateAx", "serAx"}:
                axis_title = next(
                    (all_text(item) for item in element if local_name(item.tag) == "title"),
                    None,
                )
                axes.append({"type": name, "title": axis_title or None, "attributes": dict(element.attrib)})
        title_elements = [element for element in root.iter() if local_name(element.tag) == "title"]
        if title_elements:
            title_values = [
                element.text
                for element in title_elements[0].iter()
                if local_name(element.tag) == "v" and element.text is not None
            ]
            title_text = title_values[0] if title_values else all_text(title_elements[0])
            title = title_text or None
        for series_element in root.iter():
            if local_name(series_element.tag) != "ser":
                continue
            record: dict[str, Any] = {
                "index": None,
                "order": None,
                "name": None,
                "sources": {},
                "formulas": [],
                "cached_value_sample": [],
            }
            for child in series_element:
                name = local_name(child.tag)
                if name in {"idx", "order"}:
                    record["index" if name == "idx" else "order"] = int_attr(child.attrib.get("val"))
                    continue
                if name not in {"tx", "cat", "val", "xVal", "yVal", "bubbleSize"}:
                    continue
                captured_cache_elements.update(
                    id(item)
                    for item in child.iter()
                    if local_name(item.tag) in VALUE_CONTAINER_KINDS
                )
                source = parse_chart_source(child)
                formulas = source["formulas"]
                values = source["cached_value_sample"]
                source["formula_analysis"] = [
                    analyze_formula(formula, current_sheet="").as_dict()
                    for formula in formulas
                ]
                record["sources"][name] = source
                record["formulas"].extend(formulas)
                record["cached_value_sample"].extend(values)
                if name == "tx":
                    record["name"] = values[0] if values else (formulas[0] if formulas else all_text(child) or None)
            series.append(record)

        additional_caches: list[dict[str, Any]] = []
        stack: list[tuple[Any, list[int], list[str]]] = [(root, [], [local_name(root.tag)])]
        while stack:
            element, xml_path, name_path = stack.pop()
            if local_name(element.tag) in VALUE_CONTAINER_KINDS and id(element) not in captured_cache_elements:
                additional_caches.append(
                    {
                        "ordinal": len(additional_caches),
                        "xml_path": xml_path,
                        "element_path": "/".join(name_path),
                        "cache": parse_chart_cache(element),
                    }
                )
            children = list(element)
            stack.extend(
                (child, [*xml_path, index], [*name_path, local_name(child.tag)])
                for index, child in reversed(list(enumerate(children)))
            )

        caches = [
            cache
            for record in series
            for source in record["sources"].values()
            for binding in source.get("bindings", [])
            for cache in ([binding["cache"]] if isinstance(binding.get("cache"), dict) else [])
        ]
        caches.extend(
            cache
            for record in series
            for source in record["sources"].values()
            for binding in source.get("bindings", [])
            for cache in binding.get("caches", [])
            if isinstance(cache, dict)
        )
        caches.extend(item["cache"] for item in additional_caches)
        pivot_source = next((element for element in root.iter() if local_name(element.tag) == "pivotSource"), None)
        return {
            "relationship_id": rel_id,
            "part": part,
            "state": "parsed",
            "title": title,
            "chart_types": sorted(chart_types),
            "series": series,
            "additional_caches": additional_caches,
            "cache_statistics": {
                "cache_count": len(caches),
                "point_count": sum(int(cache.get("observed_total_point_count") or 0) for cache in caches),
            },
            "axes": axes,
            "pivot_source": dict(pivot_source.attrib) if pivot_source is not None else None,
        }

    def _parse_comments(self, package: OOXMLPackage, sheet_part: str) -> list[dict[str, Any]]:
        relationship = package.find_relationship(sheet_part, "comments")
        if not relationship or not relationship.resolved_target or not package.has_part(relationship.resolved_target):
            return []
        root = package.parse_xml(relationship.resolved_target)
        authors: list[str] = []
        comments: list[dict[str, Any]] = []
        for child in root:
            name = local_name(child.tag)
            if name == "authors":
                authors = [author.text or "" for author in child if local_name(author.tag) == "author"]
            elif name == "commentList":
                for comment in child:
                    if local_name(comment.tag) != "comment":
                        continue
                    author_id = int_attr(comment.attrib.get("authorId"))
                    text_element = next((item for item in comment if local_name(item.tag) == "text"), None)
                    runs = text_runs(text_element) if text_element is not None else []
                    comments.append(
                        {
                            "ref": comment.attrib.get("ref"),
                            "author_id": author_id,
                            "author": authors[author_id] if author_id is not None and 0 <= author_id < len(authors) else None,
                            "text": "".join(run["text"] for run in runs),
                            "runs": runs,
                        }
                    )
        return comments

    def _parse_non_worksheet(self, package: OOXMLPackage, sheet_meta: dict[str, Any]) -> dict[str, Any]:
        relationships = package.relationships(sheet_meta["part"])
        rel_map = {relationship.id: relationship for relationship in relationships}
        all_drawing_rel_ids = [
            relationship.id
            for relationship in relationships
            if relationship_kind(relationship.type) == "drawing"
        ]
        relationship_limit = max(self.options.max_feature_records_per_sheet, 0)
        drawing_rel_ids = all_drawing_rel_ids[:relationship_limit]
        drawing_relationships_truncated = len(drawing_rel_ids) < len(all_drawing_rel_ids)
        drawings, charts, images, smartart = self._parse_drawings(
            package,
            rel_map,
            drawing_rel_ids,
        )
        drawing_anchors_truncated = any(drawing.get("anchors_truncated", False) for drawing in drawings)
        drawing_references_truncated = any(
            anchor.get("drawing_references_truncated", False)
            for drawing in drawings
            for anchor in drawing.get("anchors", [])
        )
        parsed_chart_parts = {chart.get("part") for chart in charts if chart.get("part")}
        all_direct_chart_relationships = [
            relationship
            for relationship in relationships
            if relationship_kind(relationship.type) == "chart"
        ]
        direct_chart_relationships = all_direct_chart_relationships[:relationship_limit]
        chart_relationships_truncated = len(direct_chart_relationships) < len(all_direct_chart_relationships)
        for relationship in direct_chart_relationships:
            chart_part = relationship.resolved_target
            if chart_part in parsed_chart_parts:
                continue
            if relationship.external or not chart_part or not package.has_part(chart_part):
                charts.append(
                    {
                        "relationship_id": relationship.id,
                        "part": chart_part,
                        "state": "external_not_fetched" if relationship.external else "missing_part",
                        "title": None,
                        "chart_types": [],
                        "series": [],
                        "additional_caches": [],
                        "cache_statistics": {"cache_count": 0, "point_count": 0},
                        "axes": [],
                        "pivot_source": None,
                    }
                )
                continue
            try:
                charts.append(self._parse_chart(package, chart_part, relationship.id))
            except ExcelWikiError as exc:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        exc.code,
                        exc.message,
                        part=chart_part,
                        details=exc.details,
                    )
                )
                charts.append(
                    {
                        "relationship_id": relationship.id,
                        "part": chart_part,
                        "state": "parse_error",
                        "title": None,
                        "chart_types": [],
                        "series": [],
                        "additional_caches": [],
                        "cache_statistics": {"cache_count": 0, "point_count": 0},
                        "axes": [],
                        "pivot_source": None,
                    }
                )
        if (
            drawing_relationships_truncated
            or drawing_anchors_truncated
            or drawing_references_truncated
            or chart_relationships_truncated
        ):
            truncated_features = [
                name
                for name, value in (
                    ("drawing_relationships", drawing_relationships_truncated),
                    ("drawing_anchors", drawing_anchors_truncated),
                    ("drawing_references", drawing_references_truncated),
                    ("chart_relationships", chart_relationships_truncated),
                )
                if value
            ]
            self.diagnostics.append(
                Diagnostic(
                    "warning",
                    "FEATURE_OUTPUT_TRUNCATED",
                    f"Sheet features for {sheet_meta['name']} reached the configured limit.",
                    part=sheet_meta["part"],
                    location={"sheet": sheet_meta["name"]},
                    details={
                        "features": truncated_features,
                        "limit_per_feature": self.options.max_feature_records_per_sheet,
                    },
                )
            )
        truncation = _empty_truncation_state()
        truncation["drawing_relationships"] = drawing_relationships_truncated
        truncation["drawing_anchors"] = drawing_anchors_truncated
        truncation["drawing_references"] = drawing_references_truncated
        truncation["chart_relationships"] = chart_relationships_truncated
        return {
            **sheet_meta,
            "declared_dimension": None,
            "observed_dimension": None,
            "statistics": {"cell_count": 0, "formula_count": 0, "value_count": 0, "row_count": 0},
            "rows": [],
            "columns": [],
            "pane": None,
            "selections": [],
            "merge_cells": [],
            "hyperlinks": [],
            "auto_filter": None,
            "protection": None,
            "drawings": drawings,
            "charts": charts,
            "images": images,
            "smartart": smartart,
            "tables": [],
            "data_validations": [],
            "conditional_formatting": [],
            "sparklines": [],
            "comments": [],
            "threaded_comments": [],
            "pivot_tables": [],
            "query_tables": [],
            "extensions": [],
            "legacy_drawings": [],
            "sample_cells": [],
            "cells": [],
            "formulas": [],
            "truncated": truncation,
        }

    @staticmethod
    def _missing_sheet_summary(sheet_meta: dict[str, Any]) -> dict[str, Any]:
        return {
            **sheet_meta,
            "declared_dimension": None,
            "observed_dimension": None,
            "statistics": {"cell_count": 0, "formula_count": 0, "value_count": 0, "row_count": 0},
            "rows": [],
            "columns": [],
            "pane": None,
            "selections": [],
            "merge_cells": [],
            "hyperlinks": [],
            "auto_filter": None,
            "protection": None,
            "drawings": [],
            "charts": [],
            "images": [],
            "smartart": [],
            "tables": [],
            "data_validations": [],
            "conditional_formatting": [],
            "sparklines": [],
            "comments": [],
            "threaded_comments": [],
            "pivot_tables": [],
            "query_tables": [],
            "extensions": [],
            "legacy_drawings": [],
            "sample_cells": [],
            "cells": [],
            "formulas": [],
            "truncated": _empty_truncation_state(),
        }

    def _external_target(self, target: str | None) -> tuple[str | None, bool]:
        if not self.options.redact_external_targets:
            return target, False
        return redact_external_target(target)

    def _relationship_record(self, relationship: Relationship) -> dict[str, Any]:
        target, redacted = (
            self._external_target(relationship.target)
            if relationship.external
            else (relationship.target, False)
        )
        return {
            "source": relationship.source,
            "id": relationship.id,
            "type": relationship.type,
            "target": target,
            "target_redacted": redacted,
            "target_mode": relationship.target_mode,
            "resolved_target": relationship.resolved_target,
        }

    def _relationship_summary(self, relationship: Relationship) -> dict[str, Any]:
        target, redacted = (
            self._external_target(relationship.target)
            if relationship.external
            else (relationship.target, False)
        )
        return {
            "id": relationship.id,
            "type": relationship.type,
            "kind": relationship_kind(relationship.type),
            "target": target,
            "target_redacted": redacted,
            "target_mode": relationship.target_mode,
            "resolved_target": relationship.resolved_target,
            "external": relationship.external,
        }

    def _build_unknown_inventory(self, parts: list[dict], relationships: list[dict]) -> dict[str, Any]:
        unknown_rels = [rel for rel in relationships if relationship_kind(rel["type"]) == "unknown"]
        unknown_content = [
            part
            for part in parts
            if part.get("content_type") is None
            or (
                part.get("content_type", "").startswith("application/vnd.")
                and not any(
                    marker in part.get("content_type", "")
                    for marker in (
                        "spreadsheetml",
                        "drawingml",
                        "openxmlformats-package",
                        "ms-office",
                    )
                )
            )
        ]
        return {
            "unknown_relationships": unknown_rels if self.options.include_unknown_xml_inventory else [],
            "unknown_content_types": unknown_content if self.options.include_unknown_xml_inventory else [],
        }

    @staticmethod
    def _format_summary(
        package: OOXMLPackage,
        workbook: dict[str, Any],
        workbook_part: str,
        parts: list[dict],
        relationships: list[dict],
    ) -> dict[str, Any]:
        workbook_content_type = package.content_type(workbook_part) or ""
        macro_enabled = "macroEnabled" in workbook_content_type or any(
            relationship_kind(rel["type"]) == "vba_project" for rel in relationships
        )
        workbook_namespace = workbook.get("namespace") or ""
        if workbook_namespace.startswith("http://purl.oclc.org/ooxml/"):
            conformance = "strict"
        elif "schemas.openxmlformats.org/spreadsheetml" in workbook_namespace:
            conformance = "transitional"
        else:
            conformance = "unknown_or_vendor"
        return {
            "container": "opc-zip",
            "conformance": conformance,
            "workbook_part": workbook_part,
            "workbook_namespace": workbook_namespace or None,
            "workbook_content_type": workbook_content_type,
            "macro_enabled": macro_enabled,
            "encrypted": False,
        }

    @staticmethod
    def _feature_coverage(
        parts: list[dict],
        relationships: list[dict],
        sheets: list[dict],
        *,
        integrations: dict[str, Any] | None = None,
        workbook: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        rel_kinds = collections.Counter(relationship_kind(rel["type"]) for rel in relationships)
        sparkline_count = sum(len(sheet.get("sparklines", [])) for sheet in sheets)
        pivot_count = sum(len(sheet.get("pivot_tables", [])) for sheet in sheets)
        query_count = sum(len(sheet.get("query_tables", [])) for sheet in sheets)
        threaded_count = sum(len(sheet.get("threaded_comments", [])) for sheet in sheets)
        drawing_text_count = sum(
            len(anchor.get("text_objects", []))
            for sheet in sheets
            for drawing in sheet.get("drawings", [])
            for anchor in drawing.get("anchors", [])
        )
        smartart_count = sum(len(sheet.get("smartart", [])) for sheet in sheets)
        drawing_records = [drawing for sheet in sheets for drawing in sheet.get("drawings", [])]
        parsed_drawing_count = sum(
            drawing.get("state") in {"parsed", "parsed_with_reference_errors"}
            for drawing in drawing_records
        )
        drawing_failure_count = sum(drawing.get("state") != "parsed" for drawing in drawing_records)
        drawing_truncated = any(
            sheet.get("truncated", {}).get("drawing_relationships")
            or sheet.get("truncated", {}).get("drawing_anchors")
            or sheet.get("truncated", {}).get("drawing_references")
            or sheet.get("truncated", {}).get("drawing_text")
            for sheet in sheets
        )
        chart_records = [chart for sheet in sheets for chart in sheet.get("charts", [])]
        parsed_chart_count = sum(chart.get("state") == "parsed" for chart in chart_records)
        chart_failure_count = sum(chart.get("state") != "parsed" for chart in chart_records)
        chart_discovery_truncated = any(
            sheet.get("truncated", {}).get("drawing_relationships")
            or sheet.get("truncated", {}).get("drawing_anchors")
            or sheet.get("truncated", {}).get("drawing_references")
            for sheet in sheets
        )
        parsed_smartart_count = sum(
            item.get("state") in {"parsed", "shared_data_part"}
            for sheet in sheets
            for item in sheet.get("smartart", [])
        )
        smartart_failure_count = smartart_count - parsed_smartart_count
        smartart_truncated = any(
            sheet.get("truncated", {}).get("smartart_text")
            for sheet in sheets
        )
        chart_cache_count = sum(
            int((chart.get("cache_statistics") or {}).get("cache_count", 0))
            for sheet in sheets
            for chart in sheet.get("charts", [])
        )
        chart_cache_point_count = sum(
            int((chart.get("cache_statistics") or {}).get("point_count", 0))
            for sheet in sheets
            for chart in sheet.get("charts", [])
        )
        image_records = [image for sheet in sheets for image in sheet.get("images", [])]
        parsed_image_count = sum(
            image.get("state") in {"parsed", "external_reference"}
            for image in image_records
        )
        image_failure_count = len(image_records) - parsed_image_count
        formula_records = [cell for sheet in sheets for cell in sheet.get("formulas", [])]
        ast_states = collections.Counter(
            ((cell.get("formula") or {}).get("ast") or {}).get("state", "not_present")
            for cell in formula_records
        )
        dynamic_count = sum(
            1
            for cell in formula_records
            if ((cell.get("formula") or {}).get("dynamic_array") or {}).get("candidate")
        )
        integrations = integrations or {}
        workbook = workbook or {}
        power_query = integrations.get("power_query", {})
        data_model = integrations.get("data_model", {})
        metadata = workbook.get("metadata") or {}
        if not rel_kinds["chart"] and not chart_records:
            chart_state = "not_present"
            chart_cache_state = "not_present"
        elif parsed_chart_count == 0:
            chart_state = "not_parsed"
            chart_cache_state = "not_parsed"
        elif chart_failure_count or chart_discovery_truncated or parsed_chart_count < rel_kinds["chart"]:
            chart_state = "partially_parsed_with_errors"
            chart_cache_state = "partially_parsed"
        else:
            chart_state = "partially_parsed"
            chart_cache_state = "parsed_complete"

        if not rel_kinds["drawing"] and not drawing_records:
            drawing_state = "not_present"
        elif parsed_drawing_count == 0:
            drawing_state = "not_parsed"
        elif drawing_failure_count or parsed_drawing_count < rel_kinds["drawing"]:
            drawing_state = "partially_parsed_with_errors"
        elif drawing_truncated:
            drawing_state = "parsed_with_truncation"
        else:
            drawing_state = "parsed_anchors_and_text"

        if not smartart_count and not rel_kinds["diagram_data"]:
            smartart_state = "not_present"
        elif parsed_smartart_count == 0:
            smartart_state = "not_parsed"
        elif smartart_failure_count:
            smartart_state = "partially_parsed_with_errors"
        elif smartart_truncated:
            smartart_state = "parsed_with_truncation"
        else:
            smartart_state = "parsed_data_model_text"

        if not image_records and not rel_kinds["image"]:
            image_state = "not_present"
        elif parsed_image_count == 0:
            image_state = "not_parsed"
        elif image_failure_count:
            image_state = "partially_parsed_with_errors"
        else:
            image_state = "parsed_references"
        return {
            "cells": {"state": "parsed"},
            "formulas": {
                "state": "parsed_without_execution",
                "shared_formula_expansion": "parsed",
                "structured_references": "parsed_and_resolved_when_static",
                "defined_name_references": "parsed",
                "ast": "parsed_with_fallback",
                "ast_state_counts": dict(ast_states),
                "let_lambda_scope": "parsed",
                "dynamic_references": "partially_resolved",
                "dynamic_array_candidates": dynamic_count,
            },
            "dynamic_array_metadata": {
                "state": "parsed" if metadata.get("dynamic_array_metadata_present") else "not_present",
                "metadata_part": workbook.get("metadata_part"),
            },
            "styles": {
                "state": "parsed_effective" if any("styles" in (part.get("content_type") or "") for part in parts) else "not_present",
            },
            "tables": {"state": "parsed" if rel_kinds["table"] else "not_present", "count": rel_kinds["table"]},
            "charts": {
                "state": chart_state,
                "count": rel_kinds["chart"],
                "record_count": len(chart_records),
                "parsed_count": parsed_chart_count,
                "failure_count": chart_failure_count,
                "serialized_cache_values": chart_cache_state,
                "serialized_cache_count": chart_cache_count,
                "serialized_cache_point_count": chart_cache_point_count,
            },
            "drawings": {
                "state": drawing_state,
                "count": rel_kinds["drawing"],
                "record_count": len(drawing_records),
                "parsed_count": parsed_drawing_count,
                "failure_count": drawing_failure_count,
                "text_object_count": drawing_text_count,
                "ocr": "not_used",
            },
            "images": {
                "state": image_state,
                "count": rel_kinds["image"],
                "record_count": len(image_records),
                "parsed_count": parsed_image_count,
                "failure_count": image_failure_count,
                "ocr": "not_used",
            },
            "smartart": {
                "state": smartart_state,
                "count": smartart_count,
                "parsed_count": parsed_smartart_count,
                "failure_count": smartart_failure_count,
                "display_order": "layout_dependent" if smartart_count else "not_present",
            },
            "sparklines": {"state": "parsed" if sparkline_count else "not_present", "count": sparkline_count},
            "legacy_comments": {"state": "parsed" if rel_kinds["comments"] else "not_present", "count": rel_kinds["comments"]},
            "threaded_comments": {"state": "parsed" if rel_kinds["threaded_comments"] else "not_present", "count": threaded_count},
            "pivot_tables": {"state": "parsed_metadata" if rel_kinds["pivot_table"] else "not_present", "count": pivot_count},
            "pivot_caches": {"state": "parsed_metadata" if rel_kinds["pivot_cache_definition"] else "not_present", "count": rel_kinds["pivot_cache_definition"]},
            "query_tables": {"state": "parsed_metadata" if rel_kinds["query_table"] else "not_present", "count": query_count},
            "connections": {"state": "parsed_metadata" if rel_kinds["connections"] else "not_present", "count": rel_kinds["connections"]},
            "external_links": {"state": "parsed_metadata" if rel_kinds["external_link"] else "not_present", "count": rel_kinds["external_link"]},
            "power_query": {
                "state": power_query.get("state", "not_present"),
                "query_count": power_query.get("statistics", {}).get("query_count", 0),
            },
            "data_model": {
                "state": data_model.get("state", "not_present"),
                "relationship_count": data_model.get("statistics", {}).get("relationship_count", 0),
            },
            "slicers": {"state": "parsed_metadata" if rel_kinds["slicer"] or rel_kinds["slicer_cache"] else "not_present", "count": rel_kinds["slicer"] + rel_kinds["slicer_cache"]},
            "timelines": {"state": "parsed_metadata" if rel_kinds["timeline"] or rel_kinds["timeline_cache"] else "not_present", "count": rel_kinds["timeline"] + rel_kinds["timeline_cache"]},
            "vba": {"state": "inventory_only" if rel_kinds["vba_project"] else "not_present", "count": rel_kinds["vba_project"]},
            "unknown_relationships": {"state": "opaque" if rel_kinds["unknown"] else "not_present", "count": rel_kinds["unknown"]},
        }
