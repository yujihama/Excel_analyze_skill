from __future__ import annotations

import collections
import json
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from typing import Any

from .formula import normalize_formula_text
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir


@dataclass(slots=True)
class DiffOptions:
    """Controls semantic workbook comparison output."""

    include_impact: bool = True
    max_changes: int = 10_000
    max_impact_nodes: int = 5_000
    impact_depth: int = 10


def _stable(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)


def _value_change(before: Any, after: Any) -> dict[str, Any] | None:
    if _stable(before) == _stable(after):
        return None
    return {"before": before, "after": after}


def _index(records: Iterable[dict[str, Any]], key: Callable[[dict[str, Any]], str]) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    for record in records:
        result[key(record)] = record
    return result


def _formula_text(cell: dict[str, Any]) -> str | None:
    formula = cell.get("formula") or {}
    return normalize_formula_text(formula.get("effective_text") or formula.get("raw_text"))


def _formula_signature(cell: dict[str, Any]) -> dict[str, Any]:
    formula = cell.get("formula") or {}
    return {
        "text": _formula_text(cell),
        "type": formula.get("type"),
        "shared_index": formula.get("shared_index"),
        "array_ref": formula.get("ref"),
        "references": formula.get("references", []),
        "structured_references": formula.get("structured_references", []),
        "defined_name_references": formula.get("defined_name_references", []),
    }


def _sheet_signature(sheet: dict[str, Any]) -> dict[str, Any]:
    return {
        "type": sheet.get("type"),
        "state": sheet.get("state"),
        "declared_dimension": sheet.get("declared_dimension"),
        "observed_dimension": sheet.get("observed_dimension"),
        "statistics": sheet.get("statistics", {}),
        "merged_cells": sheet.get("merged_cells", sheet.get("merge_cells", [])),
        "data_validations": sheet.get("data_validations", []),
        "conditional_formatting": sheet.get("conditional_formatting", []),
        "tables": sheet.get("tables", []),
        "charts": sheet.get("charts", []),
        "pivot_tables": sheet.get("pivot_tables", []),
        "query_tables": sheet.get("query_tables", []),
        "sparklines": sheet.get("sparklines", []),
        "comments": sheet.get("comments", []),
        "threaded_comments": sheet.get("threaded_comments", []),
    }


def _record_changes(
    before: dict[str, dict[str, Any]],
    after: dict[str, dict[str, Any]],
    *,
    signature: Callable[[dict[str, Any]], Any] = lambda value: value,
    max_changes: int,
) -> dict[str, Any]:
    before_keys = set(before)
    after_keys = set(after)
    added_keys = sorted(after_keys - before_keys)
    removed_keys = sorted(before_keys - after_keys)
    common = sorted(before_keys & after_keys)
    modified_keys = [key for key in common if _stable(signature(before[key])) != _stable(signature(after[key]))]

    truncated = False

    def bounded(keys: list[str], index: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
        nonlocal truncated
        if len(keys) > max_changes:
            truncated = True
        return [{"key": key, "value": index[key]} for key in keys[:max_changes]]

    modified: list[dict[str, Any]] = []
    for key in modified_keys[:max_changes]:
        modified.append(
            {
                "key": key,
                "before": before[key],
                "after": after[key],
            }
        )
    if len(modified_keys) > max_changes:
        truncated = True
    return {
        "added": bounded(added_keys, after),
        "removed": bounded(removed_keys, before),
        "modified": modified,
        "counts": {
            "added": len(added_keys),
            "removed": len(removed_keys),
            "modified": len(modified_keys),
            "unchanged": len(common) - len(modified_keys),
        },
        "truncated": truncated,
    }


def _formula_index(inspection: dict[str, Any]) -> dict[str, dict[str, Any]]:
    formulas: dict[str, dict[str, Any]] = {}
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            key = f"{sheet['name']}!{cell['address']}"
            formulas[key] = {
                "cell": key,
                "sheet": sheet["name"],
                "address": cell["address"],
                "formula": cell.get("formula"),
                "cached_value": cell.get("value"),
                "style": cell.get("style"),
                "provenance": cell.get("provenance"),
            }
    return formulas


def _table_index(inspection: dict[str, Any]) -> dict[str, dict[str, Any]]:
    records: dict[str, dict[str, Any]] = {}
    for sheet in inspection.get("sheets", []):
        for table in sheet.get("tables", []):
            name = table.get("display_name") or table.get("name") or table.get("ref") or table.get("part")
            records[f"{sheet['name']}!{name}"] = {"sheet": sheet["name"], **table}
    return records


def _chart_index(inspection: dict[str, Any]) -> dict[str, dict[str, Any]]:
    records: dict[str, dict[str, Any]] = {}
    for sheet in inspection.get("sheets", []):
        for index, chart in enumerate(sheet.get("charts", []), start=1):
            name = chart.get("title") or chart.get("part") or str(index)
            records[f"{sheet['name']}!{name}#{index}"] = {"sheet": sheet["name"], **chart}
    return records


def _defined_name_key(record: dict[str, Any]) -> str:
    return f"{record.get('local_sheet_id')}:{record.get('name')}"


def _connection_key(record: dict[str, Any]) -> str:
    return str(record.get("id") or record.get("name") or record.get("part"))


def _external_link_key(record: dict[str, Any]) -> str:
    return str(record.get("external_target") or record.get("target") or record.get("part"))


def _pivot_cache_key(record: dict[str, Any]) -> str:
    return str(record.get("cache_id") or record.get("part"))


def _detect_sheet_renames(
    before_sheets: dict[str, dict[str, Any]],
    after_sheets: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    before_by_identity: dict[str, str] = {}
    after_by_identity: dict[str, str] = {}
    for name, sheet in before_sheets.items():
        identity = str(sheet.get("sheet_id") or sheet.get("part") or "")
        if identity:
            before_by_identity[identity] = name
    for name, sheet in after_sheets.items():
        identity = str(sheet.get("sheet_id") or sheet.get("part") or "")
        if identity:
            after_by_identity[identity] = name
    return [
        {"identity": identity, "before": before_by_identity[identity], "after": after_by_identity[identity]}
        for identity in sorted(set(before_by_identity) & set(after_by_identity))
        if before_by_identity[identity] != after_by_identity[identity]
    ]


def _impact_analysis(
    before: dict[str, Any],
    after: dict[str, Any],
    changed_cells: list[str],
    *,
    steering: dict[str, Any] | None,
    options: DiffOptions,
) -> dict[str, Any]:
    # Impact is computed on the resulting workbook. Incoming dependency edges
    # identify formulas/charts/names that consume a changed node.
    ir = build_application_ir(after, steering=steering)
    nodes = {node["id"]: node for node in ir.get("nodes", [])}
    incoming: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for edge in ir.get("edges", []):
        incoming[edge["to"]].append(edge)

    def cell_id(cell: str) -> str | None:
        # IR IDs are URL-quoted but ordinary Excel addresses remain unchanged.
        exact = f"cell:{cell}"
        if exact in nodes:
            return exact
        return next((node_id for node_id, node in nodes.items() if node.get("name") == cell), None)

    impacted: dict[str, dict[str, Any]] = {}
    queue: collections.deque[tuple[str, int, str]] = collections.deque()
    for changed in changed_cells:
        node_id = cell_id(changed)
        if node_id:
            queue.append((node_id, 0, changed))
    visited: set[tuple[str, str]] = set()
    truncated = False
    while queue:
        target_id, depth, root = queue.popleft()
        if depth >= options.impact_depth:
            continue
        for edge in incoming.get(target_id, []):
            source_id = edge["from"]
            key = (root, source_id)
            if key in visited:
                continue
            visited.add(key)
            node = nodes.get(source_id, {"id": source_id})
            existing = impacted.get(source_id)
            record = {
                "node": node,
                "minimum_depth": depth + 1,
                "changed_roots": [root],
                "via_edge_types": [edge["type"]],
            }
            if existing:
                existing["minimum_depth"] = min(existing["minimum_depth"], depth + 1)
                if root not in existing["changed_roots"]:
                    existing["changed_roots"].append(root)
                if edge["type"] not in existing["via_edge_types"]:
                    existing["via_edge_types"].append(edge["type"])
            else:
                impacted[source_id] = record
                if len(impacted) >= options.max_impact_nodes:
                    truncated = bool(queue or incoming.get(source_id))
                    queue.clear()
                    break
            queue.append((source_id, depth + 1, root))

    impacted_records = sorted(
        impacted.values(),
        key=lambda item: (item["minimum_depth"], item["node"].get("type", ""), item["node"].get("name", "")),
    )
    sheets = sorted(
        {
            item["node"].get("sheet")
            for item in impacted_records
            if item["node"].get("sheet")
        }
    )
    return {
        "changed_formula_cells": changed_cells,
        "impacted_nodes": impacted_records,
        "affected_sheets": sheets,
        "truncated": truncated,
        "scope": "static dependencies in the after workbook; runtime side effects are not included",
    }


def compare_inspections(
    before: dict[str, Any],
    after: dict[str, Any],
    *,
    steering: dict[str, Any] | None = None,
    options: DiffOptions | None = None,
) -> dict[str, Any]:
    """Compare two normalized inspection documents semantically.

    Volatile values such as generated timestamps are intentionally excluded.
    Formulas compare their effective formula text, so shared-formula followers
    are compared after deterministic expansion.
    """

    options = options or DiffOptions()
    before_sheets = _index(before.get("sheets", []), lambda item: item["name"])
    after_sheets = _index(after.get("sheets", []), lambda item: item["name"])
    sheet_changes = _record_changes(
        before_sheets,
        after_sheets,
        signature=_sheet_signature,
        max_changes=options.max_changes,
    )
    sheet_changes["renamed"] = _detect_sheet_renames(before_sheets, after_sheets)

    before_formulas = _formula_index(before)
    after_formulas = _formula_index(after)
    formula_changes = _record_changes(
        before_formulas,
        after_formulas,
        signature=_formula_signature,
        max_changes=options.max_changes,
    )
    before_names = _index(before.get("workbook", {}).get("defined_names", []), _defined_name_key)
    after_names = _index(after.get("workbook", {}).get("defined_names", []), _defined_name_key)
    defined_name_changes = _record_changes(before_names, after_names, max_changes=options.max_changes)
    table_changes = _record_changes(
        _table_index(before),
        _table_index(after),
        max_changes=options.max_changes,
    )
    chart_changes = _record_changes(
        _chart_index(before),
        _chart_index(after),
        max_changes=options.max_changes,
    )
    connection_changes = _record_changes(
        _index(before.get("integrations", {}).get("connections", []), _connection_key),
        _index(after.get("integrations", {}).get("connections", []), _connection_key),
        max_changes=options.max_changes,
    )
    external_link_changes = _record_changes(
        _index(before.get("integrations", {}).get("external_links", []), _external_link_key),
        _index(after.get("integrations", {}).get("external_links", []), _external_link_key),
        max_changes=options.max_changes,
    )
    pivot_cache_changes = _record_changes(
        _index(before.get("integrations", {}).get("pivot_caches", []), _pivot_cache_key),
        _index(after.get("integrations", {}).get("pivot_caches", []), _pivot_cache_key),
        max_changes=options.max_changes,
    )

    workbook_fields: dict[str, Any] = {}
    for key, before_value, after_value in (
        ("properties", before.get("workbook", {}).get("properties"), after.get("workbook", {}).get("properties")),
        ("calculation", before.get("workbook", {}).get("calculation"), after.get("workbook", {}).get("calculation")),
        ("protection", before.get("workbook", {}).get("protection"), after.get("workbook", {}).get("protection")),
        ("format", before.get("format"), after.get("format")),
        ("styles", before.get("styles"), after.get("styles")),
    ):
        change = _value_change(before_value, after_value)
        if change:
            workbook_fields[key] = change

    all_sections = {
        "sheets": sheet_changes,
        "formulas": formula_changes,
        "defined_names": defined_name_changes,
        "tables": table_changes,
        "charts": chart_changes,
        "connections": connection_changes,
        "external_links": external_link_changes,
        "pivot_caches": pivot_cache_changes,
    }
    total_counts = collections.Counter()
    for section in all_sections.values():
        total_counts.update({key: int(value) for key, value in section.get("counts", {}).items() if key != "unchanged"})
    changed_formula_cells = sorted(
        [item["key"] for item in formula_changes["added"]]
        + [item["key"] for item in formula_changes["removed"]]
        + [item["key"] for item in formula_changes["modified"]]
    )
    impact = None
    if options.include_impact and changed_formula_cells:
        impact = _impact_analysis(
            before,
            after,
            changed_formula_cells,
            steering=steering,
            options=options,
        )

    truncated = any(section.get("truncated") for section in all_sections.values()) or bool(
        impact and impact.get("truncated")
    )
    change_count = sum(total_counts.values()) + len(workbook_fields)
    return {
        "schema_version": "1.0",
        "status": "changed" if change_count else "unchanged",
        "before": before.get("source", {}),
        "after": after.get("source", {}),
        "summary": {
            "change_count": change_count,
            "added": total_counts["added"],
            "removed": total_counts["removed"],
            "modified": total_counts["modified"],
            "workbook_property_changes": len(workbook_fields),
            "changed_formula_cells": len(changed_formula_cells),
            "truncated": truncated,
        },
        "workbook": workbook_fields,
        **all_sections,
        "impact": impact,
        "analysis_scope": {
            "comparison": "static OOXML semantics",
            "formula_comparison": "effective formula text after shared-formula expansion",
            "formula_results": "cached values are reported but not recalculated",
            "runtime_behavior": "not compared",
        },
    }


def compare_workbooks(
    before_path: str,
    after_path: str,
    *,
    inspection_options: InspectionOptions | None = None,
    steering: dict[str, Any] | None = None,
    diff_options: DiffOptions | None = None,
) -> dict[str, Any]:
    before = WorkbookInspector(before_path, options=inspection_options).inspect()
    after = WorkbookInspector(after_path, options=inspection_options).inspect()
    return compare_inspections(before, after, steering=steering, options=diff_options)
