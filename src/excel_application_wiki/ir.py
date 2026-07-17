from __future__ import annotations

import collections
from typing import Any
from urllib.parse import quote

from .formula import analyze_formula, extract_formula_references
from .steering import sheet_is_excluded, sheet_role_override
from .structured import resolve_structured_reference
from .xmlutil import parse_range, split_cell_reference

_INPUT_WORDS = ("入力", "input", "entry", "フォーム", "form", "記入")
_CALC_WORDS = ("計算", "calc", "集計", "summary", "work", "処理")
_OUTPUT_WORDS = ("出力", "帳票", "report", "dashboard", "ダッシュボード", "結果", "print")
_DATA_WORDS = ("マスタ", "master", "data", "raw", "データ", "一覧", "list")


def _id(kind: str, value: str) -> str:
    return f"{kind}:{quote(value, safe='!:_-./[]#')}"


def _chart_cache_summary(cache: dict[str, Any]) -> dict[str, Any]:
    """Project cache metadata into the IR without duplicating cached point values."""

    summary = {
        "cache_kind": cache.get("cache_kind"),
        "declared_point_count": cache.get("declared_point_count"),
        "observed_point_count": cache.get("observed_point_count"),
        "observed_total_point_count": cache.get("observed_total_point_count"),
        "truncated": cache.get("truncated", False),
    }
    if cache.get("levels") is not None:
        summary["level_count"] = len(cache.get("levels", []))
    return summary


def _chart_series_ir_projection(
    series_records: list[dict[str, Any]],
    *,
    include_full_caches: bool = False,
) -> list[dict[str, Any]]:
    """Keep chart dependency metadata in the IR and leave full caches in sheet structure."""

    if include_full_caches:
        return series_records
    projected: list[dict[str, Any]] = []
    for series in series_records:
        record = {key: value for key, value in series.items() if key != "sources"}
        sources: dict[str, Any] = {}
        for source_name, source in series.get("sources", {}).items():
            source_record = {key: value for key, value in source.items() if key != "bindings"}
            bindings: list[dict[str, Any]] = []
            for binding in source.get("bindings", []):
                binding_record = {
                    key: value
                    for key, value in binding.items()
                    if key not in {"cache", "caches"}
                }
                cache = binding.get("cache")
                if isinstance(cache, dict):
                    binding_record["cache_summary"] = _chart_cache_summary(cache)
                cache_summaries = [
                    _chart_cache_summary(item)
                    for item in binding.get("caches", [])
                    if isinstance(item, dict)
                ]
                if cache_summaries:
                    binding_record["cache_summaries"] = cache_summaries
                bindings.append(binding_record)
            if bindings:
                source_record["bindings"] = bindings
            sources[source_name] = source_record
        record["sources"] = sources
        projected.append(record)
    return projected


def infer_sheet_role(sheet: dict[str, Any], *, override: str | None = None) -> dict[str, Any]:
    if override:
        return {
            "role": override,
            "confidence": 1.0,
            "evidence": ["role supplied by .excelwiki.json steering"],
            "source_kind": "inferred_fact",
            "steered": True,
        }
    name_lower = sheet["name"].lower()
    stats = sheet.get("statistics", {})
    cells = max(int(stats.get("cell_count", 0)), 1)
    formulas = int(stats.get("formula_count", 0))
    formula_ratio = formulas / cells
    validations = len(sheet.get("data_validations", []))
    charts = len(sheet.get("charts", []))
    pivots = len(sheet.get("pivot_tables", []))
    query_tables = len(sheet.get("query_tables", []))
    tables = len(sheet.get("tables", []))
    evidence: list[str] = []

    if sheet.get("state") in {"hidden", "veryHidden"}:
        return {
            "role": "support_hidden",
            "confidence": 0.85,
            "evidence": [f"sheet state is {sheet.get('state')}"],
            "source_kind": "inferred_fact",
        }

    def contains(words: tuple[str, ...]) -> bool:
        return any(word in name_lower for word in words)

    scores = collections.Counter()
    if contains(_INPUT_WORDS):
        scores["input"] += 4
        evidence.append("sheet name suggests input")
    if contains(_CALC_WORDS):
        scores["calculation"] += 4
        evidence.append("sheet name suggests calculation")
    if contains(_OUTPUT_WORDS):
        scores["report"] += 4
        evidence.append("sheet name suggests output/report")
    if contains(_DATA_WORDS):
        scores["data"] += 4
        evidence.append("sheet name suggests data/master")
    if validations:
        scores["input"] += 3
        evidence.append(f"contains {validations} data validation rule(s)")
    if formula_ratio >= 0.45 and formulas >= 5:
        scores["calculation"] += 4
        evidence.append(f"formula ratio is {formula_ratio:.0%}")
    elif formula_ratio >= 0.15 and formulas >= 5:
        scores["calculation"] += 2
        evidence.append(f"contains {formulas} formula cell(s)")
    if charts or pivots:
        scores["dashboard"] += 5
        evidence.append(f"contains {charts} chart(s) and {pivots} pivot table(s)")
    if query_tables:
        scores["data"] += 3
        evidence.append(f"contains {query_tables} query table(s)")
    if tables and formula_ratio < 0.2:
        scores["data"] += 3
        evidence.append(f"contains {tables} table(s) with a low formula ratio")
    if not scores:
        scores["mixed"] = 1
        evidence.append("no strong deterministic role signal")
    role, score = scores.most_common(1)[0]
    confidence = min(0.95, 0.45 + 0.08 * score)
    return {
        "role": role,
        "confidence": round(confidence, 2),
        "evidence": evidence,
        "source_kind": "inferred_fact",
        "steered": False,
    }


def classify_workbook(sheet_roles: list[str]) -> dict[str, Any]:
    roles = set(sheet_roles)
    if not roles or roles == {"data"}:
        kind = "dataset"
    elif "dashboard" in roles:
        kind = "dashboard" if len(roles - {"data", "support_hidden", "dashboard"}) == 0 else "application"
    elif "input" in roles and "calculation" in roles and ({"report", "dashboard"} & roles):
        kind = "application"
    elif "input" in roles and "calculation" in roles:
        kind = "calculator"
    elif "report" in roles and "input" not in roles:
        kind = "report"
    elif "data" in roles and "calculation" not in roles:
        kind = "dataset"
    else:
        kind = "mixed"
    return {
        "kind": kind,
        "confidence": 0.75 if kind != "mixed" else 0.5,
        "evidence": sorted(roles),
        "source_kind": "inferred_fact",
    }


def _cell_in_table(cell: str, table_ref: str | None) -> bool:
    if not table_ref:
        return False
    try:
        row, column = split_cell_reference(cell)
        min_row, min_col, max_row, max_col = parse_range(table_ref)
    except ValueError:
        return False
    return min_row <= row <= max_row and min_col <= column <= max_col


def build_application_ir(
    inspection: dict[str, Any],
    steering: dict[str, Any] | None = None,
) -> dict[str, Any]:
    source = inspection["source"]
    workbook_id = _id("workbook", source["filename"])
    nodes: list[dict[str, Any]] = []
    node_index: dict[str, dict[str, Any]] = {}
    edges: list[dict[str, Any]] = []
    edge_keys: set[tuple[str, str, str]] = set()
    sheet_roles: list[str] = []
    formula_by_id: dict[str, dict[str, Any]] = {}
    sheet_id_by_name: dict[str, str] = {}
    table_by_name: dict[str, dict[str, Any]] = {}
    tables_by_sheet: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    table_formula_records: list[dict[str, Any]] = []
    defined_name_global: dict[str, str] = {}
    defined_name_local: dict[tuple[str, str], str] = {}
    sheet_names = [sheet["name"] for sheet in inspection["sheets"]]

    def upsert_node(node: dict[str, Any]) -> dict[str, Any]:
        node_id = node["id"]
        existing = node_index.get(node_id)
        if existing is None:
            node_index[node_id] = node
            nodes.append(node)
            return node
        type_priority = {"cell_reference": 1, "range": 1, "formula_cell": 2}
        if type_priority.get(node.get("type"), 0) > type_priority.get(existing.get("type"), 0):
            existing.update(node)
        else:
            for key, value in node.items():
                if key not in existing or existing[key] in (None, "", [], {}):
                    existing[key] = value
        return existing

    def add_edge(
        source_id: str,
        target_id: str,
        edge_type: str,
        *,
        source_kind: str = "derived_fact",
        metadata: dict[str, Any] | None = None,
    ) -> None:
        key = (source_id, target_id, edge_type)
        if key in edge_keys:
            return
        edge_keys.add(key)
        record = {
            "from": source_id,
            "to": target_id,
            "type": edge_type,
            "source_kind": source_kind,
        }
        if metadata:
            record["metadata"] = metadata
        edges.append(record)

    def ensure_reference_node(reference: dict[str, Any] | Any) -> str:
        if isinstance(reference, dict):
            sheet_name = reference["sheet"]
            cell_reference = reference["reference"]
            external_workbook = reference.get("external_workbook")
            sheet_end = reference.get("sheet_end")
            ref_kind = reference.get("kind")
        else:
            sheet_name = reference.sheet
            cell_reference = reference.reference
            external_workbook = reference.external_workbook
            sheet_end = getattr(reference, "sheet_end", None)
            ref_kind = getattr(reference, "kind", None)
        display_sheet = f"{sheet_name}:{sheet_end}" if sheet_end else sheet_name
        name = f"{display_sheet}!{cell_reference}"
        if sheet_end:
            node_id = _id("three_d_range", name)
            node_type = "three_d_range"
        elif ":" in cell_reference:
            node_id = _id("range", name)
            node_type = "range"
        else:
            node_id = _id("cell", name)
            node_type = "cell_reference"
        upsert_node(
            {
                "id": node_id,
                "type": node_type,
                "name": name,
                "sheet": sheet_name,
                "sheet_end": sheet_end,
                "reference": cell_reference,
                "reference_kind": ref_kind,
                "external_workbook": external_workbook,
                "source_kind": "derived_fact",
            }
        )
        return node_id

    upsert_node(
        {
            "id": workbook_id,
            "type": "workbook",
            "name": source["filename"],
            "source_kind": "source_fact",
            "provenance": {"sha256": source.get("sha256")},
            "business_terms": (steering or {}).get("business_terms", {}),
            "notes": (steering or {}).get("notes", []),
        }
    )

    # Establish sheet, table, and defined-name symbols before formulas so
    # structured and symbolic references can point to canonical nodes.
    for sheet in inspection["sheets"]:
        override = sheet_role_override(steering, sheet["name"])
        role = infer_sheet_role(sheet, override=override)
        excluded = sheet_is_excluded(steering, sheet["name"])
        if not excluded:
            sheet_roles.append(role["role"])
        sheet_id = _id("sheet", sheet["name"])
        sheet_id_by_name[sheet["name"]] = sheet_id
        upsert_node(
            {
                "id": sheet_id,
                "type": "sheet",
                "name": sheet["name"],
                "sheet_type": sheet["type"],
                "state": sheet["state"],
                "declared_dimension": sheet.get("declared_dimension"),
                "observed_dimension": sheet.get("observed_dimension"),
                "statistics": sheet.get("statistics", {}),
                "inferred_role": role,
                "excluded_from_wiki": excluded,
                "source_kind": "source_fact",
                "provenance": {"part": sheet.get("part")},
            }
        )
        add_edge(workbook_id, sheet_id, "contains")
        for table in sheet.get("tables", []):
            name = table.get("display_name") or table.get("name") or table.get("ref") or "table"
            table_id = _id("table", f"{sheet['name']}!{name}")
            table_record = {**table, "id": table_id, "sheet": sheet["name"]}
            table_by_name[name.casefold()] = table_record
            tables_by_sheet[sheet["name"]].append(table_record)
            upsert_node(
                {
                    "id": table_id,
                    "type": "table",
                    "name": name,
                    "sheet": sheet["name"],
                    "ref": table.get("ref"),
                    "columns": table.get("columns", []),
                    "source_kind": "source_fact",
                    "provenance": {"part": table.get("part")},
                }
            )
            add_edge(sheet_id, table_id, "contains")
            for column in table.get("columns", []):
                column_name = column.get("name")
                if not column_name:
                    continue
                column_id = _id("table_column", f"{sheet['name']}!{name}[{column_name}]")
                upsert_node(
                    {
                        "id": column_id,
                        "type": "table_column",
                        "name": column_name,
                        "sheet": sheet["name"],
                        "table": name,
                        "formula": column.get("calculated_column_formula"),
                        "formula_analysis": column.get("calculated_column_formula_analysis"),
                        "totals_row_formula": column.get("totals_row_formula"),
                        "totals_row_formula_analysis": column.get("totals_row_formula_analysis"),
                        "source_kind": "source_fact",
                        "provenance": {"part": table.get("part")},
                    }
                )
                add_edge(table_id, column_id, "contains")
                if column.get("calculated_column_formula") is not None or column.get("totals_row_formula") is not None:
                    table_formula_records.append(
                        {
                            "node_id": column_id,
                            "sheet": sheet["name"],
                            "table": table_record,
                            "column": column,
                        }
                    )

    for defined_name in inspection["workbook"].get("defined_names", []):
        name = defined_name.get("name") or "<unnamed>"
        scope = defined_name.get("local_sheet_id")
        symbol_id = _id("defined_name", f"{scope}:{name}")
        if isinstance(scope, int) and 0 <= scope < len(sheet_names):
            defined_name_local[(sheet_names[scope], name.casefold())] = symbol_id
        else:
            defined_name_global[name.casefold()] = symbol_id
        upsert_node(
            {
                "id": symbol_id,
                "type": "defined_name",
                "name": name,
                "scope_sheet_index": scope,
                "scope_sheet": sheet_names[scope] if isinstance(scope, int) and 0 <= scope < len(sheet_names) else None,
                "formula": defined_name.get("formula"),
                "hidden": defined_name.get("hidden", False),
                "source_kind": "source_fact",
                "provenance": {"part": inspection["workbook"].get("part")},
            }
        )
        add_edge(workbook_id, symbol_id, "defines")

    def resolve_defined_name(name: str, sheet_name: str) -> str | None:
        return defined_name_local.get((sheet_name, name.casefold())) or defined_name_global.get(name.casefold())

    def add_formula_analysis_edges(
        source_id: str,
        analysis: dict[str, Any],
        *,
        sheet_name: str,
        default_table: dict[str, Any] | None = None,
        metadata: dict[str, Any] | None = None,
    ) -> None:
        for reference in analysis.get("references", []):
            add_edge(source_id, ensure_reference_node(reference), "reads_from", metadata=metadata)
        name_references = analysis.get("defined_names") or analysis.get("defined_name_references", [])
        for name_ref in name_references:
            target = resolve_defined_name(name_ref.get("name", ""), sheet_name)
            if target:
                add_edge(source_id, target, "reads_from_name", metadata=metadata)
        for structured in analysis.get("structured_references", []):
            table = default_table
            if structured.get("table"):
                table = table_by_name.get(structured["table"].casefold())
            if not table:
                continue
            add_edge(
                source_id,
                table["id"],
                "reads_from_table",
                metadata={**(metadata or {}), "raw": structured.get("raw")},
            )
            table_name = table.get("display_name") or table.get("name") or table.get("ref") or "table"
            for column_name in structured.get("columns", []):
                column_id = _id("table_column", f"{table['sheet']}!{table_name}[{column_name}]")
                if column_id in node_index:
                    add_edge(source_id, column_id, "reads_from_column", metadata=metadata)
            resolved = resolve_structured_reference(
                structured,
                table,
                current_cell=(node_index.get(source_id) or {}).get("address"),
            )
            for reference in resolved.get("ranges", []):
                add_edge(
                    source_id,
                    ensure_reference_node(reference),
                    "reads_from_structured_range",
                    metadata={
                        **(metadata or {}),
                        "raw": structured.get("raw"),
                        "resolution_state": resolved.get("state"),
                    },
                )
        for resolution in analysis.get("structured_reference_resolutions", []):
            for reference in resolution.get("ranges", []):
                add_edge(
                    source_id,
                    ensure_reference_node(reference),
                    "reads_from_structured_range",
                    metadata={
                        **(metadata or {}),
                        "raw": resolution.get("raw"),
                        "resolution_state": resolution.get("state"),
                    },
                )
        for reference in (analysis.get("dynamic_references") or {}).get("resolved", []):
            if reference.get("sheet") and reference.get("reference"):
                add_edge(
                    source_id,
                    ensure_reference_node(reference),
                    "reads_from_dynamic",
                    metadata={
                        **(metadata or {}),
                        "function": reference.get("function"),
                        "confidence": reference.get("confidence"),
                    },
                )

    # Table calculated-column and totals-row formulas are application logic,
    # not merely display metadata. Add their dependencies after all table and
    # defined-name symbols have been registered.
    for record in table_formula_records:
        column = record["column"]
        for formula_key, analysis_key, formula_kind in (
            ("calculated_column_formula", "calculated_column_formula_analysis", "calculated_column"),
            ("totals_row_formula", "totals_row_formula_analysis", "totals_row"),
        ):
            formula_text = column.get(formula_key)
            if formula_text is None:
                continue
            analysis = column.get(analysis_key) or analyze_formula(
                formula_text,
                current_sheet=record["sheet"],
                defined_names=[item.get("name", "") for item in inspection["workbook"].get("defined_names", [])],
                table_names=[record["table"].get("display_name") or record["table"].get("name") or ""],
            ).as_dict()
            add_formula_analysis_edges(
                record["node_id"],
                analysis,
                sheet_name=record["sheet"],
                default_table=record["table"],
                metadata={"formula_kind": formula_kind},
            )

    for sheet in inspection["sheets"]:
        sheet_id = sheet_id_by_name[sheet["name"]]
        excluded = sheet_is_excluded(steering, sheet["name"])
        for cell in sheet.get("formulas", []):
            cell_name = f"{sheet['name']}!{cell['address']}"
            cell_id = _id("cell", cell_name)
            formula_by_id[cell_id] = cell
            upsert_node(
                {
                    "id": cell_id,
                    "type": "formula_cell",
                    "name": cell_name,
                    "sheet": sheet["name"],
                    "address": cell["address"],
                    "reference": cell["address"],
                    "formula": cell["formula"],
                    "cached_value": cell["value"],
                    "ast_state": ((cell.get("formula") or {}).get("ast") or {}).get("state"),
                    "functions": (cell.get("formula") or {}).get("functions", []),
                    "function_counts": (cell.get("formula") or {}).get("function_counts", {}),
                    "scope_analysis": (cell.get("formula") or {}).get("scope_analysis", {}),
                    "volatility": (cell.get("formula") or {}).get("volatility", {}),
                    "dynamic_array": (cell.get("formula") or {}).get("dynamic_array", {}),
                    "dynamic_references": (cell.get("formula") or {}).get("dynamic_references", {}),
                    "metadata": cell.get("metadata", {}),
                    "source_kind": "source_fact",
                    "provenance": cell.get("provenance"),
                }
            )
            add_edge(sheet_id, cell_id, "contains")
            formula = cell.get("formula") or {}
            default_table = next(
                (
                    item
                    for item in tables_by_sheet.get(sheet["name"], [])
                    if _cell_in_table(cell["address"], item.get("ref"))
                ),
                None,
            )
            add_formula_analysis_edges(
                cell_id,
                formula,
                sheet_name=sheet["name"],
                default_table=default_table,
            )

        for index, chart in enumerate(sheet.get("charts", []), start=1):
            chart_name = chart.get("title") or f"Chart {index}"
            chart_id = _id("chart", f"{sheet['name']}!{index}:{chart_name}")
            upsert_node(
                {
                    "id": chart_id,
                    "type": "chart",
                    "name": chart_name,
                    "sheet": sheet["name"],
                    "chart_types": chart.get("chart_types", []),
                    "series": _chart_series_ir_projection(
                        chart.get("series", []),
                        include_full_caches=excluded,
                    ),
                    "additional_caches": chart.get("additional_caches", []) if excluded else [],
                    "cache_storage": {
                        "projection": "application_inline" if excluded else "sheet_structure",
                        "sheet": sheet["name"],
                    },
                    "anchor": chart.get("anchor"),
                    "source_kind": "source_fact",
                    "provenance": {"part": chart.get("part")},
                }
            )
            add_edge(sheet_id, chart_id, "contains")
            for series in chart.get("series", []):
                for formula in series.get("formulas", []):
                    for reference in extract_formula_references(formula, current_sheet=sheet["name"]):
                        add_edge(chart_id, ensure_reference_node(reference), "visualizes")

        for pivot in sheet.get("pivot_tables", []):
            pivot_name = pivot.get("name") or pivot.get("location", {}).get("ref") or "PivotTable"
            pivot_id = _id("pivot_table", f"{sheet['name']}!{pivot_name}")
            upsert_node(
                {
                    "id": pivot_id,
                    "type": "pivot_table",
                    "name": pivot_name,
                    "sheet": sheet["name"],
                    "cache_id": pivot.get("cache_id"),
                    "location": pivot.get("location"),
                    "data_fields": pivot.get("data_fields", []),
                    "source_kind": "source_fact",
                    "provenance": {"part": pivot.get("part")},
                }
            )
            add_edge(sheet_id, pivot_id, "contains")
            if pivot.get("cache_id") is not None:
                add_edge(pivot_id, _id("pivot_cache", str(pivot["cache_id"])), "uses_cache")

        for query in sheet.get("query_tables", []):
            query_name = query.get("name") or query.get("part") or "QueryTable"
            query_id = _id("query_table", f"{sheet['name']}!{query_name}")
            upsert_node(
                {
                    "id": query_id,
                    "type": "query_table",
                    "name": query_name,
                    "sheet": sheet["name"],
                    "connection_id": query.get("connection_id"),
                    "source_kind": "source_fact",
                    "provenance": {"part": query.get("part")},
                }
            )
            add_edge(sheet_id, query_id, "contains")
            if query.get("connection_id") is not None:
                add_edge(query_id, _id("connection", str(query["connection_id"])), "refreshes_from")

    # Defined-name dependencies are processed after all symbols exist.
    for defined_name in inspection["workbook"].get("defined_names", []):
        name = defined_name.get("name") or "<unnamed>"
        scope = defined_name.get("local_sheet_id")
        symbol_id = _id("defined_name", f"{scope}:{name}")
        current_sheet = (
            sheet_names[scope]
            if isinstance(scope, int) and 0 <= scope < len(sheet_names)
            else (sheet_names[0] if sheet_names else "")
        )
        analysis = defined_name.get("formula_analysis", {})
        references = analysis.get("references") or [
            item.as_dict()
            for item in extract_formula_references(defined_name.get("formula") or "", current_sheet=current_sheet)
        ]
        for reference in references:
            add_edge(symbol_id, ensure_reference_node(reference), "refers_to")
        for nested in analysis.get("defined_names", []):
            target = resolve_defined_name(nested.get("name", ""), current_sheet)
            if target and target != symbol_id:
                add_edge(symbol_id, target, "refers_to_name")

    # Integration nodes form the application boundary.
    for cache in inspection.get("integrations", {}).get("pivot_caches", []):
        cache_id = str(cache.get("cache_id"))
        node_id = _id("pivot_cache", cache_id)
        upsert_node(
            {
                "id": node_id,
                "type": "pivot_cache",
                "name": f"Pivot cache {cache_id}",
                "definition": cache.get("definition"),
                "source_kind": "source_fact",
                "provenance": {"part": cache.get("part")},
            }
        )
        add_edge(workbook_id, node_id, "contains")

    for connection in inspection.get("integrations", {}).get("connections", []):
        connection_id = str(connection.get("id") or connection.get("relationship_id") or connection.get("name") or "connection")
        node_id = _id("connection", connection_id)
        upsert_node(
            {
                "id": node_id,
                "type": "connection",
                "name": connection.get("name") or connection_id,
                "connection_type": connection.get("type"),
                "properties": connection.get("properties", {}),
                "source_kind": "source_fact",
                "provenance": {"part": connection.get("part")},
            }
        )
        add_edge(workbook_id, node_id, "integrates_with")

    for link in inspection.get("integrations", {}).get("external_links", []):
        target = link.get("external_target") or link.get("target") or link.get("part") or "external-workbook"
        node_id = _id("external_workbook", str(target))
        upsert_node(
            {
                "id": node_id,
                "type": "external_workbook",
                "name": str(target),
                "sheet_names": link.get("sheet_names", []),
                "defined_names": link.get("defined_names", []),
                "source_kind": "source_fact",
                "provenance": {"part": link.get("part")},
            }
        )
        add_edge(workbook_id, node_id, "depends_on_external")

    power_query = inspection.get("integrations", {}).get("power_query", {})
    power_query_nodes: dict[str, str] = {}
    for index, query in enumerate(power_query.get("queries", []), start=1):
        name = query.get("name") or f"Query {index}"
        query_id = _id("power_query", str(name))
        power_query_nodes[str(name).casefold()] = query_id
        upsert_node(
            {
                "id": query_id,
                "type": "power_query",
                "name": name,
                "bindings": query.get("bindings", []),
                "source_calls": query.get("source_calls", []),
                "query_dependencies": query.get("query_dependencies", []),
                "source_kind": "derived_fact",
                "provenance": {"source": query.get("source")},
            }
        )
        add_edge(workbook_id, query_id, "contains")
        for source in query.get("source_calls", []):
            literals = source.get("literal_arguments", []) or [source.get("function")]
            for literal in literals:
                source_name = str(literal or source.get("function") or "external-source")
                source_id = _id("external_data_source", source_name)
                upsert_node(
                    {
                        "id": source_id,
                        "type": "external_data_source",
                        "name": source_name,
                        "source_function": source.get("function"),
                        "redacted": source.get("redacted", False),
                        "source_kind": "derived_fact",
                    }
                )
                add_edge(query_id, source_id, "reads_from_external_source")
    for query in power_query.get("queries", []):
        source_id = power_query_nodes.get(str(query.get("name", "")).casefold())
        if not source_id:
            continue
        for dependency in query.get("query_dependencies", []):
            target_id = power_query_nodes.get(str(dependency).casefold())
            if target_id:
                add_edge(source_id, target_id, "depends_on_query")

    data_model = inspection.get("integrations", {}).get("data_model", {})
    data_model_tables: dict[str, str] = {}
    for table_name in data_model.get("tables", []):
        table_id = _id("data_model_table", str(table_name))
        data_model_tables[str(table_name).casefold()] = table_id
        upsert_node(
            {
                "id": table_id,
                "type": "data_model_table",
                "name": table_name,
                "source_kind": "derived_fact",
            }
        )
        add_edge(workbook_id, table_id, "contains")
    for relationship in data_model.get("relationships", []):
        from_name = relationship.get("from_table")
        to_name = relationship.get("to_table")
        if not from_name or not to_name:
            continue
        from_id = data_model_tables.setdefault(str(from_name).casefold(), _id("data_model_table", str(from_name)))
        to_id = data_model_tables.setdefault(str(to_name).casefold(), _id("data_model_table", str(to_name)))
        for node_id, node_name in ((from_id, from_name), (to_id, to_name)):
            upsert_node(
                {
                    "id": node_id,
                    "type": "data_model_table",
                    "name": node_name,
                    "source_kind": "derived_fact",
                }
            )
        add_edge(
            from_id,
            to_id,
            "data_model_relationship",
            metadata={
                "from_column": relationship.get("from_column"),
                "to_column": relationship.get("to_column"),
                "active": relationship.get("active"),
                "cross_filter_direction": relationship.get("cross_filter_direction"),
            },
        )

    sheet_dependency_counter: collections.Counter[tuple[str, str]] = collections.Counter()
    dependency_edge_types = {
        "reads_from",
        "reads_from_table",
        "reads_from_column",
        "reads_from_structured_range",
        "reads_from_dynamic",
    }
    for edge in edges:
        if edge["type"] not in dependency_edge_types:
            continue
        source_node = node_index.get(edge["from"])
        target_node = node_index.get(edge["to"])
        if source_node and target_node and source_node.get("sheet") and target_node.get("sheet"):
            if source_node["sheet"] != target_node["sheet"]:
                sheet_dependency_counter[(source_node["sheet"], target_node["sheet"])] += 1

    workbook_classification = classify_workbook(sheet_roles)
    return {
        "schema_version": "1.1",
        "source": source,
        "workbook_classification": workbook_classification,
        "steering": {
            "source": (steering or {}).get("source"),
            "language": (steering or {}).get("language", "auto"),
            "pages": (steering or {}).get("pages", []),
            "business_terms": (steering or {}).get("business_terms", {}),
        },
        "nodes": nodes,
        "edges": edges,
        "sheet_dependencies": [
            {"from": source_sheet, "to": target_sheet, "reference_count": count}
            for (source_sheet, target_sheet), count in sorted(sheet_dependency_counter.items())
        ],
        "diagnostics": inspection.get("diagnostics", []),
        "analysis_scope": inspection.get("analysis_scope", {}),
        "statistics": {
            "node_count": len(nodes),
            "edge_count": len(edges),
            "formula_cell_count": len(formula_by_id),
            "sheet_count": len(inspection["sheets"]),
            "excluded_sheet_count": sum(
                1 for sheet in inspection["sheets"] if sheet_is_excluded(steering, sheet["name"])
            ),
            "connection_count": sum(1 for node in nodes if node["type"] == "connection"),
            "pivot_table_count": sum(1 for node in nodes if node["type"] == "pivot_table"),
            "power_query_count": sum(1 for node in nodes if node["type"] == "power_query"),
            "data_model_table_count": sum(1 for node in nodes if node["type"] == "data_model_table"),
            "volatile_formula_count": sum(
                1 for node in nodes if node.get("type") == "formula_cell" and node.get("volatility", {}).get("volatile")
            ),
            "dynamic_array_formula_count": sum(
                1 for node in nodes if node.get("type") == "formula_cell" and node.get("dynamic_array", {}).get("candidate")
            ),
        },
    }


def trace_cell(ir: dict[str, Any], cell: str, *, max_depth: int = 5) -> dict[str, Any]:
    target_id = _id("cell", cell)
    node_index = {node["id"]: node for node in ir["nodes"]}
    outgoing: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    incoming: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for edge in ir["edges"]:
        outgoing[edge["from"]].append(edge)
        incoming[edge["to"]].append(edge)

    def walk(start: str, graph: dict[str, list[dict[str, Any]]], direction: str) -> list[dict[str, Any]]:
        result: list[dict[str, Any]] = []
        queue = collections.deque([(start, 0)])
        seen = {start}
        while queue:
            current, depth = queue.popleft()
            if depth >= max_depth:
                continue
            for edge in graph.get(current, []):
                next_id = edge["to"] if direction == "outgoing" else edge["from"]
                if next_id in seen:
                    continue
                seen.add(next_id)
                result.append(
                    {
                        "depth": depth + 1,
                        "edge": edge,
                        "node": node_index.get(next_id, {"id": next_id}),
                    }
                )
                queue.append((next_id, depth + 1))
        return result

    return {
        "target": node_index.get(target_id, {"id": target_id, "name": cell, "found": False}),
        "upstream": walk(target_id, outgoing, "outgoing"),
        "downstream": walk(target_id, incoming, "incoming"),
        "max_depth": max_depth,
    }
