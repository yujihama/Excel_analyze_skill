from __future__ import annotations

from typing import Any

from .xmlutil import column_index_to_letters, parse_range, split_cell_reference


def _a1_range(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    start = f"{column_index_to_letters(min_col)}{min_row}"
    end = f"{column_index_to_letters(max_col)}{max_row}"
    return start if start == end else f"{start}:{end}"


def resolve_structured_reference(
    structured: dict[str, Any],
    table: dict[str, Any],
    *,
    current_cell: str | None = None,
) -> dict[str, Any]:
    """Resolve an Excel structured reference against table geometry.

    The resolver is static and deliberately conservative. It returns precise
    A1 ranges when qualifiers and row context are known, and a symbolic result
    otherwise. It never evaluates filters or calculated columns.
    """

    table_ref = table.get("ref")
    result: dict[str, Any] = {
        "state": "unresolved",
        "raw": structured.get("raw"),
        "table": table.get("display_name") or table.get("name"),
        "sheet": table.get("sheet"),
        "qualifiers": list(structured.get("qualifiers", [])),
        "columns": list(structured.get("columns", [])),
        "this_row": bool(structured.get("this_row")),
        "ranges": [],
        "issues": [],
    }
    if not table_ref:
        result["issues"].append("table range is missing")
        return result
    try:
        min_row, min_col, max_row, max_col = parse_range(table_ref)
    except ValueError:
        result["issues"].append(f"invalid table range: {table_ref}")
        return result

    header_rows = int(table.get("header_row_count") or 0)
    totals_rows = int(table.get("totals_row_count") or 0)
    data_min_row = min_row + header_rows
    data_max_row = max_row - totals_rows
    qualifiers = {str(item).casefold() for item in structured.get("qualifiers", [])}
    this_row = bool(structured.get("this_row")) or "#this row" in qualifiers

    if "#headers" in qualifiers:
        row_min, row_max = min_row, min_row + max(header_rows, 1) - 1
        row_scope = "headers"
    elif "#totals" in qualifiers:
        if totals_rows <= 0:
            result["issues"].append("table has no totals row")
            return result
        row_min, row_max = max_row - totals_rows + 1, max_row
        row_scope = "totals"
    elif "#all" in qualifiers:
        row_min, row_max = min_row, max_row
        row_scope = "all"
    elif this_row:
        if current_cell:
            try:
                current_row, _ = split_cell_reference(current_cell.replace("$", ""))
            except ValueError:
                current_row = None
            if current_row is not None and data_min_row <= current_row <= data_max_row:
                row_min = row_max = current_row
                row_scope = "current_row"
            else:
                row_min = row_max = None
                row_scope = "current_row"
                result["state"] = "symbolic"
                result["symbolic"] = {"kind": "table_current_row"}
                result["issues"].append("current row is unavailable or outside the table data body")
        else:
            row_min = row_max = None
            row_scope = "current_row"
            result["state"] = "symbolic"
            result["symbolic"] = {"kind": "table_current_row"}
    else:
        row_min, row_max = data_min_row, data_max_row
        row_scope = "data"

    columns = table.get("columns", [])
    column_lookup = {
        str(item.get("name", "")).casefold(): min_col + index
        for index, item in enumerate(columns)
        if item.get("name") is not None
    }
    requested = [str(item) for item in structured.get("columns", []) if item]
    if requested:
        resolved_columns: list[int] = []
        for name in requested:
            column = column_lookup.get(name.casefold())
            if column is None:
                result["issues"].append(f"table column not found: {name}")
            else:
                resolved_columns.append(column)
        if not resolved_columns:
            return result
        column_min, column_max = min(resolved_columns), max(resolved_columns)
    else:
        column_min, column_max = min_col, max_col

    result["row_scope"] = row_scope
    result["column_scope"] = {"min": column_min, "max": column_max, "names": requested}
    if row_min is not None and row_max is not None and row_min <= row_max:
        result["ranges"] = [
            {
                "sheet": table.get("sheet"),
                "reference": _a1_range(row_min, column_min, row_max, column_max),
                "kind": "cell" if row_min == row_max and column_min == column_max else "range",
            }
        ]
        result["state"] = "resolved" if not result["issues"] else "partial"
    return result
