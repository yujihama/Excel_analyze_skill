from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import asdict, dataclass, field
from typing import Any, Literal

from ._formula_syntax import REFERENCE_BODY_PATTERN, SHEET_SPEC_PATTERN, has_reference_boundaries
from .formula_ast import parse_formula_ast

_MAX_ROW = 1_048_576
_MAX_COLUMN = 16_384  # XFD
_IDENTIFIER_RE = re.compile(r"[A-Za-z_\\\u0080-\uffff][A-Za-z0-9_.\\\u0080-\uffff]*")
_CELL_COMPONENT_RE = re.compile(r"^(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})(?P<row_abs>\$?)(?P<row>\d+)$")
_COL_COMPONENT_RE = re.compile(r"^(?P<abs>\$?)(?P<col>[A-Za-z]{1,3})$")
_ROW_COMPONENT_RE = re.compile(r"^(?P<abs>\$?)(?P<row>\d+)$")
_QUALIFIED_RE = re.compile(
    r"(?P<external>\[[^\]]+\])?"
    rf"(?P<sheet>{SHEET_SPEC_PATTERN})!"
    rf"(?P<ref>{REFERENCE_BODY_PATTERN})(?P<spill>#)?"
)
_UNQUALIFIED_RE = re.compile(rf"(?P<ref>{REFERENCE_BODY_PATTERN})(?P<spill>#)?")


ReferenceKind = Literal["cell", "range", "column_range", "row_range", "three_d"]


@dataclass(slots=True)
class FormulaReference:
    sheet: str
    reference: str
    external_workbook: str | None = None
    qualified: bool = False
    raw: str | None = None
    kind: ReferenceKind = "cell"
    sheet_end: str | None = None
    spill: bool = False

    def as_dict(self) -> dict:
        return asdict(self)


@dataclass(slots=True)
class StructuredReference:
    raw: str
    table: str | None
    columns: list[str] = field(default_factory=list)
    qualifiers: list[str] = field(default_factory=list)
    this_row: bool = False

    def as_dict(self) -> dict:
        return asdict(self)


@dataclass(slots=True)
class DefinedNameReference:
    name: str
    raw: str

    def as_dict(self) -> dict:
        return asdict(self)


@dataclass(slots=True)
class FormulaAnalysis:
    formula: str
    references: list[FormulaReference] = field(default_factory=list)
    structured_references: list[StructuredReference] = field(default_factory=list)
    defined_names: list[DefinedNameReference] = field(default_factory=list)
    has_union_operator: bool = False
    has_intersection_operator: bool = False
    has_implicit_intersection: bool = False
    has_spill_operator: bool = False
    ast: dict[str, Any] | None = None

    def as_dict(self) -> dict:
        ast = self.ast or {
            "state": "not_requested",
            "root": None,
            "diagnostics": [],
            "scope_analysis": {"scopes": [], "symbol_references": []},
            "functions": [],
            "function_counts": {},
            "volatility": {"volatile": False, "functions": []},
            "dynamic_array": {
                "candidate": self.has_spill_operator,
                "functions": [],
                "spill_operator": self.has_spill_operator,
                "implicit_intersection": self.has_implicit_intersection,
            },
            "dynamic_references": {"resolved": [], "unresolved": []},
        }
        return {
            "references": [item.as_dict() for item in self.references],
            "structured_references": [item.as_dict() for item in self.structured_references],
            "defined_names": [item.as_dict() for item in self.defined_names],
            "operators": {
                "union": self.has_union_operator,
                "intersection": self.has_intersection_operator,
                "implicit_intersection": self.has_implicit_intersection,
                "spill": self.has_spill_operator,
            },
            "ast": {
                "state": ast.get("state"),
                "root": ast.get("root"),
                "token_count": ast.get("token_count"),
                "diagnostics": ast.get("diagnostics", []),
            },
            "functions": ast.get("functions", []),
            "function_counts": ast.get("function_counts", {}),
            "scope_analysis": ast.get("scope_analysis", {"scopes": [], "symbol_references": []}),
            "volatility": ast.get("volatility", {"volatile": False, "functions": []}),
            "dynamic_array": ast.get("dynamic_array", {}),
            "dynamic_references": ast.get("dynamic_references", {"resolved": [], "unresolved": []}),
        }


@dataclass(slots=True)
class _ReferenceToken:
    start: int
    end: int
    raw: str
    prefix: str
    reference: str
    sheet: str
    sheet_end: str | None
    external_workbook: str | None
    qualified: bool
    spill: bool
    kind: ReferenceKind


def _unquote_sheet(sheet: str) -> str:
    if sheet.startswith("'") and sheet.endswith("'"):
        return sheet[1:-1].replace("''", "'")
    return sheet


def _column_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + (ord(char) - ord("A") + 1)
    return value


def _column_letters(index: int) -> str:
    if index < 1:
        raise ValueError(index)
    chars: list[str] = []
    while index:
        index, remainder = divmod(index - 1, 26)
        chars.append(chr(ord("A") + remainder))
    return "".join(reversed(chars))


def _reference_kind(reference: str, *, sheet_end: str | None = None) -> ReferenceKind:
    if sheet_end:
        return "three_d"
    first = reference.split(":", 1)[0]
    if _CELL_COMPONENT_RE.match(first):
        return "range" if ":" in reference else "cell"
    if _COL_COMPONENT_RE.match(first):
        return "column_range"
    return "row_range"


def _normalize_reference(reference: str) -> str | None:
    parts = reference.split(":")
    if len(parts) > 2:
        return None
    normalized: list[str] = []
    component_type: str | None = None
    for part in parts:
        cell = _CELL_COMPONENT_RE.match(part)
        if cell:
            col = cell.group("col").upper()
            row = int(cell.group("row"))
            if not (1 <= row <= _MAX_ROW and 1 <= _column_index(col) <= _MAX_COLUMN):
                return None
            current_type = "cell"
            normalized.append(f"{cell.group('col_abs')}{col}{cell.group('row_abs')}{row}")
        else:
            col_match = _COL_COMPONENT_RE.match(part)
            row_match = _ROW_COMPONENT_RE.match(part)
            if col_match:
                col = col_match.group("col").upper()
                if not (1 <= _column_index(col) <= _MAX_COLUMN):
                    return None
                current_type = "col"
                normalized.append(f"{col_match.group('abs')}{col}")
            elif row_match:
                row = int(row_match.group("row"))
                if not (1 <= row <= _MAX_ROW):
                    return None
                current_type = "row"
                normalized.append(f"{row_match.group('abs')}{row}")
            else:
                return None
        if component_type is None:
            component_type = current_type
        elif component_type != current_type:
            return None
    if component_type in {"col", "row"} and len(parts) != 2:
        return None
    return ":".join(normalized)


def _consume_string(formula: str, start: int) -> int:
    index = start + 1
    while index < len(formula):
        if formula[index] == '"':
            if index + 1 < len(formula) and formula[index + 1] == '"':
                index += 2
                continue
            return index + 1
        index += 1
    return len(formula)


def _scan_bracket_expression(formula: str, start: int) -> int | None:
    depth = 0
    index = start
    while index < len(formula):
        char = formula[index]
        if char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
            if depth == 0:
                return index + 1
        elif char == '"':
            index = _consume_string(formula, index) - 1
        index += 1
    return None


def _parse_sheet_spec(raw_sheet: str) -> tuple[str, str | None]:
    sheet = _unquote_sheet(raw_sheet)
    if ":" in sheet:
        start, end = sheet.split(":", 1)
        return start, end
    return sheet, None


def _scan_reference_tokens(formula: str, *, current_sheet: str) -> list[_ReferenceToken]:
    tokens: list[_ReferenceToken] = []
    index = 0
    while index < len(formula):
        if formula[index] == '"':
            index = _consume_string(formula, index)
            continue
        qualified = _QUALIFIED_RE.match(formula, index)
        if qualified and has_reference_boundaries(formula, index, qualified.end()):
            normalized = _normalize_reference(qualified.group("ref"))
            if normalized is not None:
                raw_sheet = qualified.group("sheet")
                sheet, sheet_end = _parse_sheet_spec(raw_sheet)
                external = qualified.group("external")
                prefix_end = qualified.start("ref")
                tokens.append(
                    _ReferenceToken(
                        start=index,
                        end=qualified.end(),
                        raw=qualified.group(0),
                        prefix=formula[index:prefix_end],
                        reference=normalized,
                        sheet=sheet,
                        sheet_end=sheet_end,
                        external_workbook=external[1:-1] if external else None,
                        qualified=True,
                        spill=bool(qualified.group("spill")),
                        kind=_reference_kind(normalized, sheet_end=sheet_end),
                    )
                )
                index = qualified.end()
                continue
        # Bracketed expressions that were not consumed as external-qualified
        # references are structured-reference payloads. Do not interpret A1-like
        # column names inside them as ordinary cell references.
        if formula[index] == "[":
            bracket_end = _scan_bracket_expression(formula, index)
            if bracket_end is not None:
                index = bracket_end
                continue
        unqualified = _UNQUALIFIED_RE.match(formula, index)
        if unqualified and has_reference_boundaries(formula, index, unqualified.end()):
            cursor = unqualified.end()
            while cursor < len(formula) and formula[cursor].isspace():
                cursor += 1
            if cursor < len(formula) and formula[cursor] == "(":
                index = unqualified.end()
                continue
            normalized = _normalize_reference(unqualified.group("ref"))
            if normalized is not None:
                tokens.append(
                    _ReferenceToken(
                        start=index,
                        end=unqualified.end(),
                        raw=unqualified.group(0),
                        prefix="",
                        reference=normalized,
                        sheet=current_sheet,
                        sheet_end=None,
                        external_workbook=None,
                        qualified=False,
                        spill=bool(unqualified.group("spill")),
                        kind=_reference_kind(normalized),
                    )
                )
                index = unqualified.end()
                continue
        index += 1
    return tokens


def _parse_structured_reference(raw: str, table: str | None) -> StructuredReference:
    body = raw[len(table) :] if table else raw
    contents = re.findall(r"\[([^\[\]]*)\]", body)
    columns: list[str] = []
    qualifiers: list[str] = []
    this_row = False
    for content in contents:
        for item in (piece.strip() for piece in content.split(",")):
            if not item:
                continue
            if item.startswith("#"):
                qualifiers.append(item)
            else:
                if item.startswith("@"):
                    this_row = True
                    item = item[1:].strip()
                if item and item not in columns:
                    columns.append(item.replace("']]", "]").replace("']", "]"))
    if "#This Row" in qualifiers:
        this_row = True
    return StructuredReference(raw=raw, table=table, columns=columns, qualifiers=qualifiers, this_row=this_row)


def _scan_structured_references(
    formula: str,
    *,
    occupied: list[tuple[int, int]],
    table_names: Iterable[str],
) -> tuple[list[StructuredReference], list[tuple[int, int]]]:
    table_lookup = {name.casefold(): name for name in table_names}
    items: list[StructuredReference] = []
    spans: list[tuple[int, int]] = []

    def overlaps(start: int, end: int) -> bool:
        return any(start < right and end > left for left, right in occupied + spans)

    index = 0
    while index < len(formula):
        if formula[index] == '"':
            index = _consume_string(formula, index)
            continue
        table: str | None = None
        bracket_start: int | None = None
        token = _IDENTIFIER_RE.match(formula, index)
        if token and token.end() < len(formula) and formula[token.end()] == "[":
            candidate = token.group(0)
            table = table_lookup.get(candidate.casefold(), candidate)
            bracket_start = token.end()
            start = index
        elif formula[index] == "[":
            bracket_start = index
            start = index
        else:
            index += 1
            continue
        end = _scan_bracket_expression(formula, bracket_start)
        if end is None or overlaps(start, end):
            index += 1
            continue
        # An external workbook prefix is immediately followed by a sheet and !;
        # reference scanning marks it occupied, but this guard also protects
        # malformed or unsupported external forms.
        if table is None and end < len(formula) and formula[end] not in ",;)+-*/^&%=<> ":
            index += 1
            continue
        raw = formula[start:end]
        items.append(_parse_structured_reference(raw, table))
        spans.append((start, end))
        index = end
    return items, spans


def analyze_formula(
    formula: str,
    *,
    current_sheet: str,
    defined_names: Iterable[str] = (),
    table_names: Iterable[str] = (),
) -> FormulaAnalysis:
    reference_tokens = _scan_reference_tokens(formula, current_sheet=current_sheet)
    references: list[FormulaReference] = []
    seen_refs: set[tuple[str, str, str | None, str | None]] = set()
    for token in reference_tokens:
        key = (token.sheet, token.reference, token.external_workbook, token.sheet_end)
        if key in seen_refs:
            continue
        seen_refs.add(key)
        references.append(
            FormulaReference(
                sheet=token.sheet,
                sheet_end=token.sheet_end,
                reference=token.reference,
                external_workbook=token.external_workbook,
                qualified=token.qualified,
                raw=token.raw,
                kind=token.kind,
                spill=token.spill,
            )
        )

    occupied = [(token.start, token.end) for token in reference_tokens]
    structured, structured_spans = _scan_structured_references(
        formula,
        occupied=occupied,
        table_names=table_names,
    )
    occupied.extend(structured_spans)

    known_names = {name.casefold(): name for name in defined_names if name}
    defined_refs: list[DefinedNameReference] = []
    seen_names: set[str] = set()
    index = 0
    while index < len(formula):
        if formula[index] == '"':
            index = _consume_string(formula, index)
            continue
        token = _IDENTIFIER_RE.match(formula, index)
        if not token:
            index += 1
            continue
        start, end = token.span()
        if any(start < right and end > left for left, right in occupied):
            index = end
            continue
        name = known_names.get(token.group(0).casefold())
        cursor = end
        while cursor < len(formula) and formula[cursor].isspace():
            cursor += 1
        if name and not (cursor < len(formula) and formula[cursor] == "("):
            key = name.casefold()
            if key not in seen_names:
                defined_refs.append(DefinedNameReference(name=name, raw=token.group(0)))
                seen_names.add(key)
        index = end

    # These lexical flags remain for backward compatibility. The AST adds
    # richer semantics but never replaces the established reference scanner.
    outside_strings = re.sub(r'"(?:[^"]|"")*"', '""', formula)
    ast = parse_formula_ast(
        formula,
        current_sheet=current_sheet,
        defined_names=known_names.values(),
    )
    return FormulaAnalysis(
        formula=formula,
        references=references,
        structured_references=structured,
        defined_names=defined_refs,
        has_union_operator="," in outside_strings,
        has_intersection_operator=bool(re.search(r"(?:\)|\]|\$?\d|[A-Za-z])\s+(?=(?:\$?[A-Za-z]|\$?\d|'|\[))", outside_strings)),
        has_implicit_intersection="@" in outside_strings,
        has_spill_operator=any(token.spill for token in reference_tokens),
        ast=ast,
    )


def extract_formula_references(formula: str, *, current_sheet: str) -> list[FormulaReference]:
    """Backward-compatible cell/range reference extraction."""

    return analyze_formula(formula, current_sheet=current_sheet).references


def _shift_reference_component(component: str, *, row_delta: int, col_delta: int) -> str:
    cell = _CELL_COMPONENT_RE.match(component)
    if cell:
        col_index = _column_index(cell.group("col"))
        row = int(cell.group("row"))
        if not cell.group("col_abs"):
            col_index += col_delta
        if not cell.group("row_abs"):
            row += row_delta
        if not (1 <= col_index <= _MAX_COLUMN and 1 <= row <= _MAX_ROW):
            return "#REF!"
        return f"{cell.group('col_abs')}{_column_letters(col_index)}{cell.group('row_abs')}{row}"
    col = _COL_COMPONENT_RE.match(component)
    if col:
        col_index = _column_index(col.group("col"))
        if not col.group("abs"):
            col_index += col_delta
        if not 1 <= col_index <= _MAX_COLUMN:
            return "#REF!"
        return f"{col.group('abs')}{_column_letters(col_index)}"
    row_match = _ROW_COMPONENT_RE.match(component)
    if row_match:
        row = int(row_match.group("row"))
        if not row_match.group("abs"):
            row += row_delta
        if not 1 <= row <= _MAX_ROW:
            return "#REF!"
        return f"{row_match.group('abs')}{row}"
    return component


def _parse_origin(cell: str) -> tuple[int, int]:
    match = _CELL_COMPONENT_RE.match(cell.replace("$", ""))
    if not match:
        raise ValueError(f"Invalid A1 cell reference: {cell}")
    return int(match.group("row")), _column_index(match.group("col"))


def translate_formula(formula: str, *, origin_cell: str, target_cell: str) -> str:
    """Translate relative A1 references for a shared-formula follower.

    String literals and structured references are left untouched. Qualified
    sheet references are shifted in the same way as Excel copy/fill semantics;
    absolute row/column markers remain fixed.
    """

    origin_row, origin_col = _parse_origin(origin_cell)
    target_row, target_col = _parse_origin(target_cell)
    row_delta = target_row - origin_row
    col_delta = target_col - origin_col
    tokens = _scan_reference_tokens(formula, current_sheet="")
    if not tokens or (row_delta == 0 and col_delta == 0):
        return formula
    pieces: list[str] = []
    cursor = 0
    for token in tokens:
        pieces.append(formula[cursor : token.start])
        shifted_parts = [
            _shift_reference_component(part, row_delta=row_delta, col_delta=col_delta)
            for part in token.reference.split(":")
        ]
        shifted = ":".join(shifted_parts)
        if "#REF!" in shifted_parts:
            shifted = "#REF!"
        pieces.append(f"{token.prefix}{shifted}{'#' if token.spill else ''}")
        cursor = token.end
    pieces.append(formula[cursor:])
    return "".join(pieces)


def normalize_formula_text(formula: str | None) -> str | None:
    """Normalize insignificant whitespace outside string literals for diffs."""

    if formula is None:
        return None
    output: list[str] = []
    index = 0
    while index < len(formula):
        if formula[index] == '"':
            end = _consume_string(formula, index)
            output.append(formula[index:end])
            index = end
            continue
        if not formula[index].isspace():
            output.append(formula[index])
        index += 1
    text = "".join(output)
    return text[1:] if text.startswith("=") else text



def _reference_component_to_r1c1(component: str, *, origin_row: int, origin_col: int) -> str:
    cell = _CELL_COMPONENT_RE.match(component)
    if cell:
        row = int(cell.group("row"))
        col = _column_index(cell.group("col"))
        row_text = f"R{row}" if cell.group("row_abs") else ("R" if row == origin_row else f"R[{row - origin_row}]")
        col_text = f"C{col}" if cell.group("col_abs") else ("C" if col == origin_col else f"C[{col - origin_col}]")
        return row_text + col_text
    col_match = _COL_COMPONENT_RE.match(component)
    if col_match:
        col = _column_index(col_match.group("col"))
        return f"C{col}" if col_match.group("abs") else ("C" if col == origin_col else f"C[{col - origin_col}]")
    row_match = _ROW_COMPONENT_RE.match(component)
    if row_match:
        row = int(row_match.group("row"))
        return f"R{row}" if row_match.group("abs") else ("R" if row == origin_row else f"R[{row - origin_row}]")
    return component


def formula_fingerprint(formula: str, *, origin_cell: str, current_sheet: str = "") -> str:
    """Return a copy-pattern fingerprint using R1C1-style relative offsets.

    This is static normalization for inconsistency detection. It does not
    evaluate formulas or resolve runtime references.
    """

    origin_row, origin_col = _parse_origin(origin_cell)
    text = normalize_formula_text(formula) or ""
    tokens = _scan_reference_tokens(text, current_sheet=current_sheet)
    if not tokens:
        return text.upper()
    pieces: list[str] = []
    cursor = 0
    for token in tokens:
        pieces.append(text[cursor : token.start])
        converted = ":".join(
            _reference_component_to_r1c1(part, origin_row=origin_row, origin_col=origin_col)
            for part in token.reference.split(":")
        )
        pieces.append(f"{token.prefix}{converted}{'#' if token.spill else ''}")
        cursor = token.end
    pieces.append(text[cursor:])
    return "".join(pieces).upper()
