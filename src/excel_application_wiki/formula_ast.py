from __future__ import annotations

import re
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from typing import Any

from ._formula_syntax import REFERENCE_BODY_PATTERN, SHEET_SPEC_PATTERN, has_reference_boundaries

_MAX_ROW = 1_048_576
_MAX_COLUMN = 16_384
_CELL_RE = re.compile(r"^(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})(?P<row_abs>\$?)(?P<row>\d+)$")
_COL_RE = re.compile(r"^\$?[A-Za-z]{1,3}$")
_ROW_RE = re.compile(r"^\$?\d+$")
_QUALIFIED_RE = re.compile(
    r"(?P<external>\[[^\]]+\])?"
    rf"(?P<sheet>{SHEET_SPEC_PATTERN})!"
    rf"(?P<ref>{REFERENCE_BODY_PATTERN})"
)
_UNQUALIFIED_RE = re.compile(rf"(?P<ref>{REFERENCE_BODY_PATTERN})")
_IDENTIFIER_RE = re.compile(r"(?:_xlfn\.|_xlws\.|_xlpm\.)*[A-Za-z_\\\u0080-\uffff][A-Za-z0-9_.\\\u0080-\uffff]*")
_NUMBER_RE = re.compile(r"(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?")
_ERROR_RE = re.compile(
    r"#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!)",
    re.IGNORECASE,
)

_VOLATILE_FUNCTIONS = {
    "CELL",
    "INFO",
    "INDIRECT",
    "NOW",
    "OFFSET",
    "RAND",
    "RANDBETWEEN",
    "TODAY",
}
_DYNAMIC_REFERENCE_FUNCTIONS = {"INDIRECT", "OFFSET"}
_DYNAMIC_ARRAY_FUNCTIONS = {
    "ANCHORARRAY",
    "BYCOL",
    "BYROW",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "DROP",
    "EXPAND",
    "FILTER",
    "HSTACK",
    "MAKEARRAY",
    "MAP",
    "RANDARRAY",
    "REDUCE",
    "SCAN",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "TAKE",
    "TOCOL",
    "TOROW",
    "UNIQUE",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
}


@dataclass(slots=True)
class Token:
    kind: str
    value: str
    start: int
    end: int

    def as_dict(self) -> dict[str, Any]:
        return {"kind": self.kind, "value": self.value, "start": self.start, "end": self.end}


class FormulaSyntaxError(ValueError):
    def __init__(self, message: str, token: Token | None = None) -> None:
        super().__init__(message)
        self.token = token


def _column_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + ord(char) - ord("A") + 1
    return value


def _column_letters(index: int) -> str:
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def _valid_reference(value: str) -> bool:
    parts = value.split(":")
    if len(parts) > 2:
        return False
    kinds: set[str] = set()
    for part in parts:
        cell = _CELL_RE.match(part)
        if cell:
            col = _column_index(cell.group("col"))
            row = int(cell.group("row"))
            if not (1 <= col <= _MAX_COLUMN and 1 <= row <= _MAX_ROW):
                return False
            kinds.add("cell")
            continue
        if _COL_RE.match(part):
            col = _column_index(part.replace("$", ""))
            if not (1 <= col <= _MAX_COLUMN):
                return False
            kinds.add("column")
            continue
        if _ROW_RE.match(part):
            row = int(part.replace("$", ""))
            if not (1 <= row <= _MAX_ROW):
                return False
            kinds.add("row")
            continue
        return False
    if len(kinds) != 1:
        return False
    if next(iter(kinds)) in {"column", "row"} and len(parts) != 2:
        return False
    return True


def _consume_string(text: str, start: int) -> int:
    index = start + 1
    while index < len(text):
        if text[index] == '"':
            if index + 1 < len(text) and text[index + 1] == '"':
                index += 2
                continue
            return index + 1
        index += 1
    return len(text)


def _consume_structured(text: str, start: int) -> int | None:
    bracket = text.find("[", start)
    if bracket < 0:
        return None
    depth = 0
    index = bracket
    while index < len(text):
        if text[index] == "[":
            depth += 1
        elif text[index] == "]":
            if index + 1 < len(text) and text[index + 1] == "]" and depth == 1:
                index += 2
                continue
            depth -= 1
            if depth == 0:
                return index + 1
        elif text[index] == '"':
            index = _consume_string(text, index) - 1
        index += 1
    return None


def tokenize_formula(formula: str) -> list[Token]:
    text = formula[1:] if formula.startswith("=") else formula
    raw: list[Token] = []
    index = 0
    while index < len(text):
        char = text[index]
        if char.isspace():
            start = index
            while index < len(text) and text[index].isspace():
                index += 1
            raw.append(Token("WS", text[start:index], start, index))
            continue
        if char == '"':
            end = _consume_string(text, index)
            raw.append(Token("STRING", text[index:end], index, end))
            index = end
            continue
        error = _ERROR_RE.match(text, index)
        if error:
            raw.append(Token("ERROR", error.group(0), index, error.end()))
            index = error.end()
            continue
        qualified = _QUALIFIED_RE.match(text, index)
        if qualified and has_reference_boundaries(text, index, qualified.end()) and _valid_reference(qualified.group("ref")):
            raw.append(Token("REFERENCE", qualified.group(0), index, qualified.end()))
            index = qualified.end()
            continue
        ident = _IDENTIFIER_RE.match(text, index)
        if ident and ident.end() < len(text) and text[ident.end()] == "[":
            end = _consume_structured(text, index)
            if end is not None:
                raw.append(Token("STRUCTURED", text[index:end], index, end))
                index = end
                continue
        if char == "[":
            end = _consume_structured(text, index)
            if end is not None:
                raw.append(Token("STRUCTURED", text[index:end], index, end))
                index = end
                continue
        number = _NUMBER_RE.match(text, index)
        if number:
            raw.append(Token("NUMBER", number.group(0), index, number.end()))
            index = number.end()
            continue
        reference = _UNQUALIFIED_RE.match(text, index)
        if reference and has_reference_boundaries(text, index, reference.end()) and _valid_reference(reference.group("ref")):
            cursor = reference.end()
            while cursor < len(text) and text[cursor].isspace():
                cursor += 1
            if cursor >= len(text) or text[cursor] != "(":
                raw.append(Token("REFERENCE", reference.group(0), index, reference.end()))
                index = reference.end()
                continue
        ident = _IDENTIFIER_RE.match(text, index)
        if ident:
            value = ident.group(0)
            kind = "BOOLEAN" if value.upper() in {"TRUE", "FALSE"} else "IDENT"
            raw.append(Token(kind, value, index, ident.end()))
            index = ident.end()
            continue
        two = text[index : index + 2]
        if two in {"<=", ">=", "<>"}:
            raw.append(Token("OP", two, index, index + 2))
            index += 2
            continue
        kind_map = {
            "(": "LPAREN",
            ")": "RPAREN",
            "{": "LBRACE",
            "}": "RBRACE",
            ",": "COMMA",
            ";": "SEMICOLON",
            ":": "COLON",
            "%": "PERCENT",
            "#": "SPILL",
        }
        if char in kind_map:
            raw.append(Token(kind_map[char], char, index, index + 1))
            index += 1
            continue
        if char in "+-*/^&=@<>":
            raw.append(Token("OP", char, index, index + 1))
            index += 1
            continue
        raw.append(Token("UNKNOWN", char, index, index + 1))
        index += 1

    tokens: list[Token] = []
    operand_left = {"REFERENCE", "STRUCTURED", "IDENT", "RPAREN", "SPILL"}
    operand_right = {"REFERENCE", "STRUCTURED", "IDENT", "LPAREN"}
    for pos, token in enumerate(raw):
        if token.kind != "WS":
            tokens.append(token)
            continue
        left = next((item for item in reversed(raw[:pos]) if item.kind != "WS"), None)
        right = next((item for item in raw[pos + 1 :] if item.kind != "WS"), None)
        if left and right and left.kind in operand_left and right.kind in operand_right:
            tokens.append(Token("INTERSECT", token.value, token.start, token.end))
    return tokens


class _Parser:
    _PRECEDENCE = {
        "=": 10,
        "<>": 10,
        "<": 10,
        ">": 10,
        "<=": 10,
        ">=": 10,
        "&": 20,
        "+": 30,
        "-": 30,
        "*": 40,
        "/": 40,
        "^": 50,
        "INTERSECT": 65,
        ":": 70,
    }

    def __init__(self, tokens: list[Token]) -> None:
        self.tokens = tokens
        self.index = 0
        self.diagnostics: list[dict[str, Any]] = []

    def peek(self, offset: int = 0) -> Token | None:
        position = self.index + offset
        return self.tokens[position] if position < len(self.tokens) else None

    def consume(self, kind: str | None = None, value: str | None = None) -> Token:
        token = self.peek()
        if token is None:
            raise FormulaSyntaxError("Unexpected end of formula")
        if kind is not None and token.kind != kind:
            raise FormulaSyntaxError(f"Expected {kind}, found {token.kind}", token)
        if value is not None and token.value != value:
            raise FormulaSyntaxError(f"Expected {value!r}, found {token.value!r}", token)
        self.index += 1
        return token

    def parse(self) -> dict[str, Any]:
        if not self.tokens:
            return {"type": "blank"}
        root = self.parse_expression(0, stop={"EOF"})
        if self.peek() is not None:
            remaining = self.tokens[self.index :]
            self.diagnostics.append(
                {
                    "code": "FORMULA_AST_TRAILING_TOKENS",
                    "message": "Some formula tokens were not incorporated into the AST.",
                    "start": remaining[0].start,
                    "tokens": [item.as_dict() for item in remaining[:20]],
                }
            )
            root = {"type": "sequence", "children": [root, *[self._token_node(item) for item in remaining]]}
            self.index = len(self.tokens)
        return root

    def parse_expression(self, minimum: int, *, stop: set[str]) -> dict[str, Any]:
        left = self.parse_prefix(stop=stop)
        while True:
            token = self.peek()
            if token is None or token.kind in stop:
                break
            op = token.value
            key = "INTERSECT" if token.kind == "INTERSECT" else op
            precedence = self._PRECEDENCE.get(key)
            if precedence is None or precedence < minimum:
                break
            self.index += 1
            next_min = precedence if op == "^" else precedence + 1
            right = self.parse_expression(next_min, stop=stop)
            left = {
                "type": "binary_operator",
                "operator": " " if token.kind == "INTERSECT" else op,
                "left": left,
                "right": right,
                "span": [self._start(left), self._end(right)],
            }
        return left

    def parse_prefix(self, *, stop: set[str]) -> dict[str, Any]:
        token = self.peek()
        if token is None or token.kind in stop:
            return {"type": "missing"}
        if token.kind == "OP" and token.value in {"+", "-", "@"}:
            self.index += 1
            operand = self.parse_prefix(stop=stop)
            node = {
                "type": "unary_operator",
                "operator": token.value,
                "operand": operand,
                "span": [token.start, self._end(operand)],
            }
        else:
            node = self.parse_atom(stop=stop)
        while self.peek() and self.peek().kind == "LPAREN":
            node = self.parse_invocation(node)
        while True:
            postfix = self.peek()
            if postfix is None:
                break
            if postfix.kind == "PERCENT":
                self.index += 1
                node = {
                    "type": "postfix_operator",
                    "operator": "%",
                    "operand": node,
                    "span": [self._start(node), postfix.end],
                }
            elif postfix.kind == "SPILL":
                self.index += 1
                node = {
                    "type": "postfix_operator",
                    "operator": "#",
                    "operand": node,
                    "span": [self._start(node), postfix.end],
                }
            else:
                break
        return node

    def parse_atom(self, *, stop: set[str]) -> dict[str, Any]:
        token = self.consume()
        if token.kind == "NUMBER":
            try:
                value: int | float = float(token.value)
                if value.is_integer() and "." not in token.value and "e" not in token.value.lower():
                    value = int(value)
            except ValueError:
                value = token.value
            return {"type": "number", "value": value, "raw": token.value, "span": [token.start, token.end]}
        if token.kind == "STRING":
            value = token.value[1:-1].replace('""', '"') if len(token.value) >= 2 else ""
            return {"type": "string", "value": value, "raw": token.value, "span": [token.start, token.end]}
        if token.kind == "BOOLEAN":
            return {"type": "boolean", "value": token.value.upper() == "TRUE", "raw": token.value, "span": [token.start, token.end]}
        if token.kind == "ERROR":
            return {"type": "error", "value": token.value.upper(), "span": [token.start, token.end]}
        if token.kind == "REFERENCE":
            return {"type": "reference", "value": token.value, "span": [token.start, token.end]}
        if token.kind == "STRUCTURED":
            return {"type": "structured_reference", "value": token.value, "span": [token.start, token.end]}
        if token.kind == "IDENT":
            if self.peek() and self.peek().kind == "LPAREN":
                return self.parse_call(token)
            return {"type": "name", "name": token.value, "span": [token.start, token.end]}
        if token.kind == "LPAREN":
            if self.peek() and self.peek().kind == "RPAREN":
                end = self.consume("RPAREN")
                return {"type": "group", "expression": {"type": "blank"}, "span": [token.start, end.end]}
            expressions = [self.parse_expression(0, stop={"COMMA", "RPAREN"})]
            while self.peek() and self.peek().kind == "COMMA":
                self.consume("COMMA")
                expressions.append(self.parse_expression(0, stop={"COMMA", "RPAREN"}))
            end = self.consume("RPAREN")
            expression = expressions[0] if len(expressions) == 1 else {"type": "union", "items": expressions}
            return {"type": "group", "expression": expression, "span": [token.start, end.end]}
        if token.kind == "LBRACE":
            return self.parse_array(token)
        if token.kind == "UNKNOWN":
            return {"type": "unknown", "value": token.value, "span": [token.start, token.end]}
        raise FormulaSyntaxError(f"Unexpected token {token.kind}", token)

    def parse_invocation(self, callee: dict[str, Any]) -> dict[str, Any]:
        open_token = self.consume("LPAREN")
        args: list[dict[str, Any]] = []
        separators: list[str] = []
        if self.peek() and self.peek().kind == "RPAREN":
            close = self.consume("RPAREN")
            return {
                "type": "invoke",
                "callee": callee,
                "arguments": args,
                "separators": separators,
                "span": [self._start(callee), close.end],
            }
        while True:
            current = self.peek()
            if current is None:
                raise FormulaSyntaxError("Unclosed invocation", open_token)
            if current.kind in {"COMMA", "SEMICOLON"}:
                args.append({"type": "missing"})
                separators.append(self.consume().value)
                continue
            args.append(self.parse_expression(0, stop={"COMMA", "SEMICOLON", "RPAREN"}))
            current = self.peek()
            if current and current.kind in {"COMMA", "SEMICOLON"}:
                separators.append(self.consume().value)
                continue
            close = self.consume("RPAREN")
            break
        return {
            "type": "invoke",
            "callee": callee,
            "arguments": args,
            "separators": separators,
            "span": [self._start(callee), close.end],
        }

    def parse_call(self, name_token: Token) -> dict[str, Any]:
        open_token = self.consume("LPAREN")
        args: list[dict[str, Any]] = []
        separators: list[str] = []
        if self.peek() and self.peek().kind == "RPAREN":
            close = self.consume("RPAREN")
            return {
                "type": "function_call",
                "name": name_token.value,
                "arguments": [],
                "span": [name_token.start, close.end],
            }
        expecting = True
        while True:
            current = self.peek()
            if current is None:
                raise FormulaSyntaxError("Unclosed function call", open_token)
            if current.kind == "RPAREN":
                if expecting and separators:
                    args.append({"type": "missing"})
                close = self.consume("RPAREN")
                break
            if current.kind in {"COMMA", "SEMICOLON"}:
                args.append({"type": "missing"})
                separators.append(self.consume().value)
                expecting = True
                continue
            args.append(self.parse_expression(0, stop={"COMMA", "SEMICOLON", "RPAREN"}))
            expecting = False
            current = self.peek()
            if current and current.kind in {"COMMA", "SEMICOLON"}:
                separators.append(self.consume().value)
                expecting = True
                continue
            if current and current.kind == "RPAREN":
                close = self.consume("RPAREN")
                break
            if current is None:
                raise FormulaSyntaxError("Unclosed function call", open_token)
            raise FormulaSyntaxError("Expected argument separator or closing parenthesis", current)
        return {
            "type": "function_call",
            "name": name_token.value,
            "arguments": args,
            "separators": separators,
            "span": [name_token.start, close.end],
        }

    def parse_array(self, open_token: Token) -> dict[str, Any]:
        rows: list[list[dict[str, Any]]] = [[]]
        if self.peek() and self.peek().kind == "RBRACE":
            close = self.consume("RBRACE")
            return {"type": "array_constant", "rows": rows, "span": [open_token.start, close.end]}
        while True:
            rows[-1].append(self.parse_expression(0, stop={"COMMA", "SEMICOLON", "RBRACE"}))
            token = self.peek()
            if token is None:
                raise FormulaSyntaxError("Unclosed array constant", open_token)
            if token.kind == "COMMA":
                self.consume("COMMA")
                continue
            if token.kind == "SEMICOLON":
                self.consume("SEMICOLON")
                rows.append([])
                continue
            close = self.consume("RBRACE")
            break
        return {"type": "array_constant", "rows": rows, "span": [open_token.start, close.end]}

    @staticmethod
    def _start(node: dict[str, Any]) -> int:
        span = node.get("span")
        return int(span[0]) if span else 0

    @staticmethod
    def _end(node: dict[str, Any]) -> int:
        span = node.get("span")
        return int(span[1]) if span else 0

    @staticmethod
    def _token_node(token: Token) -> dict[str, Any]:
        return {"type": "token", **token.as_dict()}


def _normalize_function_name(name: str) -> str:
    normalized = name.upper()
    for prefix in ("_XLFN.", "_XLWS.", "_XLPM."):
        normalized = normalized.replace(prefix, "")
    return normalized


def walk_ast(node: dict[str, Any] | None) -> Iterator[dict[str, Any]]:
    if not isinstance(node, dict):
        return
    yield node
    for key, value in node.items():
        if key in {"span", "raw", "value", "name", "operator", "type", "separators"}:
            continue
        if isinstance(value, dict):
            yield from walk_ast(value)
        elif isinstance(value, list):
            for item in value:
                if isinstance(item, dict):
                    yield from walk_ast(item)
                elif isinstance(item, list):
                    for nested in item:
                        if isinstance(nested, dict):
                            yield from walk_ast(nested)


def _constant_number(node: dict[str, Any] | None) -> float | None:
    if not isinstance(node, dict):
        return None
    if node.get("type") == "number" and isinstance(node.get("value"), int | float):
        return float(node["value"])
    if node.get("type") == "unary_operator" and node.get("operator") in {"+", "-"}:
        value = _constant_number(node.get("operand"))
        if value is not None:
            return value if node["operator"] == "+" else -value
    return None


def _constant_string(node: dict[str, Any] | None) -> str | None:
    if isinstance(node, dict) and node.get("type") == "string":
        return str(node.get("value", ""))
    return None


def _parse_a1_string(value: str, current_sheet: str) -> dict[str, Any] | None:
    text = value[1:] if value.startswith("=") else value
    match = _QUALIFIED_RE.fullmatch(text) or _UNQUALIFIED_RE.fullmatch(text)
    if not match:
        return None
    ref = match.group("ref")
    if not _valid_reference(ref):
        return None
    if "sheet" in match.groupdict() and match.groupdict().get("sheet"):
        raw_sheet = match.group("sheet")
        sheet = raw_sheet[1:-1].replace("''", "'") if raw_sheet.startswith("'") else raw_sheet
        external = match.groupdict().get("external")
    else:
        sheet = current_sheet
        external = None
    return {
        "sheet": sheet,
        "reference": ref.upper(),
        "external_workbook": external[1:-1] if external else None,
        "source": "constant_string",
        "confidence": "high",
    }


def _shift_single_reference(raw: str, row_delta: int, column_delta: int) -> str | None:
    qualifier = ""
    reference = raw
    qualified = _QUALIFIED_RE.fullmatch(raw)
    if qualified:
        reference = qualified.group("ref")
        qualifier = raw[: qualified.start("ref")]
    if not _valid_reference(reference):
        return None
    shifted: list[str] = []
    for component in reference.split(":"):
        match = _CELL_RE.match(component)
        if not match:
            return None
        col = _column_index(match.group("col")) + column_delta
        row = int(match.group("row")) + row_delta
        if not (1 <= col <= _MAX_COLUMN and 1 <= row <= _MAX_ROW):
            return None
        shifted.append(f"{_column_letters(col)}{row}")
    return qualifier + ":".join(shifted)


def _scope_analysis(root: dict[str, Any], *, defined_names: set[str]) -> dict[str, Any]:
    scopes: list[dict[str, Any]] = []
    symbols: list[dict[str, Any]] = []
    scope_counter = 0

    def visit(node: dict[str, Any], environment: list[dict[str, str]], path: str) -> None:
        nonlocal scope_counter
        node_type = node.get("type")
        if node_type == "function_call":
            name = _normalize_function_name(str(node.get("name", "")))
            args = node.get("arguments", [])
            if name == "LET" and args:
                scope_counter += 1
                scope_id = f"let:{scope_counter}"
                local: dict[str, str] = {}
                bindings: list[dict[str, Any]] = []
                pair_limit = max(0, len(args) - 1)
                for index in range(0, pair_limit, 2):
                    if index + 1 >= len(args):
                        break
                    name_node = args[index]
                    value_node = args[index + 1]
                    binding_name = name_node.get("name") if name_node.get("type") == "name" else None
                    visit(value_node, [*environment, local], f"{path}.arguments[{index + 1}]")
                    if binding_name:
                        normalized = str(binding_name).casefold()
                        local[normalized] = scope_id
                        bindings.append({"name": binding_name, "argument_index": index, "value_argument_index": index + 1})
                if len(args) % 2 == 1:
                    visit(args[-1], [*environment, local], f"{path}.arguments[{len(args) - 1}]")
                scopes.append({"id": scope_id, "kind": "LET", "bindings": bindings, "path": path})
                return
            if name == "LAMBDA" and args:
                scope_counter += 1
                scope_id = f"lambda:{scope_counter}"
                local: dict[str, str] = {}
                parameters: list[str] = []
                for parameter in args[:-1]:
                    if parameter.get("type") == "name":
                        parameter_name = str(parameter.get("name"))
                        parameters.append(parameter_name)
                        local[parameter_name.casefold()] = scope_id
                visit(args[-1], [*environment, local], f"{path}.arguments[{len(args) - 1}]")
                scopes.append({"id": scope_id, "kind": "LAMBDA", "parameters": parameters, "path": path})
                return
        if node_type == "name":
            name = str(node.get("name", ""))
            normalized = name.casefold()
            resolution = "unknown"
            scope_id = None
            for scope in reversed(environment):
                if normalized in scope:
                    resolution = "local_symbol"
                    scope_id = scope[normalized]
                    break
            if resolution == "unknown" and normalized in defined_names:
                resolution = "defined_name"
            symbols.append({"name": name, "resolution": resolution, "scope_id": scope_id, "path": path})
            return
        for key, value in node.items():
            if isinstance(value, dict):
                visit(value, environment, f"{path}.{key}")
            elif isinstance(value, list):
                for index, item in enumerate(value):
                    if isinstance(item, dict):
                        visit(item, environment, f"{path}.{key}[{index}]")
                    elif isinstance(item, list):
                        for nested_index, nested in enumerate(item):
                            if isinstance(nested, dict):
                                visit(nested, environment, f"{path}.{key}[{index}][{nested_index}]")

    visit(root, [], "root")
    return {"scopes": scopes, "symbol_references": symbols}


def _function_and_dynamic_analysis(root: dict[str, Any], *, current_sheet: str) -> dict[str, Any]:
    calls: list[dict[str, Any]] = []
    counts: dict[str, int] = {}
    volatile: list[str] = []
    dynamic_array: list[str] = []
    resolved_dynamic: list[dict[str, Any]] = []
    unresolved_dynamic: list[dict[str, Any]] = []
    spill_operator = False
    implicit_intersection = False
    for node in walk_ast(root):
        if node.get("type") == "postfix_operator" and node.get("operator") == "#":
            spill_operator = True
        if node.get("type") == "unary_operator" and node.get("operator") == "@":
            implicit_intersection = True
        if node.get("type") != "function_call":
            continue
        raw_name = str(node.get("name", ""))
        name = _normalize_function_name(raw_name)
        counts[name] = counts.get(name, 0) + 1
        record = {
            "name": raw_name,
            "normalized_name": name,
            "argument_count": len(node.get("arguments", [])),
            "volatile": name in _VOLATILE_FUNCTIONS,
            "dynamic_array": name in _DYNAMIC_ARRAY_FUNCTIONS,
            "dynamic_reference": name in _DYNAMIC_REFERENCE_FUNCTIONS,
            "future_function_prefix": raw_name.upper().startswith(("_XLFN.", "_XLWS.")),
        }
        calls.append(record)
        if record["volatile"] and name not in volatile:
            volatile.append(name)
        if record["dynamic_array"] and name not in dynamic_array:
            dynamic_array.append(name)
        args = node.get("arguments", [])
        if name == "INDIRECT":
            literal = _constant_string(args[0] if args else None)
            parsed = _parse_a1_string(literal, current_sheet) if literal is not None else None
            if parsed:
                resolved_dynamic.append({"function": name, **parsed})
            else:
                unresolved_dynamic.append(
                    {
                        "function": name,
                        "reason": "reference text is not a static A1 string literal",
                        "confidence": "unknown",
                    }
                )
        elif name == "OFFSET":
            base = args[0] if args else None
            row_delta = _constant_number(args[1] if len(args) > 1 else None)
            col_delta = _constant_number(args[2] if len(args) > 2 else None)
            if base and base.get("type") == "reference" and row_delta is not None and col_delta is not None:
                shifted = _shift_single_reference(str(base.get("value")), int(row_delta), int(col_delta))
                if shifted:
                    parsed = _parse_a1_string(shifted, current_sheet)
                    if parsed:
                        resolved_dynamic.append({"function": name, **parsed})
                        continue
            unresolved_dynamic.append(
                {
                    "function": name,
                    "reason": "base reference or row/column offsets are not statically resolvable constants",
                    "confidence": "unknown",
                }
            )
    return {
        "functions": calls,
        "function_counts": dict(sorted(counts.items())),
        "volatility": {"volatile": bool(volatile), "functions": volatile},
        "dynamic_array": {
            "candidate": bool(dynamic_array or spill_operator),
            "functions": dynamic_array,
            "spill_operator": spill_operator,
            "implicit_intersection": implicit_intersection,
        },
        "dynamic_references": {"resolved": resolved_dynamic, "unresolved": unresolved_dynamic},
    }


def parse_formula_ast(
    formula: str,
    *,
    current_sheet: str = "",
    defined_names: Iterable[str] = (),
    include_tokens: bool = False,
) -> dict[str, Any]:
    text = formula[1:] if formula.startswith("=") else formula
    tokens = tokenize_formula(text)
    diagnostics: list[dict[str, Any]] = []
    try:
        parser = _Parser(tokens)
        root = parser.parse()
        diagnostics.extend(parser.diagnostics)
        state = "parsed" if not diagnostics else "partial"
    except FormulaSyntaxError as exc:
        token = exc.token
        diagnostics.append(
            {
                "code": "FORMULA_AST_PARSE_ERROR",
                "message": str(exc),
                "start": token.start if token else None,
                "token": token.as_dict() if token else None,
            }
        )
        root = {"type": "unparsed", "text": text}
        state = "fallback"
    defined_lookup = {name.casefold() for name in defined_names if name}
    scope = _scope_analysis(root, defined_names=defined_lookup)
    semantic = _function_and_dynamic_analysis(root, current_sheet=current_sheet)
    result: dict[str, Any] = {
        "state": state,
        "root": root,
        "diagnostics": diagnostics,
        "scope_analysis": scope,
        **semantic,
    }
    if include_tokens:
        result["tokens"] = [token.as_dict() for token in tokens]
    else:
        result["token_count"] = len(tokens)
    return result
