from __future__ import annotations

import re
from xml.etree.ElementTree import ParseError

from defusedxml import ElementTree as DET
from defusedxml.common import DefusedXmlException

from .exceptions import XMLParseError, XMLSecurityError

_DANGEROUS_XML = re.compile(br"<!\s*(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_RANGE_RE = re.compile(
    r"^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$"
)


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def namespace_uri(tag: str) -> str | None:
    if tag.startswith("{") and "}" in tag:
        return tag[1:].split("}", 1)[0]
    return None


def attr_by_local_name(element, name: str, default=None):
    if name in element.attrib:
        return element.attrib[name]
    for key, value in element.attrib.items():
        if local_name(key) == name:
            return value
    return default


def bool_attr(value: str | None, default: bool = False) -> bool:
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "on", "yes"}


def int_attr(value: str | None, default: int | None = None) -> int | None:
    if value is None or value == "":
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def float_attr(value: str | None, default: float | None = None) -> float | None:
    if value is None or value == "":
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def parse_xml_bytes(data: bytes, *, part: str = "<memory>"):
    if _DANGEROUS_XML.search(data[: min(len(data), 1_048_576)]):
        raise XMLSecurityError(
            f"DTD or entity declaration is not allowed in {part}.",
            details={"part": part},
        )
    try:
        return DET.fromstring(data)
    except DefusedXmlException as exc:
        raise XMLSecurityError(
            f"Unsafe XML construct in {part}: {exc}",
            details={"part": part, "exception": type(exc).__name__},
        ) from exc
    except ParseError as exc:
        raise XMLParseError(
            f"Malformed XML in {part}: {exc}",
            details={"part": part, "exception": type(exc).__name__},
        ) from exc


def safe_iterparse(stream, *, events=("start", "end"), part: str = "<stream>"):
    """Yield protected iterparse events and translate security failures.

    DefusedXML can raise while the iterator is being consumed, not only when
    it is created, so this wrapper must itself be a generator. The package
    layer bounds the stream size before parsing.
    """

    try:
        iterator = DET.iterparse(stream, events=events)
        yield from iterator
    except DefusedXmlException as exc:
        raise XMLSecurityError(
            f"Unsafe XML construct in {part}: {exc}",
            details={"part": part, "exception": type(exc).__name__},
        ) from exc
    except ParseError as exc:
        raise XMLParseError(
            f"Malformed XML in {part}: {exc}",
            details={"part": part, "exception": type(exc).__name__},
        ) from exc


def all_text(element, *, text_tag: str = "t") -> str:
    pieces: list[str] = []
    for descendant in element.iter():
        if local_name(descendant.tag) == text_tag and descendant.text:
            pieces.append(descendant.text)
    return "".join(pieces)


def text_runs(element) -> list[dict]:
    runs: list[dict] = []
    direct_text = [
        child.text or ""
        for child in element
        if local_name(child.tag) == "t"
    ]
    if direct_text:
        runs.append({"text": "".join(direct_text), "properties": None})
    for child in element:
        if local_name(child.tag) != "r":
            continue
        text = all_text(child)
        props = None
        for run_child in child:
            if local_name(run_child.tag) == "rPr":
                props = {
                    local_name(prop.tag): dict(prop.attrib)
                    for prop in run_child
                }
                break
        runs.append({"text": text, "properties": props})
    if not runs:
        text = all_text(element)
        if text:
            runs.append({"text": text, "properties": None})
    return runs


def column_letters_to_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        if not ("A" <= char <= "Z"):
            raise ValueError(f"Invalid column letters: {letters}")
        value = value * 26 + (ord(char) - ord("A") + 1)
    return value


def column_index_to_letters(index: int) -> str:
    if index < 1:
        raise ValueError("Column index must be positive")
    result: list[str] = []
    while index:
        index, rem = divmod(index - 1, 26)
        result.append(chr(ord("A") + rem))
    return "".join(reversed(result))


def split_cell_reference(reference: str) -> tuple[int, int]:
    match = _CELL_RE.match(reference)
    if not match:
        raise ValueError(f"Invalid A1 cell reference: {reference}")
    return int(match.group(2)), column_letters_to_index(match.group(1))


def normalize_cell_reference(reference: str) -> str:
    row, col = split_cell_reference(reference)
    return f"{column_index_to_letters(col)}{row}"


def parse_range(reference: str) -> tuple[int, int, int, int]:
    match = _RANGE_RE.match(reference)
    if not match:
        raise ValueError(f"Invalid A1 range reference: {reference}")
    start_col = column_letters_to_index(match.group(1))
    start_row = int(match.group(2))
    end_col = column_letters_to_index(match.group(3) or match.group(1))
    end_row = int(match.group(4) or match.group(2))
    return start_row, start_col, end_row, end_col


def make_dimension(min_row: int | None, min_col: int | None, max_row: int, max_col: int) -> str | None:
    if min_row is None or min_col is None or max_row < 1 or max_col < 1:
        return None
    start = f"{column_index_to_letters(min_col)}{min_row}"
    end = f"{column_index_to_letters(max_col)}{max_row}"
    return start if start == end else f"{start}:{end}"
