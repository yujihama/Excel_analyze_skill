from __future__ import annotations

# OOXML formula text can store an unquoted worksheet qualifier whose name
# begins with a digit (for example, 01_Input!A1). The trailing ``!`` keeps the
# qualifier unambiguous from an ordinary numeric literal.
REFERENCE_BODY_PATTERN = (
    r"(?:"
    r"\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r"|\$?\d+:\$?\d+"
    r")"
)
UNQUOTED_SHEET_COMPONENT_PATTERN = r"[A-Za-z0-9_\\\u0080-\uffff][A-Za-z0-9_.\\\u0080-\uffff]*"
QUOTED_SHEET_SPEC_PATTERN = r"'(?:[^']|'')+'"
SHEET_SPEC_PATTERN = (
    rf"(?:{QUOTED_SHEET_SPEC_PATTERN}|"
    rf"{UNQUOTED_SHEET_COMPONENT_PATTERN}(?::{UNQUOTED_SHEET_COMPONENT_PATTERN})?)"
)


def has_reference_boundaries(text: str, start: int, end: int) -> bool:
    before = text[start - 1] if start else ""
    after = text[end] if end < len(text) else ""
    if before and (before.isalnum() or before in "_.$\\"):
        return False
    if after and (after.isalnum() or after in "_.$\\"):
        return False
    # A qualifier unsupported by the scanner must not silently turn its A1
    # suffix into a reference on the current sheet.
    prefix_index = start - 1
    while prefix_index >= 0 and text[prefix_index].isspace():
        prefix_index -= 1
    return prefix_index < 0 or text[prefix_index] != "!"
