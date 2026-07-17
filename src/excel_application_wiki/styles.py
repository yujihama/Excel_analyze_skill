from __future__ import annotations

import colorsys
import datetime as dt
import math
import re
from dataclasses import dataclass, field
from typing import Any

from .models import Diagnostic
from .xmlutil import bool_attr, float_attr, int_attr, local_name

BUILTIN_NUMBER_FORMATS: dict[int, str] = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "mm-dd-yy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yy h:mm",
    37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    48: "##0.0E+0",
    49: "@",
}

_DATE_IDS = set(range(14, 23)) | {
    27,
    28,
    29,
    30,
    31,
    32,
    33,
    34,
    35,
    36,
    45,
    46,
    47,
    50,
    51,
    52,
    53,
    54,
    55,
    56,
    57,
    58,
}
_QUOTED_RE = re.compile(r'"(?:[^"]|"")*"')
_ESCAPED_RE = re.compile(r"\\.")
_COLOR_OR_CONDITION_RE = re.compile(r"\[(?!h+\]|m+\]|s+\])[^\]]+\]", re.IGNORECASE)

# Default indexed palette. Entries are RGB (without alpha). The package-level
# indexedColors collection, when present, takes precedence over these values.
_DEFAULT_INDEXED_COLORS = [
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
    "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
    "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
    "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
    "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
    "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
]
_THEME_INDEX_NAMES = {
    0: "lt1",
    1: "dk1",
    2: "lt2",
    3: "dk2",
    4: "accent1",
    5: "accent2",
    6: "accent3",
    7: "accent4",
    8: "accent5",
    9: "accent6",
    10: "hlink",
    11: "folHlink",
}


def _optional_bool(value: str | None) -> bool | None:
    if value is None:
        return None
    return bool_attr(value)


def _value_attribute(element) -> str | None:
    return element.attrib.get("val") if element is not None else None


def _normalize_rgb(value: str | None) -> str | None:
    if not value:
        return None
    value = value.strip().lstrip("#").upper()
    if len(value) == 8:
        value = value[-6:]
    if len(value) != 6 or any(char not in "0123456789ABCDEF" for char in value):
        return None
    return value


def _apply_tint(rgb: str, tint: float | None) -> str:
    if tint is None or tint == 0:
        return rgb
    red, green, blue = (int(rgb[index : index + 2], 16) / 255 for index in (0, 2, 4))
    hue, lightness, saturation = colorsys.rgb_to_hls(red, green, blue)
    tint = max(-1.0, min(1.0, tint))
    if tint < 0:
        lightness *= 1 + tint
    else:
        lightness = lightness * (1 - tint) + tint
    red, green, blue = colorsys.hls_to_rgb(hue, max(0.0, min(1.0, lightness)), saturation)
    return "".join(f"{round(channel * 255):02X}" for channel in (red, green, blue))


def parse_theme_colors(root) -> dict[str, Any]:
    """Extract the DrawingML color scheme in spreadsheet theme-index order."""

    scheme = next((item for item in root.iter() if local_name(item.tag) == "clrScheme"), None)
    if scheme is None:
        return {"name": None, "colors": {}, "indexed": {}}
    colors: dict[str, str] = {}
    for item in scheme:
        key = local_name(item.tag)
        source = next(iter(item), None)
        if source is None:
            continue
        source_name = local_name(source.tag)
        raw = source.attrib.get("lastClr") if source_name == "sysClr" else source.attrib.get("val")
        rgb = _normalize_rgb(raw)
        if rgb:
            colors[key] = rgb
    indexed = {
        str(index): colors[name]
        for index, name in _THEME_INDEX_NAMES.items()
        if name in colors
    }
    return {"name": scheme.attrib.get("name"), "colors": colors, "indexed": indexed}


@dataclass(slots=True)
class StyleTable:
    custom_number_formats: dict[int, str] = field(default_factory=dict)
    fonts: list[dict[str, Any]] = field(default_factory=list)
    fills: list[dict[str, Any]] = field(default_factory=list)
    borders: list[dict[str, Any]] = field(default_factory=list)
    cell_xfs: list[dict[str, Any]] = field(default_factory=list)
    style_xfs: list[dict[str, Any]] = field(default_factory=list)
    cell_styles: list[dict[str, Any]] = field(default_factory=list)
    dxfs: list[dict[str, Any]] = field(default_factory=list)
    indexed_colors: list[str] = field(default_factory=lambda: list(_DEFAULT_INDEXED_COLORS))
    theme: dict[str, Any] = field(default_factory=lambda: {"name": None, "colors": {}, "indexed": {}})
    counts: dict[str, int] = field(default_factory=dict)
    diagnostics: list[Diagnostic] = field(default_factory=list)
    _reported_invalid_styles: set[int] = field(default_factory=set)
    _reported_invalid_components: set[tuple[str, int]] = field(default_factory=set)

    @classmethod
    def from_root(
        cls,
        root,
        diagnostics: list[Diagnostic] | None = None,
        *,
        theme: dict[str, Any] | None = None,
    ) -> StyleTable:
        table = cls(
            diagnostics=diagnostics if diagnostics is not None else [],
            theme=theme or {"name": None, "colors": {}, "indexed": {}},
        )
        for child in root:
            name = local_name(child.tag)
            if name == "numFmts":
                for item in child:
                    if local_name(item.tag) != "numFmt":
                        continue
                    num_fmt_id = int_attr(item.attrib.get("numFmtId"))
                    format_code = item.attrib.get("formatCode")
                    if num_fmt_id is not None and format_code is not None:
                        table.custom_number_formats[num_fmt_id] = format_code
                table.counts[name] = len(table.custom_number_formats)
            elif name == "fonts":
                table.fonts = [table._parse_font(item) for item in child if local_name(item.tag) == "font"]
                table.counts[name] = len(table.fonts)
            elif name == "fills":
                table.fills = [table._parse_fill(item) for item in child if local_name(item.tag) == "fill"]
                table.counts[name] = len(table.fills)
            elif name == "borders":
                table.borders = [table._parse_border(item) for item in child if local_name(item.tag) == "border"]
                table.counts[name] = len(table.borders)
            elif name == "cellXfs":
                table.cell_xfs = [table._parse_xf(item) for item in child if local_name(item.tag) == "xf"]
                table.counts[name] = len(table.cell_xfs)
            elif name == "cellStyleXfs":
                table.style_xfs = [table._parse_xf(item) for item in child if local_name(item.tag) == "xf"]
                table.counts[name] = len(table.style_xfs)
            elif name == "cellStyles":
                table.cell_styles = [
                    {
                        "name": item.attrib.get("name"),
                        "xf_id": int_attr(item.attrib.get("xfId")),
                        "builtin_id": int_attr(item.attrib.get("builtinId")),
                        "hidden": bool_attr(item.attrib.get("hidden")),
                        "custom_builtin": bool_attr(item.attrib.get("customBuiltin")),
                    }
                    for item in child
                    if local_name(item.tag) == "cellStyle"
                ]
                table.counts[name] = len(table.cell_styles)
            elif name == "dxfs":
                table.dxfs = [table._parse_dxf(item) for item in child if local_name(item.tag) == "dxf"]
                table.counts[name] = len(table.dxfs)
            elif name == "tableStyles":
                table.counts[name] = len(list(child))
                table.counts["defaultTableStyle"] = child.attrib.get("defaultTableStyle")
                table.counts["defaultPivotStyle"] = child.attrib.get("defaultPivotStyle")
            elif name == "colors":
                indexed_parent = next((item for item in child if local_name(item.tag) == "indexedColors"), None)
                if indexed_parent is not None:
                    parsed = [
                        _normalize_rgb(item.attrib.get("rgb"))
                        for item in indexed_parent
                        if local_name(item.tag) == "rgbColor"
                    ]
                    table.indexed_colors = [value or "000000" for value in parsed]
                    table.counts["indexedColors"] = len(table.indexed_colors)
        return table

    @staticmethod
    def _parse_xf(element) -> dict[str, Any]:
        record: dict[str, Any] = {
            "num_fmt_id": int_attr(element.attrib.get("numFmtId"), 0),
            "font_id": int_attr(element.attrib.get("fontId"), 0),
            "fill_id": int_attr(element.attrib.get("fillId"), 0),
            "border_id": int_attr(element.attrib.get("borderId"), 0),
            "xf_id": int_attr(element.attrib.get("xfId")),
            "apply_number_format": _optional_bool(element.attrib.get("applyNumberFormat")),
            "apply_font": _optional_bool(element.attrib.get("applyFont")),
            "apply_fill": _optional_bool(element.attrib.get("applyFill")),
            "apply_border": _optional_bool(element.attrib.get("applyBorder")),
            "apply_alignment": _optional_bool(element.attrib.get("applyAlignment")),
            "apply_protection": _optional_bool(element.attrib.get("applyProtection")),
            "quote_prefix": bool_attr(element.attrib.get("quotePrefix")),
            "pivot_button": bool_attr(element.attrib.get("pivotButton")),
        }
        for child in element:
            name = local_name(child.tag)
            if name == "alignment":
                record["alignment"] = dict(child.attrib)
            elif name == "protection":
                record["protection"] = dict(child.attrib)
        return record

    def _parse_color(self, element) -> dict[str, Any] | None:
        if element is None:
            return None
        record: dict[str, Any] = {"raw": dict(element.attrib)}
        tint = float_attr(element.attrib.get("tint"))
        rgb = _normalize_rgb(element.attrib.get("rgb"))
        if rgb:
            record.update({"type": "rgb", "rgb": rgb, "resolved_rgb": _apply_tint(rgb, tint)})
        elif element.attrib.get("indexed") is not None:
            index = int_attr(element.attrib.get("indexed"))
            resolved = self.indexed_colors[index] if index is not None and 0 <= index < len(self.indexed_colors) else None
            record.update({"type": "indexed", "indexed": index, "resolved_rgb": _apply_tint(resolved, tint) if resolved else None})
        elif element.attrib.get("theme") is not None:
            index = int_attr(element.attrib.get("theme"))
            resolved = self.theme.get("indexed", {}).get(str(index)) if index is not None else None
            record.update(
                {
                    "type": "theme",
                    "theme": index,
                    "theme_name": _THEME_INDEX_NAMES.get(index),
                    "resolved_rgb": _apply_tint(resolved, tint) if resolved else None,
                }
            )
        elif bool_attr(element.attrib.get("auto")):
            record.update({"type": "auto", "auto": True, "resolved_rgb": None})
        else:
            record.update({"type": "unknown", "resolved_rgb": None})
        if tint is not None:
            record["tint"] = tint
        return record

    def _parse_font(self, element) -> dict[str, Any]:
        record: dict[str, Any] = {}
        for child in element:
            name = local_name(child.tag)
            if name in {"b", "i", "strike", "outline", "shadow", "condense", "extend"}:
                record[{"b": "bold", "i": "italic"}.get(name, name)] = bool_attr(child.attrib.get("val"), True)
            elif name == "u":
                record["underline"] = child.attrib.get("val", "single")
            elif name == "sz":
                record["size"] = float_attr(child.attrib.get("val"))
            elif name == "name":
                record["name"] = child.attrib.get("val")
            elif name in {"family", "charset", "scheme", "vertAlign"}:
                record[{"vertAlign": "vertical_alignment"}.get(name, name)] = child.attrib.get("val")
            elif name == "color":
                record["color"] = self._parse_color(child)
        return record

    def _parse_fill(self, element) -> dict[str, Any]:
        child = next(iter(element), None)
        if child is None:
            return {"type": "empty"}
        name = local_name(child.tag)
        if name == "patternFill":
            return {
                "type": "pattern",
                "pattern_type": child.attrib.get("patternType"),
                "foreground": self._parse_color(next((item for item in child if local_name(item.tag) == "fgColor"), None)),
                "background": self._parse_color(next((item for item in child if local_name(item.tag) == "bgColor"), None)),
            }
        if name == "gradientFill":
            stops = []
            for stop in child:
                if local_name(stop.tag) != "stop":
                    continue
                color_element = next(iter(stop), None)
                stops.append({"position": float_attr(stop.attrib.get("position")), "color": self._parse_color(color_element)})
            return {"type": "gradient", "attributes": dict(child.attrib), "stops": stops}
        return {"type": name, "attributes": dict(child.attrib)}

    def _parse_border_side(self, element) -> dict[str, Any]:
        color = next((item for item in element if local_name(item.tag) == "color"), None)
        return {"style": element.attrib.get("style"), "color": self._parse_color(color)}

    def _parse_border(self, element) -> dict[str, Any]:
        record: dict[str, Any] = {
            "diagonal_up": bool_attr(element.attrib.get("diagonalUp")),
            "diagonal_down": bool_attr(element.attrib.get("diagonalDown")),
            "outline": bool_attr(element.attrib.get("outline"), True),
        }
        for child in element:
            name = local_name(child.tag)
            if name in {"left", "right", "top", "bottom", "diagonal", "vertical", "horizontal", "start", "end"}:
                record[name] = self._parse_border_side(child)
        return record

    def _parse_dxf(self, element) -> dict[str, Any]:
        record: dict[str, Any] = {}
        for child in element:
            name = local_name(child.tag)
            if name == "font":
                record["font"] = self._parse_font(child)
            elif name == "fill":
                record["fill"] = self._parse_fill(child)
            elif name == "border":
                record["border"] = self._parse_border(child)
            elif name == "numFmt":
                record["number_format"] = {
                    "id": int_attr(child.attrib.get("numFmtId")),
                    "code": child.attrib.get("formatCode"),
                }
            elif name == "alignment":
                record["alignment"] = dict(child.attrib)
            elif name == "protection":
                record["protection"] = dict(child.attrib)
        return record

    def number_format_code(self, num_fmt_id: int | None) -> str | None:
        if num_fmt_id is None:
            return None
        return self.custom_number_formats.get(num_fmt_id, BUILTIN_NUMBER_FORMATS.get(num_fmt_id))

    def _component(self, items: list[dict[str, Any]], index: int | None, kind: str) -> dict[str, Any] | None:
        if index is None:
            return None
        if 0 <= index < len(items):
            return items[index]
        key = (kind, index)
        if key not in self._reported_invalid_components:
            self.diagnostics.append(
                Diagnostic(
                    "warning",
                    f"{kind.upper()}_INDEX_OUT_OF_RANGE",
                    f"{kind} index {index} is outside the collection (count={len(items)}).",
                )
            )
            self._reported_invalid_components.add(key)
        return None

    @staticmethod
    def _effective_value(cell_xf: dict[str, Any], base_xf: dict[str, Any] | None, key: str, apply_key: str) -> Any:
        apply = cell_xf.get(apply_key)
        if apply is False and base_xf is not None:
            return base_xf.get(key)
        if key in cell_xf and cell_xf.get(key) is not None:
            return cell_xf.get(key)
        return base_xf.get(key) if base_xf else None

    def resolve_dxf(self, index: int | None) -> dict[str, Any] | None:
        if index is None:
            return None
        value = self._component(self.dxfs, index, "dxf")
        return {"index": index, "valid": value is not None, "style": value}

    def resolve(self, style_index: int | None) -> dict[str, Any] | None:
        if style_index is None:
            return None
        if style_index < 0 or style_index >= len(self.cell_xfs):
            if style_index not in self._reported_invalid_styles:
                self.diagnostics.append(
                    Diagnostic(
                        "warning",
                        "STYLE_INDEX_OUT_OF_RANGE",
                        f"Style index {style_index} is outside cellXfs (count={len(self.cell_xfs)}).",
                    )
                )
                self._reported_invalid_styles.add(style_index)
            return {"index": style_index, "valid": False}

        cell_xf = dict(self.cell_xfs[style_index])
        xf_id = cell_xf.get("xf_id")
        base_xf = self.style_xfs[xf_id] if xf_id is not None and 0 <= xf_id < len(self.style_xfs) else None
        font_id = self._effective_value(cell_xf, base_xf, "font_id", "apply_font")
        fill_id = self._effective_value(cell_xf, base_xf, "fill_id", "apply_fill")
        border_id = self._effective_value(cell_xf, base_xf, "border_id", "apply_border")
        num_fmt_id = self._effective_value(cell_xf, base_xf, "num_fmt_id", "apply_number_format")
        alignment = (
            cell_xf.get("alignment")
            if cell_xf.get("apply_alignment") is not False and cell_xf.get("alignment") is not None
            else (base_xf or {}).get("alignment")
        )
        protection = (
            cell_xf.get("protection")
            if cell_xf.get("apply_protection") is not False and cell_xf.get("protection") is not None
            else (base_xf or {}).get("protection")
        )
        format_code = self.number_format_code(num_fmt_id)
        classification = classify_number_format(num_fmt_id, format_code)
        named_style = next((style for style in self.cell_styles if style.get("xf_id") == xf_id), None)
        return {
            "index": style_index,
            "valid": True,
            "cell_xf": cell_xf,
            "base_style_xf": base_xf,
            "named_style": named_style,
            "effective": {
                "font_id": font_id,
                "font": self._component(self.fonts, font_id, "font"),
                "fill_id": fill_id,
                "fill": self._component(self.fills, fill_id, "fill"),
                "border_id": border_id,
                "border": self._component(self.borders, border_id, "border"),
                "number_format_id": num_fmt_id,
                "number_format_code": format_code,
                "alignment": alignment,
                "protection": protection,
                "quote_prefix": cell_xf.get("quote_prefix", False),
            },
            # Kept at the top level for v0.1 consumers.
            "number_format_id": num_fmt_id,
            "number_format_code": format_code,
            "value_classification": classification,
        }

    def summary(self) -> dict[str, Any]:
        return {
            "counts": self.counts,
            "custom_number_formats": self.custom_number_formats,
            "cell_xf_count": len(self.cell_xfs),
            "style_xf_count": len(self.style_xfs),
            "theme": self.theme,
            "indexed_color_count": len(self.indexed_colors),
            "cell_styles": self.cell_styles,
            "differential_format_count": len(self.dxfs),
        }


def classify_number_format(num_fmt_id: int | None, format_code: str | None) -> str | None:
    if num_fmt_id in _DATE_IDS:
        if num_fmt_id in {18, 19, 20, 21, 45, 46, 47}:
            return "time"
        if num_fmt_id == 22:
            return "datetime"
        return "date"
    if not format_code:
        return None
    code = _QUOTED_RE.sub("", format_code)
    code = _ESCAPED_RE.sub("", code)
    code = _COLOR_OR_CONDITION_RE.sub("", code)
    lower = code.lower()
    has_date = bool(re.search(r"(?<![a-z])[dmy]+", lower))
    has_time = bool(re.search(r"(?<![a-z])[hs]+", lower)) or "am/pm" in lower or "a/p" in lower
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    return None


def excel_serial_to_iso(
    value: float | int,
    *,
    date1904: bool,
    classification: str,
) -> tuple[str | None, dict]:
    """Convert an Excel serial while preserving the 1900 leap-year quirk."""

    numeric = float(value)
    days = math.floor(numeric)
    fraction = numeric - days
    seconds = round(fraction * 86400)
    if seconds >= 86400:
        days += 1
        seconds -= 86400

    details: dict[str, Any] = {
        "date_system": "1904" if date1904 else "1900",
        "serial": numeric,
    }

    if date1904:
        date_value = dt.date(1904, 1, 1) + dt.timedelta(days=days)
    else:
        if days == 60:
            details["excel_leap_year_bug"] = True
            if classification == "date":
                return "1900-02-29", details
            if classification == "datetime":
                time_value = (dt.datetime.min + dt.timedelta(seconds=seconds)).time()
                return f"1900-02-29T{time_value.isoformat()}", details
        adjustment = days if days < 60 else days - 1
        date_value = dt.date(1899, 12, 31) + dt.timedelta(days=adjustment)

    time_value = (dt.datetime.min + dt.timedelta(seconds=seconds)).time()
    if classification == "date":
        return date_value.isoformat(), details
    if classification == "time":
        return time_value.isoformat(), details
    if classification == "datetime":
        return dt.datetime.combine(date_value, time_value).isoformat(), details
    return None, details
