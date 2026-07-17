from __future__ import annotations

from collections.abc import Iterable, Iterator, Mapping
from typing import Any

from .xmlutil import attr_by_local_name, local_name

DEFAULT_CACHE_SAMPLE_LIMIT = 20

CACHE_CONTAINER_KINDS = frozenset({"numCache", "strCache", "multiLvlStrCache"})
LITERAL_CONTAINER_KINDS = frozenset({"numLit", "strLit"})
REFERENCE_CONTAINER_KINDS = frozenset({"numRef", "strRef", "multiLvlStrRef"})
VALUE_CONTAINER_KINDS = CACHE_CONTAINER_KINDS | LITERAL_CONTAINER_KINDS

__all__ = [
    "CACHE_CONTAINER_KINDS",
    "DEFAULT_CACHE_SAMPLE_LIMIT",
    "LITERAL_CONTAINER_KINDS",
    "REFERENCE_CONTAINER_KINDS",
    "VALUE_CONTAINER_KINDS",
    "cached_value_sample",
    "parse_chart_cache",
    "parse_chart_source",
]


def _parsed_int(raw: str | None) -> int | None:
    if raw is None or raw == "":
        return None
    try:
        return int(raw)
    except (TypeError, ValueError):
        return None


def _missing_cache_text_record() -> dict[str, Any]:
    return {"present": False, "text": None}


def _cache_text_record(element) -> dict[str, Any]:
    return {"present": True, "text": element.text}


def _missing_cache_integer_record() -> dict[str, Any]:
    return {"present": False, "raw": None, "value": None}


def _cache_integer_record(element, *, attribute: str) -> dict[str, Any]:
    raw = attr_by_local_name(element, attribute)
    return {"present": True, "raw": raw, "value": _parsed_int(raw)}


def _extra_attributes(element, *, excluded: frozenset[str] = frozenset()) -> dict[str, str]:
    return {
        key: value
        for key, value in sorted(element.attrib.items())
        if local_name(key) not in excluded
    }


def _parse_point(element, *, ordinal: int) -> dict[str, Any]:
    idx_raw = attr_by_local_name(element, "idx")
    value_records = [
        _cache_text_record(child)
        for child in element
        if local_name(child.tag) == "v"
    ]
    record = {
        "ordinal": ordinal,
        "idx": {
            "raw": idx_raw,
            "value": _parsed_int(idx_raw),
        },
        "value": value_records[0] if value_records else _missing_cache_text_record(),
        "extra_values": value_records[1:],
    }
    extra_attributes = _extra_attributes(element, excluded=frozenset({"idx"}))
    if extra_attributes:
        record["attributes"] = extra_attributes
    return record


def _parse_points(parent) -> list[dict[str, Any]]:
    points: list[dict[str, Any]] = []
    for child in parent:
        if local_name(child.tag) != "pt":
            continue
        points.append(_parse_point(child, ordinal=len(points)))
    return points


def _first_and_extras(records: list[dict[str, Any]], missing: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    if not records:
        return missing, []
    return records[0], records[1:]


def parse_chart_cache(element) -> dict[str, Any]:
    """Parse a chart cache or literal value container without reordering points.

    Supported OOXML containers are ``numCache``, ``strCache``,
    ``multiLvlStrCache``, ``numLit``, and ``strLit``. Raw lexical values are
    canonical; parsed integers are convenience fields only. Lists retain XML
    order and therefore preserve duplicate, sparse, or out-of-order ``idx``
    values.
    """

    container_kind = local_name(element.tag)
    if container_kind not in VALUE_CONTAINER_KINDS:
        supported = ", ".join(sorted(VALUE_CONTAINER_KINDS))
        raise ValueError(f"Unsupported chart value container {container_kind!r}; expected one of: {supported}")

    format_codes: list[dict[str, Any]] = []
    point_counts: list[dict[str, Any]] = []
    levels: list[dict[str, Any]] = []
    for child in element:
        name = local_name(child.tag)
        if name == "formatCode":
            format_codes.append(_cache_text_record(child))
        elif name == "ptCount":
            point_counts.append(_cache_integer_record(child, attribute="val"))
        elif name == "lvl":
            points = _parse_points(child)
            level = {
                "ordinal": len(levels),
                "points": points,
                "observed_point_count": len(points),
            }
            if child.attrib:
                level["attributes"] = dict(sorted(child.attrib.items()))
            levels.append(level)

    points = _parse_points(element)
    format_code, extra_format_codes = _first_and_extras(format_codes, _missing_cache_text_record())
    point_count, extra_point_counts = _first_and_extras(point_counts, _missing_cache_integer_record())
    value_kind = {
        "numCache": "number",
        "numLit": "number",
        "strCache": "string",
        "strLit": "string",
        "multiLvlStrCache": "multi_level_string",
    }[container_kind]

    result = {
        "cache_kind": container_kind,
        "storage_kind": "cache" if container_kind in CACHE_CONTAINER_KINDS else "literal",
        "value_kind": value_kind,
        "format_code": format_code,
        "extra_format_codes": extra_format_codes,
        "declared_point_count": point_count,
        "extra_declared_point_counts": extra_point_counts,
        "points": None if container_kind == "multiLvlStrCache" else points,
        "levels": levels if container_kind == "multiLvlStrCache" else None,
        "observed_point_count": None if container_kind == "multiLvlStrCache" else len(points),
        "observed_total_point_count": len(points) + sum(len(level["points"]) for level in levels),
        "truncated": False,
    }
    if element.attrib:
        result["attributes"] = dict(sorted(element.attrib.items()))
    return result


def _walk_binding_elements(element) -> Iterator[tuple[list[int], Any]]:
    """Yield outer value/reference containers and direct values in XML order."""

    recognized = REFERENCE_CONTAINER_KINDS | VALUE_CONTAINER_KINDS | {"v"}

    def walk(node, path: list[int], *, include_node: bool) -> Iterator[tuple[list[int], Any]]:
        name = local_name(node.tag)
        if include_node and name in recognized:
            yield path, node
            return
        for child_index, child in enumerate(node):
            yield from walk(child, [*path, child_index], include_node=True)

    yield from walk(element, [], include_node=True)


def _formula_records(element) -> list[str]:
    records: list[str] = []
    for descendant in element.iter():
        if local_name(descendant.tag) != "f":
            continue
        records.append(descendant.text or "")
    return records


def _value_store_records(element) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for descendant in element.iter():
        if local_name(descendant.tag) not in CACHE_CONTAINER_KINDS:
            continue
        records.append(parse_chart_cache(descendant))
    return records


def _assign_binding_caches(binding: dict[str, Any], caches: list[dict[str, Any]]) -> None:
    """Store one cache directly and reserve a list for exceptional multiplicity."""

    if len(caches) == 1:
        binding["cache"] = caches[0]
        binding["caches"] = []
    else:
        binding["cache"] = None
        binding["caches"] = caches


def parse_chart_source(element, *, sample_limit: int = DEFAULT_CACHE_SAMPLE_LIMIT) -> dict[str, Any]:
    """Parse one chart series source branch and derive its legacy sample.

    ``element`` is normally ``tx``, ``cat``, ``val``, ``xVal``, ``yVal``, or
    ``bubbleSize``. Reference bindings, literal containers, and direct ``v``
    children are kept in XML order. The returned ``cached_value_sample`` is
    derived exclusively from the lossless binding structure.
    """

    bindings: list[dict[str, Any]] = []
    for xml_path, binding_element in _walk_binding_elements(element):
        container_kind = local_name(binding_element.tag)
        binding: dict[str, Any] = {
            "ordinal": len(bindings),
            "xml_path": xml_path,
            "container_kind": "directValue" if container_kind == "v" else container_kind,
            "formulas": [],
            "cache": None,
            "caches": [],
            "direct_values": [],
        }
        if binding_element.attrib:
            binding["attributes"] = dict(sorted(binding_element.attrib.items()))
        if container_kind in REFERENCE_CONTAINER_KINDS:
            binding["formulas"] = _formula_records(binding_element)
            _assign_binding_caches(binding, _value_store_records(binding_element))
        elif container_kind in VALUE_CONTAINER_KINDS:
            cache = parse_chart_cache(binding_element)
            _assign_binding_caches(binding, [cache])
        else:
            binding["direct_values"] = [_cache_text_record(binding_element)]
        bindings.append(binding)

    formula_texts = [
        formula
        for binding in bindings
        for formula in binding.get("formulas", [])
    ]
    result = {
        "source_kind": local_name(element.tag),
        "bindings": bindings,
        "formulas": formula_texts,
    }
    if element.attrib:
        result["attributes"] = dict(sorted(element.attrib.items()))
    result["cached_value_sample"] = cached_value_sample(result, limit=sample_limit)
    return result


def _iter_point_texts(point: Mapping[str, Any]) -> Iterator[str]:
    records = [point.get("value"), *point.get("extra_values", [])]
    for record in records:
        if not isinstance(record, Mapping) or not record.get("present"):
            continue
        text = record.get("text")
        if text is not None:
            yield str(text)


def _iter_cached_texts(value: Any) -> Iterator[str]:
    if isinstance(value, Mapping):
        if "bindings" in value:
            for binding in value.get("bindings", []):
                yield from _iter_cached_texts(binding)
            return
        if "cache" in value or "caches" in value or "direct_values" in value:
            for record in value.get("direct_values", []):
                if isinstance(record, Mapping) and record.get("present") and record.get("text") is not None:
                    yield str(record["text"])
            cache = value.get("cache")
            if cache is not None:
                yield from _iter_cached_texts(cache)
            for cache_record in value.get("caches", []):
                yield from _iter_cached_texts(cache_record)
            return
        # Accept the first draft shape when callers hold an in-memory record
        # created before the shallow cache contract was finalized.
        if "value_stores" in value:
            for store_record in value.get("value_stores", []):
                yield from _iter_cached_texts(store_record)
            return
        if "store" in value:
            yield from _iter_cached_texts(value.get("store"))
            return
        if "points" in value or "levels" in value:
            for point in value.get("points") or []:
                if isinstance(point, Mapping):
                    yield from _iter_point_texts(point)
            for level in value.get("levels") or []:
                if not isinstance(level, Mapping):
                    continue
                for point in level.get("points", []):
                    if isinstance(point, Mapping):
                        yield from _iter_point_texts(point)
            return
        return

    if isinstance(value, Iterable) and not isinstance(value, (str, bytes, bytearray)):
        for item in value:
            yield from _iter_cached_texts(item)


def cached_value_sample(value: Any, *, limit: int | None = DEFAULT_CACHE_SAMPLE_LIMIT) -> list[str]:
    """Return a legacy-compatible cache sample derived from full records.

    Values follow XML order. Missing or empty ``v`` elements whose text is
    ``None`` are omitted, matching the previous inspector behavior. ``None``
    returns every cached value; the default returns the first 20.
    """

    if limit is not None and limit < 0:
        raise ValueError("limit must be non-negative or None")
    result: list[str] = []
    for text in _iter_cached_texts(value):
        if limit is not None and len(result) >= limit:
            break
        result.append(text)
    return result
