"""Pure, bounded projections of text already present in DrawingML XML elements.

This module performs no package, filesystem, network, image, OCR, or executable
object access. Relationship and part resolution remain the inspector's job.
"""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import dataclass
from typing import Any
from xml.etree.ElementTree import Element

from .xmlutil import attr_by_local_name, bool_attr, int_attr, local_name, namespace_uri

__all__ = [
    "DrawingTextLimits",
    "collect_shape_text_objects",
    "parse_diagram_data",
    "parse_drawing_text_body",
]


_DRAWING_OBJECT_NAMES = {"contentPart", "cxnSp", "graphicFrame", "grpSp", "pic", "sp"}
_DRAWING_ANCHOR_NAMES = {"absoluteAnchor", "oneCellAnchor", "twoCellAnchor"}
_DIAGRAM_NAMESPACE_SUFFIX = "/diagram"


@dataclass(frozen=True, slots=True)
class DrawingTextLimits:
    """Deterministic output limits for DrawingML and SmartArt text projection."""

    max_records: int = 10_000
    max_characters: int = 2_000_000
    max_group_depth: int = 64

    def __post_init__(self) -> None:
        for name in ("max_records", "max_characters", "max_group_depth"):
            if getattr(self, name) < 0:
                raise ValueError(f"{name} must be non-negative")


@dataclass(slots=True)
class _Budget:
    max_records: int
    max_characters: int
    records_used: int = 0
    characters_used: int = 0
    records_truncated: bool = False
    characters_truncated: bool = False

    @classmethod
    def from_limits(cls, limits: DrawingTextLimits) -> _Budget:
        return cls(max_records=limits.max_records, max_characters=limits.max_characters)

    def take_record(self) -> bool:
        if self.records_used >= self.max_records:
            self.records_truncated = True
            return False
        self.records_used += 1
        return True

    def take_text(self, value: str) -> tuple[str, bool]:
        if not value:
            return "", False
        remaining = self.max_characters - self.characters_used
        if remaining <= 0:
            self.characters_truncated = True
            return "", True
        accepted = value[:remaining]
        self.characters_used += len(accepted)
        truncated = len(accepted) != len(value)
        if truncated:
            self.characters_truncated = True
        return accepted, truncated

    def truncation(self, *, depth: bool = False) -> dict[str, bool]:
        return {
            "records": self.records_truncated,
            "characters": self.characters_truncated,
            "depth": depth,
        }


def _sorted_attributes(
    element: Element | None,
    budget: _Budget,
    *,
    exclude: frozenset[str] = frozenset(),
) -> dict[str, str]:
    if element is None:
        return {}
    projected: dict[str, str] = {}
    for key in sorted(element.attrib):
        if local_name(key) in exclude:
            continue
        projected_key, key_truncated = budget.take_text(key)
        if not projected_key:
            break
        projected_value, _ = budget.take_text(element.attrib[key])
        projected[projected_key] = projected_value
        if key_truncated:
            break
    return projected


def _property_projection(element: Element | None, budget: _Budget) -> dict[str, Any] | None:
    if element is None:
        return None
    if not budget.take_record():
        return None
    attributes = _sorted_attributes(element, budget)
    children: list[dict[str, Any]] = []
    for child in element:
        if not budget.take_record():
            break
        name, truncated = budget.take_text(local_name(child.tag))
        if not name:
            break
        children.append(
            {
                "name": name,
                "attributes": _sorted_attributes(child, budget),
            }
        )
        if truncated:
            break
    return {
        "attributes": attributes,
        "children": children,
    }


def _bounded_attribute(element: Element | None, name: str, budget: _Budget) -> str | None:
    if element is None or name not in element.attrib:
        return None
    value, _ = budget.take_text(element.attrib[name])
    return value


def _direct_child(element: Element, name: str) -> Element | None:
    return next((child for child in element if local_name(child.tag) == name), None)


def _direct_text(element: Element) -> str:
    return "".join((child.text or "") for child in element if local_name(child.tag) == "t")


def _parse_text_run(element: Element, kind: str, budget: _Budget) -> dict[str, Any]:
    raw_text = _direct_text(element)
    text, truncated = budget.take_text(raw_text)
    properties = _property_projection(_direct_child(element, "rPr"), budget)
    record: dict[str, Any] = {
        "kind": kind,
        "text": text,
        "properties": properties,
    }
    if kind == "field":
        record["field_id"] = _bounded_attribute(element, "id", budget)
        record["field_type"] = _bounded_attribute(element, "type", budget)
    if truncated:
        record["truncated"] = True
    return record


def _parse_text_body(element: Element, budget: _Budget) -> dict[str, Any]:
    start_records = budget.records_used
    start_characters = budget.characters_used
    records_were_truncated = budget.records_truncated
    characters_were_truncated = budget.characters_truncated
    body_properties = _property_projection(_direct_child(element, "bodyPr"), budget)
    list_style = _property_projection(_direct_child(element, "lstStyle"), budget)
    paragraphs: list[dict[str, Any]] = []

    for paragraph_index, paragraph in enumerate(
        child for child in element if local_name(child.tag) == "p"
    ):
        if not budget.take_record():
            break
        runs: list[dict[str, Any]] = []
        paragraph_parts: list[str] = []
        paragraph_truncated = False
        for child in paragraph:
            child_name = local_name(child.tag)
            if child_name in {"r", "fld"}:
                if not budget.take_record():
                    paragraph_truncated = True
                    break
                run = _parse_text_run(child, "field" if child_name == "fld" else "run", budget)
                runs.append(run)
                paragraph_parts.append(run["text"])
                paragraph_truncated = paragraph_truncated or bool(run.get("truncated"))
            elif child_name in {"br", "tab"}:
                if not budget.take_record():
                    paragraph_truncated = True
                    break
                visible = "\n" if child_name == "br" else "\t"
                text, truncated = budget.take_text(visible)
                run = {
                    "kind": "break" if child_name == "br" else "tab",
                    "text": text,
                    "properties": _property_projection(_direct_child(child, "rPr"), budget),
                }
                if truncated:
                    run["truncated"] = True
                runs.append(run)
                paragraph_parts.append(text)
                paragraph_truncated = paragraph_truncated or truncated
            elif child_name == "t":
                if not budget.take_record():
                    paragraph_truncated = True
                    break
                text, truncated = budget.take_text(child.text or "")
                run = {"kind": "text", "text": text, "properties": None}
                if truncated:
                    run["truncated"] = True
                runs.append(run)
                paragraph_parts.append(text)
                paragraph_truncated = paragraph_truncated or truncated

        paragraph_record: dict[str, Any] = {
            "index": paragraph_index,
            "plain_text": "".join(paragraph_parts),
            "properties": _property_projection(_direct_child(paragraph, "pPr"), budget),
            "runs": runs,
            "end_properties": _property_projection(_direct_child(paragraph, "endParaRPr"), budget),
        }
        if paragraph_truncated:
            paragraph_record["truncated"] = True
        paragraphs.append(paragraph_record)
        if budget.records_truncated or budget.characters_truncated:
            break

    return {
        "plain_text": "\n".join(paragraph["plain_text"] for paragraph in paragraphs),
        "body_properties": body_properties,
        "list_style": list_style,
        "paragraphs": paragraphs,
        "truncated": {
            "records": budget.records_truncated and not records_were_truncated,
            "characters": budget.characters_truncated and not characters_were_truncated,
        },
        "statistics": {
            "paragraph_count": len(paragraphs),
            "run_count": sum(len(paragraph["runs"]) for paragraph in paragraphs),
            "record_count": budget.records_used - start_records,
            "character_count": budget.characters_used - start_characters,
        },
    }


def parse_drawing_text_body(
    element: Element,
    *,
    limits: DrawingTextLimits | None = None,
) -> dict[str, Any]:
    """Parse one DrawingML ``txBody`` or diagram ``t`` without evaluating fields."""

    active_limits = limits or DrawingTextLimits()
    return _parse_text_body(element, _Budget.from_limits(active_limits))


def _iter_without_nested_objects(element: Element) -> Iterator[Element]:
    stack = list(reversed(list(element)))
    while stack:
        descendant = stack.pop()
        yield descendant
        if local_name(descendant.tag) not in _DRAWING_OBJECT_NAMES:
            stack.extend(reversed(list(descendant)))


def _find_without_nested_objects(element: Element, name: str) -> Element | None:
    return next(
        (descendant for descendant in _iter_without_nested_objects(element) if local_name(descendant.tag) == name),
        None,
    )


def _diagram_element(element: Element, name: str) -> bool:
    if local_name(element.tag) != name:
        return False
    namespace = namespace_uri(element.tag)
    return namespace is None or namespace.endswith(_DIAGRAM_NAMESPACE_SUFFIX)


def _object_metadata(element: Element, budget: _Budget) -> dict[str, Any]:
    non_visual = _find_without_nested_objects(element, "cNvPr")
    non_visual_shape = _find_without_nested_objects(element, "cNvSpPr")
    return {
        "object_type": local_name(element.tag),
        "object_id": int_attr(non_visual.attrib.get("id")) if non_visual is not None else None,
        "name": _bounded_attribute(non_visual, "name", budget),
        "description": _bounded_attribute(non_visual, "descr", budget),
        "title": _bounded_attribute(non_visual, "title", budget),
        "hidden": bool_attr(non_visual.attrib.get("hidden")) if non_visual is not None else False,
        "is_text_box": bool_attr(non_visual_shape.attrib.get("txBox")) if non_visual_shape is not None else False,
    }


def _smartart_reference(
    element: Element,
    object_path: tuple[int, ...],
    budget: _Budget,
    *,
    include_raw_relationship_ids: bool,
) -> tuple[dict[str, Any] | None, dict[str, str | None] | None]:
    relationship_ids = next(
        (
            descendant
            for descendant in _iter_without_nested_objects(element)
            if _diagram_element(descendant, "relIds")
        ),
        None,
    )
    if relationship_ids is None:
        return None, None
    raw_references = {
        "data": attr_by_local_name(relationship_ids, "dm"),
        "layout": attr_by_local_name(relationship_ids, "lo"),
        "quick_style": attr_by_local_name(relationship_ids, "qs"),
        "colors": attr_by_local_name(relationship_ids, "cs"),
    }
    if not any(raw_references.values()):
        return None, None
    if not budget.take_record():
        return None, raw_references
    projected_references = {
        role: budget.take_text(value)[0] if value is not None else None
        for role, value in raw_references.items()
    }
    record = {
        "object_path": list(object_path),
        "relationship_ids": projected_references,
    }
    if include_raw_relationship_ids:
        record["_raw_relationship_ids"] = raw_references
    return record, raw_references


def _seed_objects(root: Element) -> list[tuple[Element, tuple[int, ...], int]]:
    root_name = local_name(root.tag)
    if root_name in _DRAWING_OBJECT_NAMES:
        return [(root, (0,), 0)]
    if root_name in _DRAWING_ANCHOR_NAMES:
        children = [child for child in root if local_name(child.tag) in _DRAWING_OBJECT_NAMES]
        return [(child, (index,), 0) for index, child in enumerate(children)]
    children = [child for child in root if local_name(child.tag) in _DRAWING_OBJECT_NAMES]
    return [(child, (index,), 0) for index, child in enumerate(children)]


def collect_shape_text_objects(
    root: Element,
    *,
    limits: DrawingTextLimits | None = None,
    include_raw_relationship_ids: bool = False,
) -> dict[str, Any]:
    """Collect non-duplicated shape text and SmartArt relationship IDs in document order.

    ``root`` may be one DrawingML object or one spreadsheet-drawing anchor. Group
    children are traversed iteratively; image bytes and other external content are
    never opened.
    """

    active_limits = limits or DrawingTextLimits()
    budget = _Budget.from_limits(active_limits)
    objects: list[dict[str, Any]] = []
    smartart_references: list[dict[str, Any]] = []
    seen_elements: set[int] = set()
    seen_smartart: set[tuple[Any, ...]] = set()
    visited_object_count = 0
    depth_truncated = False
    smartart_reference_truncated = False
    stack = list(reversed(_seed_objects(root)))

    while stack:
        element, object_path, depth = stack.pop()
        identity = id(element)
        if identity in seen_elements:
            continue
        seen_elements.add(identity)
        if not budget.take_record():
            break
        visited_object_count += 1

        text_body = _direct_child(element, "txBody")
        if text_body is not None:
            if budget.take_record():
                record = {
                    "object_path": list(object_path),
                    **_object_metadata(element, budget),
                    "text": _parse_text_body(text_body, budget),
                }
                objects.append(record)

        smartart, raw_relationships = _smartart_reference(
            element,
            object_path,
            budget,
            include_raw_relationship_ids=include_raw_relationship_ids,
        )
        if smartart is None and raw_relationships is not None:
            smartart_reference_truncated = True
        if smartart is not None:
            relationships = raw_relationships or smartart["relationship_ids"]
            key = (
                object_path,
                relationships["data"],
                relationships["layout"],
                relationships["quick_style"],
                relationships["colors"],
            )
            if key not in seen_smartart:
                seen_smartart.add(key)
                smartart_references.append(smartart)

        if local_name(element.tag) == "grpSp":
            children = [child for child in element if local_name(child.tag) in _DRAWING_OBJECT_NAMES]
            if children and depth >= active_limits.max_group_depth:
                depth_truncated = True
            else:
                entries = [
                    (child, (*object_path, index), depth + 1)
                    for index, child in enumerate(children)
                ]
                stack.extend(reversed(entries))

        if budget.records_truncated:
            break

    return {
        "objects": objects,
        "smartart_references": smartart_references,
        "statistics": {
            "visited_object_count": visited_object_count,
            "text_object_count": len(objects),
            "smartart_reference_count": len(smartart_references),
            "smartart_reference_truncated": smartart_reference_truncated,
            "record_count": budget.records_used,
            "character_count": budget.characters_used,
        },
        "truncated": budget.truncation(depth=depth_truncated),
    }


def _find_diagram_data_model(root: Element) -> Element | None:
    if _diagram_element(root, "dataModel"):
        return root
    return next((element for element in root.iter() if _diagram_element(element, "dataModel")), None)


def parse_diagram_data(
    root: Element,
    *,
    limits: DrawingTextLimits | None = None,
) -> dict[str, Any]:
    """Project text-bearing SmartArt points from an already parsed diagram data part."""

    active_limits = limits or DrawingTextLimits()
    budget = _Budget.from_limits(active_limits)
    data_model = _find_diagram_data_model(root)
    if data_model is None:
        return {
            "state": "not_diagram_data",
            "text_points": [],
            "statistics": {"point_count": 0, "text_point_count": 0, "record_count": 0, "character_count": 0},
            "truncated": budget.truncation(),
        }

    point_list = next((child for child in data_model if _diagram_element(child, "ptLst")), None)
    text_points: list[dict[str, Any]] = []
    point_count = 0
    point_elements = () if point_list is None else (child for child in point_list if _diagram_element(child, "pt"))
    for source_order, point in enumerate(point_elements):
        point_count += 1
        if not budget.take_record():
            break
        text_body = next((child for child in point if _diagram_element(child, "t")), None)
        if text_body is None:
            continue
        text = _parse_text_body(text_body, budget)
        if text["plain_text"]:
            property_set = next((child for child in point if _diagram_element(child, "prSet")), None)
            text_points.append(
                {
                    "source_order": source_order,
                    "model_id": _bounded_attribute(point, "modelId", budget),
                    "point_type": _bounded_attribute(point, "type", budget),
                    "connection_id": _bounded_attribute(point, "cxnId", budget),
                    "attributes": _sorted_attributes(
                        point,
                        budget,
                        exclude=frozenset({"modelId", "type", "cxnId"}),
                    ),
                    "property_set": _property_projection(property_set, budget),
                    "text": text,
                    "visibility": "layout_dependent",
                }
            )
        if budget.records_truncated or budget.characters_truncated:
            break

    return {
        "state": "parsed",
        "display_order": "layout_dependent",
        "text_points": text_points,
        "statistics": {
            "point_count": point_count,
            "point_count_complete": not (budget.records_truncated or budget.characters_truncated),
            "text_point_count": len(text_points),
            "record_count": budget.records_used,
            "character_count": budget.characters_used,
        },
        "truncated": budget.truncation(),
    }
