from __future__ import annotations

import collections
from collections.abc import Callable
from typing import Any

from .models import Relationship
from .namespaces import relationship_kind
from .redaction import redact_connection_string, redact_external_target
from .xmlutil import attr_by_local_name, bool_attr, int_attr, local_name, safe_iterparse

Redactor = Callable[[str | None], tuple[str | None, bool]]


def parse_persons_part(package, part: str) -> dict[str, dict[str, Any]]:
    root = package.parse_xml(part)
    persons: dict[str, dict[str, Any]] = {}
    for element in root.iter():
        if local_name(element.tag) != "person":
            continue
        person_id = element.attrib.get("id") or element.attrib.get("personId")
        if not person_id:
            continue
        persons[person_id] = {
            "id": person_id,
            "display_name": element.attrib.get("displayName"),
            "user_id": element.attrib.get("userId"),
            "provider_id": element.attrib.get("providerId"),
            "attributes": dict(element.attrib),
            "part": part,
        }
    return persons


def load_persons(package, workbook_part: str) -> dict[str, dict[str, Any]]:
    persons: dict[str, dict[str, Any]] = {}
    candidate_rels = package.find_relationships(workbook_part, "persons")
    if not candidate_rels:
        candidate_rels = [
            rel for rel in package.all_relationships() if relationship_kind(rel.type) == "persons"
        ]
    for relationship in candidate_rels:
        if relationship.resolved_target and package.has_part(relationship.resolved_target):
            persons.update(parse_persons_part(package, relationship.resolved_target))
    return persons


def parse_threaded_comments(
    package,
    sheet_part: str,
    persons: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    comments: list[dict[str, Any]] = []
    for relationship in package.find_relationships(sheet_part, "threaded_comments"):
        part = relationship.resolved_target
        if not part or not package.has_part(part):
            continue
        root = package.parse_xml(part)
        for element in root.iter():
            if local_name(element.tag) not in {"threadedComment", "ThreadedComment"}:
                continue
            person_id = element.attrib.get("personId")
            text_element = next((child for child in element if local_name(child.tag) == "text"), None)
            text = "".join(text_element.itertext()) if text_element is not None else (element.text or "")
            comments.append(
                {
                    "ref": element.attrib.get("ref"),
                    "id": element.attrib.get("id"),
                    "parent_id": element.attrib.get("parentId"),
                    "person_id": person_id,
                    "person": persons.get(person_id),
                    "created_at": element.attrib.get("dT"),
                    "done": bool_attr(element.attrib.get("done")),
                    "text": text,
                    "attributes": dict(element.attrib),
                    "part": part,
                }
            )
    return comments


def parse_sparkline_group(element) -> dict[str, Any]:
    formulas = [
        child.text or ""
        for child in element.iter()
        if local_name(child.tag) == "f"
    ]
    locations = [
        child.text or ""
        for child in element.iter()
        if local_name(child.tag) == "sqref"
    ]
    sparklines: list[dict[str, Any]] = []
    for child in element.iter():
        if local_name(child.tag) != "sparkline":
            continue
        source = next((item.text or "" for item in child if local_name(item.tag) == "f"), None)
        location = next((item.text or "" for item in child if local_name(item.tag) == "sqref"), None)
        sparklines.append({"source": source, "location": location})
    return {
        "attributes": dict(element.attrib),
        "type": element.attrib.get("type", "line"),
        "display_empty_cells_as": element.attrib.get("displayEmptyCellsAs"),
        "formulas": formulas,
        "locations": locations,
        "sparklines": sparklines,
    }


def _pivot_record_summary(package, part: str, max_samples: int = 20) -> dict[str, Any]:
    declared_count: int | None = None
    record_count = 0
    type_counts: collections.Counter[str] = collections.Counter()
    samples: list[list[dict[str, Any]]] = []
    with package.open_part(part) as stream:
        for event, element in safe_iterparse(stream, events=("start", "end"), part=part):
            name = local_name(element.tag)
            if event == "start" and declared_count is None:
                declared_count = int_attr(element.attrib.get("count"))
            if event == "end" and name == "r":
                record_count += 1
                values: list[dict[str, Any]] = []
                for child in element:
                    item_type = local_name(child.tag)
                    type_counts[item_type] += 1
                    values.append(
                        {
                            "type": item_type,
                            "value": child.attrib.get("v") if child.attrib else child.text,
                            "attributes": dict(child.attrib),
                        }
                    )
                if len(samples) < max_samples:
                    samples.append(values)
                element.clear()
    return {
        "part": part,
        "declared_count": declared_count,
        "observed_count": record_count,
        "record_count": record_count,
        "value_type_counts": dict(type_counts),
        "samples": samples,
        "samples_truncated": record_count > len(samples),
    }


def parse_pivot_cache_definition(
    package,
    part: str,
    *,
    redact: bool = True,
) -> dict[str, Any]:
    root = package.parse_xml(part)
    rels = package.relationships(part)
    rel_map = {rel.id: rel for rel in rels}
    cache_source: dict[str, Any] | None = None
    worksheet_source: dict[str, Any] | None = None
    cache_fields: list[dict[str, Any]] = []
    for child in root:
        name = local_name(child.tag)
        if name == "cacheSource":
            cache_source = dict(child.attrib)
            source = next((item for item in child if local_name(item.tag) == "worksheetSource"), None)
            if source is not None:
                rel_id = attr_by_local_name(source, "id")
                relationship = rel_map.get(rel_id)
                external_target = None
                external_target_redacted = False
                if relationship and relationship.external:
                    external_target = relationship.target
                    if redact:
                        external_target, external_target_redacted = redact_external_target(external_target)
                worksheet_source = {
                    "sheet": source.attrib.get("sheet"),
                    "ref": source.attrib.get("ref"),
                    "name": source.attrib.get("name"),
                    "relationship_id": rel_id,
                    "external_target": external_target,
                    "external_target_redacted": external_target_redacted,
                    "attributes": dict(source.attrib),
                }
        elif name == "cacheFields":
            for field in child:
                if local_name(field.tag) != "cacheField":
                    continue
                shared_items = next((item for item in field if local_name(item.tag) == "sharedItems"), None)
                shared_summary = None
                if shared_items is not None:
                    item_types = collections.Counter(local_name(item.tag) for item in shared_items)
                    shared_summary = {
                        "attributes": dict(shared_items.attrib),
                        "item_count": len(list(shared_items)),
                        "item_type_counts": dict(item_types),
                        "sample": [
                            {"type": local_name(item.tag), "attributes": dict(item.attrib), "text": item.text}
                            for item in list(shared_items)[:20]
                        ],
                    }
                cache_fields.append(
                    {
                        "name": field.attrib.get("name"),
                        "caption": field.attrib.get("caption"),
                        "num_fmt_id": int_attr(field.attrib.get("numFmtId")),
                        "database_field": bool_attr(field.attrib.get("databaseField"), True),
                        "formula": field.attrib.get("formula"),
                        "shared_items": shared_summary,
                        "attributes": dict(field.attrib),
                    }
                )
    records_rel = next((rel for rel in rels if relationship_kind(rel.type) == "pivot_cache_records"), None)
    records = None
    if records_rel and records_rel.resolved_target and package.has_part(records_rel.resolved_target):
        records = _pivot_record_summary(package, records_rel.resolved_target)
    relationship_records: list[dict[str, Any]] = []
    for relationship in rels:
        target = relationship.target
        target_redacted = False
        if redact and relationship.external:
            target, target_redacted = redact_external_target(target)
        relationship_records.append(
            {
                "id": relationship.id,
                "kind": relationship_kind(relationship.type),
                "type": relationship.type,
                "target": target,
                "target_redacted": target_redacted,
                "resolved_target": relationship.resolved_target,
                "external": relationship.external,
            }
        )
    return {
        "part": part,
        "attributes": dict(root.attrib),
        "record_count": int_attr(root.attrib.get("recordCount")),
        "refresh_on_load": bool_attr(root.attrib.get("refreshOnLoad")),
        "enable_refresh": bool_attr(root.attrib.get("enableRefresh"), True),
        "save_data": bool_attr(root.attrib.get("saveData"), True),
        "refreshed_by": root.attrib.get("refreshedBy"),
        "refreshed_date": root.attrib.get("refreshedDate"),
        "cache_source": cache_source,
        "worksheet_source": worksheet_source,
        "cache_fields": cache_fields,
        "records": records,
        "relationships": relationship_records,
    }


def parse_pivot_table(package, part: str, rel_id: str | None = None) -> dict[str, Any]:
    root = package.parse_xml(part)
    result: dict[str, Any] = {
        "relationship_id": rel_id,
        "part": part,
        "name": root.attrib.get("name"),
        "cache_id": root.attrib.get("cacheId"),
        "data_caption": root.attrib.get("dataCaption"),
        "attributes": dict(root.attrib),
        "location": None,
        "pivot_fields": [],
        "row_fields": [],
        "column_fields": [],
        "page_fields": [],
        "data_fields": [],
    }
    for child in root:
        name = local_name(child.tag)
        if name == "location":
            result["location"] = dict(child.attrib)
        elif name == "pivotFields":
            for index, field in enumerate(item for item in child if local_name(item.tag) == "pivotField"):
                item_types = collections.Counter(
                    item.attrib.get("t", "data")
                    for item in field.iter()
                    if local_name(item.tag) == "item"
                )
                result["pivot_fields"].append(
                    {
                        "index": index,
                        "name": field.attrib.get("name"),
                        "axis": field.attrib.get("axis"),
                        "data_field": bool_attr(field.attrib.get("dataField")),
                        "show_all": bool_attr(field.attrib.get("showAll"), True),
                        "item_type_counts": dict(item_types),
                        "attributes": dict(field.attrib),
                    }
                )
        elif name in {"rowFields", "colFields"}:
            target = "row_fields" if name == "rowFields" else "column_fields"
            result[target] = [
                {"index": int_attr(item.attrib.get("x")), "attributes": dict(item.attrib)}
                for item in child
                if local_name(item.tag) == "field"
            ]
        elif name == "pageFields":
            result["page_fields"] = [dict(item.attrib) for item in child if local_name(item.tag) == "pageField"]
        elif name == "dataFields":
            result["data_fields"] = [
                {
                    "name": item.attrib.get("name"),
                    "field_index": int_attr(item.attrib.get("fld")),
                    "subtotal": item.attrib.get("subtotal"),
                    "num_fmt_id": int_attr(item.attrib.get("numFmtId")),
                    "attributes": dict(item.attrib),
                }
                for item in child
                if local_name(item.tag) == "dataField"
            ]
    return result


def parse_connections(package, part: str, *, redact: bool = True) -> list[dict[str, Any]]:
    root = package.parse_xml(part)
    connections: list[dict[str, Any]] = []
    for element in root:
        if local_name(element.tag) != "connection":
            continue
        record: dict[str, Any] = {
            "id": element.attrib.get("id"),
            "name": element.attrib.get("name"),
            "description": element.attrib.get("description"),
            "type": element.attrib.get("type"),
            "refresh_on_load": bool_attr(element.attrib.get("refreshOnLoad")),
            "background": bool_attr(element.attrib.get("background")),
            "save_password": bool_attr(element.attrib.get("savePassword")),
            "attributes": dict(element.attrib),
            "part": part,
            "properties": {},
        }
        for child in element:
            name = local_name(child.tag)
            properties = dict(child.attrib)
            if name == "dbPr":
                connection_value = properties.get("connection")
                command_value = properties.get("command")
                if redact:
                    connection_value, connection_redacted = redact_connection_string(connection_value)
                    command_value, command_redacted = redact_connection_string(command_value)
                else:
                    connection_redacted = command_redacted = False
                properties["connection"] = connection_value
                properties["connection_redacted"] = connection_redacted
                properties["command"] = command_value
                properties["command_redacted"] = command_redacted
            elif name == "webPr" and properties.get("url"):
                if redact:
                    url, changed = redact_external_target(properties["url"])
                    properties["url"] = url
                    properties["url_redacted"] = changed
            if name == "parameters":
                properties["parameters"] = [dict(item.attrib) for item in child]
            record["properties"][name] = properties
        connections.append(record)
    return connections


def parse_query_table(package, part: str, rel_id: str | None = None) -> dict[str, Any]:
    root = package.parse_xml(part)
    fields: list[dict[str, Any]] = []
    refresh: dict[str, Any] | None = None
    for child in root:
        name = local_name(child.tag)
        if name == "queryTableRefresh":
            refresh = dict(child.attrib)
            for descendant in child:
                if local_name(descendant.tag) == "queryTableFields":
                    fields = [
                        {
                            "id": item.attrib.get("id"),
                            "name": item.attrib.get("name"),
                            "table_column_id": item.attrib.get("tableColumnId"),
                            "data_bound": bool_attr(item.attrib.get("dataBound"), True),
                            "attributes": dict(item.attrib),
                        }
                        for item in descendant
                        if local_name(item.tag) == "queryTableField"
                    ]
    return {
        "relationship_id": rel_id,
        "part": part,
        "name": root.attrib.get("name"),
        "connection_id": root.attrib.get("connectionId"),
        "refresh_on_load": bool_attr(root.attrib.get("refreshOnLoad")),
        "background_refresh": bool_attr(root.attrib.get("backgroundRefresh"), True),
        "attributes": dict(root.attrib),
        "refresh": refresh,
        "fields": fields,
    }


def parse_external_link(
    package,
    relationship: Relationship,
    *,
    redact: bool = True,
    max_cached_cells: int = 100,
) -> dict[str, Any]:
    part = relationship.resolved_target
    if not part or not package.has_part(part):
        return {
            "relationship_id": relationship.id,
            "part": part,
            "missing": True,
        }
    root = package.parse_xml(part)
    rel_map = {rel.id: rel for rel in package.relationships(part)}
    link_kind = next((local_name(item.tag) for item in root if local_name(item.tag) in {"externalBook", "ddeLink", "oleLink"}), "unknown")
    sheet_names: list[str] = []
    defined_names: list[dict[str, Any]] = []
    cached_sheets: list[dict[str, Any]] = []
    external_target = None
    external_target_redacted = False
    for child in root.iter():
        name = local_name(child.tag)
        if name == "externalBook":
            rel_id = attr_by_local_name(child, "id")
            rel = rel_map.get(rel_id)
            if rel:
                external_target = rel.target if rel.external else rel.resolved_target
                if redact and rel.external:
                    external_target, external_target_redacted = redact_external_target(external_target)
        elif name == "sheetName" and child.attrib.get("val") is not None:
            sheet_names.append(child.attrib["val"])
        elif name == "definedName":
            defined_names.append(
                {
                    "name": child.attrib.get("name"),
                    "refers_to": child.attrib.get("refersTo"),
                    "sheet_id": int_attr(child.attrib.get("sheetId")),
                    "attributes": dict(child.attrib),
                }
            )
        elif name == "sheetData":
            cells: list[dict[str, Any]] = []
            row_count = 0
            cell_count = 0
            for row in child:
                if local_name(row.tag) != "row":
                    continue
                row_count += 1
                for cell in row:
                    if local_name(cell.tag) != "cell":
                        continue
                    cell_count += 1
                    if len(cells) < max_cached_cells:
                        value = next((item.attrib.get("v") for item in cell if local_name(item.tag) in {"v", "val"}), None)
                        cells.append({"ref": cell.attrib.get("r"), "type": cell.attrib.get("t"), "value": value})
            cached_sheets.append(
                {
                    "sheet_id": int_attr(child.attrib.get("sheetId")),
                    "refresh_error": bool_attr(child.attrib.get("refreshError")),
                    "row_count": row_count,
                    "cell_count": cell_count,
                    "cached_cell_sample": cells,
                    "sample_truncated": cell_count > len(cells),
                }
            )
    return {
        "relationship_id": relationship.id,
        "part": part,
        "kind": link_kind,
        "external_target": external_target,
        "external_target_redacted": external_target_redacted,
        "sheet_names": sheet_names,
        "defined_names": defined_names,
        "cached_sheets": cached_sheets,
    }


def parse_named_extension_part(package, relationship: Relationship, *, kind: str) -> dict[str, Any]:
    part = relationship.resolved_target
    result: dict[str, Any] = {
        "relationship_id": relationship.id,
        "kind": kind,
        "part": part,
        "external": relationship.external,
    }
    if not part or relationship.external or not package.has_part(part):
        return result
    root = package.parse_xml(part)
    items: list[dict[str, Any]] = []
    target_names = {"slicer", "slicerCache", "timeline", "timelineCache", "pivotTable"}
    for element in root.iter():
        name = local_name(element.tag)
        if name in target_names:
            items.append(
                {
                    "element": name,
                    "name": element.attrib.get("name") or element.attrib.get("caption"),
                    "attributes": dict(element.attrib),
                    "text": (element.text or "").strip() or None,
                }
            )
    result.update({"root": local_name(root.tag), "attributes": dict(root.attrib), "items": items})
    return result


def power_query_inventory(parts: list[dict[str, Any]], connections: list[dict[str, Any]]) -> dict[str, Any]:
    candidates: list[dict[str, Any]] = []
    markers = ("datamashup", "/customdata/", "/model/", "query", "mashup")
    for part in parts:
        name = (part.get("part") or part.get("uri") or "").lower()
        content_type = (part.get("content_type") or "").lower()
        if any(marker in name or marker in content_type for marker in markers):
            candidates.append(part)
    connection_candidates = [
        connection
        for connection in connections
        if any(
            marker in str(connection.get(key, "")).lower()
            for marker in ("query", "power query", "mashup")
            for key in ("name", "description")
        )
        or connection.get("properties", {}).get("extLst")
    ]
    return {
        "state": "inventory_only" if candidates or connection_candidates else "not_present",
        "candidate_parts": candidates,
        "candidate_connections": connection_candidates,
    }
