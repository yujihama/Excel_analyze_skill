from __future__ import annotations

from typing import Any

from .xmlutil import bool_attr, int_attr, local_name, namespace_uri


def _element_record(element) -> dict[str, Any]:
    return {
        "element": local_name(element.tag),
        "namespace": namespace_uri(element.tag),
        "attributes": dict(element.attrib),
        "text": (element.text or "").strip() or None,
    }


def parse_sheet_metadata(package, part: str) -> dict[str, Any]:
    root = package.parse_xml(part)
    metadata_types: list[dict[str, Any]] = []
    future_metadata: list[dict[str, Any]] = []
    cell_blocks: list[dict[str, Any]] = []
    value_blocks: list[dict[str, Any]] = []

    for child in root:
        name = local_name(child.tag)
        if name == "metadataTypes":
            for index, item in enumerate((node for node in child if local_name(node.tag) == "metadataType"), start=1):
                metadata_types.append(
                    {
                        "index": index,
                        "name": item.attrib.get("name"),
                        "min_supported_version": int_attr(item.attrib.get("minSupportedVersion")),
                        "copy": bool_attr(item.attrib.get("copy")),
                        "paste_all": bool_attr(item.attrib.get("pasteAll")),
                        "paste_values": bool_attr(item.attrib.get("pasteValues")),
                        "merge": bool_attr(item.attrib.get("merge")),
                        "split_first": bool_attr(item.attrib.get("splitFirst")),
                        "row_col_shift": bool_attr(item.attrib.get("rowColShift")),
                        "clear_formats": bool_attr(item.attrib.get("clearFormats")),
                        "clear_comments": bool_attr(item.attrib.get("clearComments")),
                        "assign": bool_attr(item.attrib.get("assign")),
                        "coerce": bool_attr(item.attrib.get("coerce")),
                        "cell_meta": bool_attr(item.attrib.get("cellMeta")),
                        "attributes": dict(item.attrib),
                    }
                )
        elif name == "futureMetadata":
            entries: list[dict[str, Any]] = []
            for block_index, block in enumerate((node for node in child if local_name(node.tag) == "bk"), start=0):
                elements: list[dict[str, Any]] = []
                dynamic: list[dict[str, Any]] = []
                for descendant in block.iter():
                    if descendant is block:
                        continue
                    record = _element_record(descendant)
                    if local_name(descendant.tag) == "dynamicArrayProperties":
                        record["f_dynamic"] = bool_attr(descendant.attrib.get("fDynamic"))
                        record["f_collapsed"] = bool_attr(descendant.attrib.get("fCollapsed"))
                        dynamic.append(record)
                    elements.append(record)
                entries.append(
                    {
                        "index": block_index,
                        "dynamic_array_properties": dynamic,
                        "elements": elements[:100],
                    }
                )
            future_metadata.append(
                {
                    "name": child.attrib.get("name"),
                    "count": int_attr(child.attrib.get("count")),
                    "entries": entries,
                    "attributes": dict(child.attrib),
                }
            )
        elif name in {"cellMetadata", "valueMetadata"}:
            target = cell_blocks if name == "cellMetadata" else value_blocks
            for block_index, block in enumerate((node for node in child if local_name(node.tag) == "bk"), start=1):
                records = []
                for record in block:
                    if local_name(record.tag) != "rc":
                        continue
                    type_index = int_attr(record.attrib.get("t"))
                    value_index = int_attr(record.attrib.get("v"))
                    type_record = (
                        metadata_types[type_index - 1]
                        if isinstance(type_index, int) and 1 <= type_index <= len(metadata_types)
                        else None
                    )
                    future = next(
                        (item for item in future_metadata if type_record and item.get("name") == type_record.get("name")),
                        None,
                    )
                    future_entry = None
                    if future and isinstance(value_index, int) and 0 <= value_index < len(future.get("entries", [])):
                        future_entry = future["entries"][value_index]
                    records.append(
                        {
                            "type_index": type_index,
                            "value_index": value_index,
                            "type": type_record,
                            "future_metadata": future_entry,
                            "attributes": dict(record.attrib),
                        }
                    )
                target.append({"index": block_index, "records": records, "attributes": dict(block.attrib)})

    return {
        "part": part,
        "metadata_types": metadata_types,
        "future_metadata": future_metadata,
        "cell_metadata": cell_blocks,
        "value_metadata": value_blocks,
        "dynamic_array_metadata_present": any(
            entry.get("dynamic_array_properties")
            for group in future_metadata
            for entry in group.get("entries", [])
        ),
    }


def resolve_metadata_index(metadata: dict[str, Any] | None, index: int | None, *, kind: str = "cell") -> dict[str, Any] | None:
    if not metadata or index is None or index <= 0:
        return None
    blocks = metadata.get("cell_metadata" if kind == "cell" else "value_metadata", [])
    if index > len(blocks):
        return {"state": "out_of_range", "index": index, "available_count": len(blocks), "index_base": "one_based"}
    return {"state": "resolved", "index": index, "index_base": "one_based", "block": blocks[index - 1]}
