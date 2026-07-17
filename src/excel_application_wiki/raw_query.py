from __future__ import annotations

from pathlib import Path
from typing import Any
from xml.etree.ElementTree import tostring

from .exceptions import ResourceLimitError, UnsupportedFormatError
from .models import Diagnostic, PackageLimits
from .package import OOXMLPackage
from .xmlutil import all_text, local_name, namespace_uri, safe_iterparse


def query_xml_part(
    workbook: str | Path,
    part: str,
    *,
    local_name_filter: str | None = None,
    namespace_filter: str | None = None,
    max_results: int = 20,
    include_xml: bool = False,
    max_text_chars: int = 2_000,
    max_xml_chars: int = 20_000,
    limits: PackageLimits | None = None,
) -> dict[str, Any]:
    """Safely inspect selected elements from one XML part.

    This intentionally avoids general-purpose XPath, XSLT, extension
    functions, or network access. Matching is by namespace URI and/or local
    element name, which is stable even when prefix names vary between files.
    Elements are streamed and detached from their parents after use, so a
    query over a large worksheet does not require loading the complete part.
    """

    if max_results < 1 or max_results > 10_000:
        raise ResourceLimitError(
            "max_results must be between 1 and 10000.",
            details={"max_results": max_results},
        )
    if max_text_chars < 0 or max_xml_chars < 0:
        raise ResourceLimitError("Text and XML limits must not be negative.")
    if include_xml and not (local_name_filter or namespace_filter):
        raise ResourceLimitError(
            "include_xml requires a local-name or namespace filter to avoid serializing an entire part."
        )

    diagnostics: list[Diagnostic] = []
    with OOXMLPackage(workbook, limits=limits, diagnostics=diagnostics) as package:
        part_uri = package.to_part_uri(part)
        content_type = package.content_type(part_uri) or ""
        if not (
            part_uri.lower().endswith((".xml", ".rels"))
            or content_type.endswith("+xml")
            or content_type in {"application/xml", "text/xml"}
        ):
            raise UnsupportedFormatError(
                f"Part is not declared as XML: {part_uri}",
                details={"part": part_uri, "content_type": content_type},
            )

        matches: list[dict[str, Any]] = []
        total_matches = 0
        root_summary: dict[str, Any] | None = None
        element_stack: list[Any] = []
        capture_depths: set[int] = set()

        def is_match(element) -> bool:
            if local_name_filter and local_name(element.tag) != local_name_filter:
                return False
            if namespace_filter and namespace_uri(element.tag) != namespace_filter:
                return False
            return True

        with package.open_part(part_uri) as stream:
            for event, element in safe_iterparse(stream, events=("start", "end"), part=part_uri):
                if event == "start":
                    element_stack.append(element)
                    depth = len(element_stack) - 1
                    if root_summary is None:
                        root_summary = {
                            "tag": element.tag,
                            "local_name": local_name(element.tag),
                            "namespace": namespace_uri(element.tag),
                            "attributes": dict(element.attrib),
                        }
                    if local_name_filter or namespace_filter:
                        if is_match(element):
                            total_matches += 1
                            if len(matches) + len(capture_depths) < max_results:
                                capture_depths.add(depth)
                    continue

                depth = len(element_stack) - 1
                capture_this = depth in capture_depths
                inside_captured_ancestor = any(capture_depth < depth for capture_depth in capture_depths)

                if capture_this:
                    text = all_text(element)
                    record: dict[str, Any] = {
                        "index": total_matches - len(capture_depths),
                        "tag": element.tag,
                        "local_name": local_name(element.tag),
                        "namespace": namespace_uri(element.tag),
                        "attributes": dict(element.attrib),
                        "text": text[:max_text_chars],
                        "text_truncated": len(text) > max_text_chars,
                        "child_count": len(list(element)),
                    }
                    if include_xml:
                        serialized = tostring(element, encoding="unicode")
                        record["xml"] = serialized[:max_xml_chars]
                        record["xml_truncated"] = len(serialized) > max_xml_chars
                    matches.append(record)
                    capture_depths.remove(depth)
                    inside_captured_ancestor = any(
                        capture_depth < depth for capture_depth in capture_depths
                    )

                # A descendant required by an active captured ancestor must be
                # kept until that ancestor is serialized. Everything else can
                # be detached immediately from its parent.
                if not inside_captured_ancestor:
                    if len(element_stack) >= 2:
                        parent = element_stack[-2]
                        try:
                            parent.remove(element)
                        except ValueError:
                            pass
                    element.clear()
                element_stack.pop()

        if not (local_name_filter or namespace_filter):
            total_matches = 1 if root_summary else 0
            matches = [root_summary] if root_summary else []

        # The streaming index is mostly diagnostic; normalize it to returned
        # order for deterministic output when nested matches are present.
        for index, record in enumerate(matches):
            record["index"] = index

        return {
            "source": package.source_metadata(),
            "part": part_uri,
            "content_type": content_type or None,
            "query": {
                "local_name": local_name_filter,
                "namespace": namespace_filter,
            },
            "match_count": total_matches,
            "returned_count": len(matches),
            "truncated": total_matches > len(matches),
            "matches": matches,
            "diagnostics": [diagnostic.as_dict() for diagnostic in diagnostics],
        }
