from __future__ import annotations

# Transitional namespaces
SPREADSHEET_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
DRAWING_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"
CHART_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/chart"
SPREADSHEET_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
DIAGRAM_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/diagram"

# Strict namespaces
STRICT_SPREADSHEET_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main"
STRICT_OFFICE_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships"

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

# Relationship kinds intentionally use URI suffixes so Transitional, Strict,
# and Microsoft extension relationship namespaces can share the same parser.
REL_SUFFIXES = {
    "office_document": ("/officeDocument",),
    "worksheet": ("/worksheet",),
    "chartsheet": ("/chartsheet",),
    "dialogsheet": ("/dialogsheet",),
    "macrosheet": ("/macrosheet",),
    "shared_strings": ("/sharedStrings",),
    "styles": ("/styles",),
    "theme": ("/theme",),
    "table": ("/table",),
    "comments": ("/comments",),
    "threaded_comments": ("/threadedComment", "/threadedComments"),
    "persons": ("/person", "/persons"),
    "drawing": ("/drawing",),
    "chart": ("/chart",),
    "image": ("/image",),
    "diagram_data": ("/diagramData",),
    "diagram_layout": ("/diagramLayout",),
    "diagram_quick_style": ("/diagramQuickStyle",),
    "diagram_colors": ("/diagramColors",),
    "hyperlink": ("/hyperlink",),
    "external_link": ("/externalLink",),
    "external_link_path": ("/externalLinkPath",),
    "connections": ("/connections",),
    "metadata": ("/sheetMetadata", "/metadata"),
    "query_table": ("/queryTable",),
    "pivot_table": ("/pivotTable",),
    "pivot_cache_definition": ("/pivotCacheDefinition",),
    "pivot_cache_records": ("/pivotCacheRecords",),
    "slicer": ("/slicer",),
    "slicer_cache": ("/slicerCache",),
    "timeline": ("/timeline",),
    "timeline_cache": ("/timelineCache",),
    "vba_project": ("/vbaProject",),
    "ole_object": ("/oleObject",),
    "control": ("/control",),
    "ctrl_prop": ("/ctrlProp",),
    "custom_data": ("/customData",),
    "custom_xml": ("/customXml",),
    "custom_xml_properties": ("/customXmlProps",),
    "model": ("/model",),
    "printer_settings": ("/printerSettings",),
}


def relationship_kind(rel_type: str) -> str:
    for kind, suffixes in REL_SUFFIXES.items():
        if any(rel_type.endswith(suffix) for suffix in suffixes):
            return kind
    return "unknown"
