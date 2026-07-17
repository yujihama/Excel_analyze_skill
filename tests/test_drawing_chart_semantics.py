from __future__ import annotations

import json
import zipfile
from pathlib import Path
from xml.etree.ElementTree import fromstring

from fixture_factory import make_drawing_chart_workbook

from excel_application_wiki.chart_cache import parse_chart_cache, parse_chart_source
from excel_application_wiki.drawing_text import DrawingTextLimits, collect_shape_text_objects
from excel_application_wiki.exporter import export_virtual_repository
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.package import OOXMLPackage
from excel_application_wiki.xmlutil import local_name


def _input_sheet(result: dict) -> dict:
    return next(sheet for sheet in result["sheets"] if sheet["name"] == "Input")


def _rewrite_part(path: Path, name: str, content: str) -> None:
    with zipfile.ZipFile(path) as archive:
        parts = {part_name: archive.read(part_name) for part_name in archive.namelist()}
    parts[name] = content.encode("utf-8")
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for part_name, value in parts.items():
            archive.writestr(part_name, value)


def _rewrite_parts(path: Path, updates: dict[str, str | bytes]) -> None:
    with zipfile.ZipFile(path) as archive:
        parts = {part_name: archive.read(part_name) for part_name in archive.namelist()}
    parts.update(
        {
            name: value.encode("utf-8") if isinstance(value, str) else value
            for name, value in updates.items()
        }
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for part_name, value in parts.items():
            archive.writestr(part_name, value)


def test_drawing_text_objects_include_standalone_and_grouped_shapes(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "rich-drawing.xlsx")
    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()

    drawing = _input_sheet(result)["drawings"][0]
    assert drawing["anchor_count"] == 5
    assert drawing["shape_count"] == 2

    standalone_anchor = next(
        anchor
        for anchor in drawing["anchors"]
        if anchor.get("object", {}).get("name") == "Review Text Box"
    )
    assert len(standalone_anchor["text_objects"]) == 1
    standalone = standalone_anchor["text_objects"][0]
    assert {
        "object_path": standalone["object_path"],
        "object_type": standalone["object_type"],
        "object_id": standalone["object_id"],
        "name": standalone["name"],
        "is_text_box": standalone["is_text_box"],
        "plain_text": standalone["plain_text"],
    } == {
        "object_path": [0],
        "object_type": "sp",
        "object_id": 10,
        "name": "Review Text Box",
        "is_text_box": True,
        "plain_text": "Review required",
    }
    assert [paragraph["plain_text"] for paragraph in standalone["paragraphs"]] == ["Review required"]

    group_anchor = next(
        anchor
        for anchor in drawing["anchors"]
        if anchor.get("object", {}).get("name") == "Approval Group"
    )
    grouped = group_anchor["text_objects"]
    assert [item["object_path"] for item in grouped] == [[0, 0], [0, 1]]
    assert [item["object_type"] for item in grouped] == ["sp", "sp"]
    assert [item["object_id"] for item in grouped] == [12, 13]
    assert [item["name"] for item in grouped] == ["Draft Step", "Approved Step"]
    assert [item["plain_text"] for item in grouped] == ["Draft", "Approved"]
    assert [[paragraph["plain_text"] for paragraph in item["paragraphs"]] for item in grouped] == [
        ["Draft"],
        ["Approved"],
    ]


def test_smartart_relationships_and_text_points_are_resolved(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "smartart.xlsx")
    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()

    smartart_items = _input_sheet(result)["smartart"]
    assert len(smartart_items) == 1
    smartart = smartart_items[0]
    assert smartart["relationship_ids"] == {
        "data": "rId3",
        "layout": "rId4",
        "quick_style": "rId5",
        "colors": "rId6",
    }
    assert smartart["data_part"] == "/xl/diagrams/data1.xml"
    assert smartart["state"] == "parsed"
    assert smartart["display_order"] == "layout_dependent"
    assert [point["model_id"] for point in smartart["text_points"]] == ["node-plan", "node-approve"]
    assert [point["point_type"] for point in smartart["text_points"]] == ["node", "node"]
    assert [point["text"]["plain_text"] for point in smartart["text_points"]] == ["Plan", "Approve"]

    known_diagram_kinds = {
        relationship["type"].rsplit("/", 1)[-1]
        for relationship in result["package"]["relationships"]
        if relationship["source"] == "/xl/drawings/drawing1.xml"
    }
    assert {"diagramData", "diagramLayout", "diagramQuickStyle", "diagramColors"} <= known_diagram_kinds
    unknown_relationships = result["package"]["unknown_inventory"]["unknown_relationships"]
    assert not any(
        relationship["type"].rsplit("/", 1)[-1] in known_diagram_kinds
        for relationship in unknown_relationships
    )


def test_chart_cache_keeps_full_points_and_bounds_compatibility_samples(tmp_path: Path) -> None:
    point_count = 27
    workbook = make_drawing_chart_workbook(
        tmp_path / "chart-cache.xlsx",
        chart_point_count=point_count,
    )
    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()

    chart = _input_sheet(result)["charts"][0]
    assert chart["title"] == "Rich cache chart"
    assert chart["cache_statistics"] == {"cache_count": 3, "point_count": 82}
    assert len(chart["additional_caches"]) == 1
    title_cache = chart["additional_caches"][0]["cache"]
    assert title_cache["cache_kind"] == "strCache"
    assert title_cache["points"][0]["value"] == {"present": True, "text": "Rich cache chart"}
    series = chart["series"][0]
    category = series["sources"]["cat"]
    values = series["sources"]["val"]

    assert category["formulas"] == ["Input!$A$2:$B$28"]
    assert len(category["bindings"]) == 1
    category_cache = category["bindings"][0]["cache"]
    assert category_cache["cache_kind"] == "multiLvlStrCache"
    assert category_cache["declared_point_count"] == {
        "present": True,
        "raw": str(point_count),
        "value": point_count,
    }
    assert category_cache["points"] is None
    assert category_cache["truncated"] is False
    assert len(category_cache["levels"]) == 2
    assert [level["observed_point_count"] for level in category_cache["levels"]] == [
        point_count,
        point_count,
    ]
    first_level, second_level = category_cache["levels"]
    assert [point["idx"]["value"] for point in first_level["points"]] == list(range(point_count))
    assert [point["value"]["text"] for point in first_level["points"]][-1] == "FY2052"
    assert [point["value"]["text"] for point in second_level["points"]][-1] == "Period 27"

    assert values["formulas"] == ["Input!$C$2:$C$28"]
    assert len(values["bindings"]) == 1
    value_cache = values["bindings"][0]["cache"]
    assert value_cache["cache_kind"] == "numCache"
    assert value_cache["format_code"] == {"present": True, "text": "0.0000"}
    assert value_cache["declared_point_count"] == {
        "present": True,
        "raw": str(point_count),
        "value": point_count,
    }
    assert value_cache["levels"] is None
    assert value_cache["truncated"] is False
    assert len(value_cache["points"]) == point_count
    assert value_cache["points"][-1]["idx"] == {"raw": "26", "value": 26}
    assert value_cache["points"][-1]["value"] == {"present": True, "text": "1.2300E+04"}

    expected_category_sample = [f"FY{2026 + index:04d}" for index in range(20)]
    expected_value_sample = [f"{1000 + index}.00" for index in range(20)]
    assert category["cached_value_sample"] == expected_category_sample
    assert values["cached_value_sample"] == expected_value_sample
    assert series["cached_value_sample"] == ["Revenue", *expected_category_sample, *expected_value_sample]
    assert "FY2052" not in category["cached_value_sample"]
    assert "1.2300E+04" not in values["cached_value_sample"]


def test_smartart_xml_security_failure_does_not_expand_entities(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "dangerous-smartart.xlsx")
    _rewrite_part(
        workbook,
        "xl/diagrams/data1.xml",
        """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE dataModel [<!ENTITY payload "EXPANDED_SMARTART_SECRET">]>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst><dgm:pt modelId="unsafe" type="node"><dgm:t><a:p><a:r><a:t>&payload;</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst>
</dgm:dataModel>""",
    )

    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()

    assert result["status"] == "partial"
    assert any(diagnostic["code"] == "XML_SECURITY_LIMIT" for diagnostic in result["diagnostics"])
    assert "EXPANDED_SMARTART_SECRET" not in json.dumps(result, ensure_ascii=False)
    assert result["feature_coverage"]["smartart"]["state"] == "not_parsed"


def test_group_text_projection_honors_character_and_depth_limits(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "bounded-group-text.xlsx")
    with OOXMLPackage(workbook) as package:
        drawing = package.parse_xml("/xl/drawings/drawing1.xml")
    group_anchor = next(
        anchor
        for anchor in drawing
        if any(local_name(child.tag) == "grpSp" for child in anchor)
    )

    character_limited = collect_shape_text_objects(
        group_anchor,
        limits=DrawingTextLimits(max_records=100, max_characters=5, max_group_depth=10),
    )
    assert character_limited["truncated"]["characters"] is True
    assert sum(len(item["text"]["plain_text"]) for item in character_limited["objects"]) <= 5

    depth_limited = collect_shape_text_objects(
        group_anchor,
        limits=DrawingTextLimits(max_records=100, max_characters=100, max_group_depth=0),
    )
    assert depth_limited["objects"] == []
    assert depth_limited["truncated"]["depth"] is True


def test_character_limit_covers_metadata_and_still_discovers_later_smartart() -> None:
    root = fromstring(
        """<xdr:grpSp xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                         xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
                         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="METADATA_SHOULD_BE_BOUNDED"/><xdr:cNvSpPr/><xdr:nvPr/></xdr:nvSpPr>
            <xdr:txBody><a:bodyPr custom="PROPERTY_SHOULD_BE_BOUNDED"/><a:lstStyle/><a:p><a:r><a:t>VISIBLE_TEXT_SHOULD_BE_BOUNDED</a:t></a:r></a:p></xdr:txBody>
          </xdr:sp>
          <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="SmartArt"/></xdr:nvGraphicFramePr>
            <a:graphic><a:graphicData><dgm:relIds r:dm="rIdData"/></a:graphicData></a:graphic>
          </xdr:graphicFrame>
        </xdr:grpSp>"""
    )

    projected = collect_shape_text_objects(
        root,
        limits=DrawingTextLimits(max_records=100, max_characters=8, max_group_depth=10),
    )
    serialized = json.dumps(projected, ensure_ascii=False)

    assert projected["truncated"]["characters"] is True
    assert "METADATA_SHOULD_BE_BOUNDED" not in serialized
    assert "PROPERTY_SHOULD_BE_BOUNDED" not in serialized
    assert "VISIBLE_TEXT_SHOULD_BE_BOUNDED" not in serialized
    assert len(projected["smartart_references"]) == 1
    assert projected["smartart_references"][0]["relationship_ids"]["data"] == ""


def test_drawing_parse_failure_is_isolated_from_worksheet_cells(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "dangerous-drawing.xlsx")
    _rewrite_part(
        workbook,
        "xl/drawings/drawing1.xml",
        """<?xml version="1.0"?><!DOCTYPE wsDr [<!ENTITY x "unsafe">]>
        <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">&x;</xdr:wsDr>""",
    )

    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    input_sheet = _input_sheet(result)

    assert input_sheet["statistics"]["cell_count"] == 10
    assert result["status"] == "partial"
    assert input_sheet["drawings"][0]["state"] == "parse_error"
    assert result["feature_coverage"]["drawings"]["state"] == "not_parsed"
    diagnostic = next(item for item in result["diagnostics"] if item["code"] == "XML_SECURITY_LIMIT")
    assert diagnostic["part"] == "/xl/drawings/drawing1.xml"


def test_sheet_wide_drawing_text_budget_reports_truncation_without_losing_smartart(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "sheet-budget.xlsx")
    result = WorkbookInspector(
        workbook,
        options=InspectionOptions(
            include_cells="none",
            max_feature_records_per_sheet=100,
            max_drawing_text_characters_per_sheet=8,
        ),
    ).inspect()
    input_sheet = _input_sheet(result)

    assert input_sheet["truncated"]["drawing_text"] is True
    assert input_sheet["truncated"]["smartart_text"] is True
    assert input_sheet["smartart"][0]["data_part"] == "/xl/diagrams/data1.xml"
    assert input_sheet["smartart"][0]["state"] == "parsed"
    assert result["feature_coverage"]["drawings"]["state"] == "parsed_with_truncation"
    assert result["feature_coverage"]["smartart"]["state"] == "parsed_with_truncation"
    assert result["analysis_scope"]["drawing_text"] == "partially_parsed_without_ocr"


def test_property_children_and_smartart_references_consume_record_budget() -> None:
    property_shape = fromstring(
        """<xdr:sp xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/><xdr:cNvSpPr/><xdr:nvPr/></xdr:nvSpPr>
          <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr>"""
        + "".join("<a:solidFill/>" for _ in range(50))
        + """</a:rPr><a:t>Text</a:t></a:r></a:p></xdr:txBody>
        </xdr:sp>"""
    )
    limited_properties = collect_shape_text_objects(
        property_shape,
        limits=DrawingTextLimits(max_records=6, max_characters=1000, max_group_depth=10),
    )
    assert limited_properties["truncated"]["records"] is True
    serialized = json.dumps(limited_properties)
    assert serialized.count("solidFill") < 50

    smartart_group = fromstring(
        """<xdr:grpSp xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                         xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
                         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"""
        + "".join(
            f"<xdr:graphicFrame><a:graphic><a:graphicData><dgm:relIds r:dm='rId{index}'/></a:graphicData></a:graphic></xdr:graphicFrame>"
            for index in range(20)
        )
        + "</xdr:grpSp>"
    )
    limited_references = collect_shape_text_objects(
        smartart_group,
        limits=DrawingTextLimits(max_records=0, max_characters=1000, max_group_depth=10),
    )
    assert limited_references["smartart_references"] == []
    assert limited_references["truncated"]["records"] is True
    assert limited_references["statistics"]["visited_object_count"] == 0


def test_sheet_anchor_limit_is_enforced_and_reported(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "anchor-limit.xlsx")
    result = WorkbookInspector(
        workbook,
        options=InspectionOptions(include_cells="none", max_feature_records_per_sheet=1),
    ).inspect()
    input_sheet = _input_sheet(result)

    assert input_sheet["drawings"][0]["anchor_count"] == 1
    assert input_sheet["drawings"][0]["anchors_truncated"] is True
    assert input_sheet["truncated"]["drawing_anchors"] is True
    assert result["feature_coverage"]["drawings"]["state"] == "parsed_with_truncation"
    assert result["status"] == "partial"


def test_chart_cache_preserves_duplicate_indices_and_empty_or_missing_values() -> None:
    cache = parse_chart_cache(
        fromstring(
            """<c:numCache xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:formatCode>0.00E+00</c:formatCode><c:ptCount val="4"/>
              <c:pt idx="2"><c:v>1.00</c:v></c:pt>
              <c:pt idx="0"><c:v/></c:pt>
              <c:pt idx="2"/>
              <c:pt idx="bad"><c:v>3E+00</c:v></c:pt>
            </c:numCache>"""
        )
    )

    assert [point["idx"] for point in cache["points"]] == [
        {"raw": "2", "value": 2},
        {"raw": "0", "value": 0},
        {"raw": "2", "value": 2},
        {"raw": "bad", "value": None},
    ]
    assert cache["points"][1]["value"] == {"present": True, "text": None}
    assert cache["points"][2]["value"] == {"present": False, "text": None}
    assert cache["points"][3]["value"]["text"] == "3E+00"


def test_chart_source_preserves_multiple_caches_and_derives_one_legacy_sample() -> None:
    source = parse_chart_source(
        fromstring(
            """<c:val xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:numRef><c:f>Sheet1!$A$1:$A$2</c:f>
                <c:numCache><c:pt idx="0"><c:v>first</c:v></c:pt></c:numCache>
                <c:numCache><c:pt idx="1"><c:v>second</c:v></c:pt></c:numCache>
              </c:numRef>
            </c:val>"""
        )
    )

    binding = source["bindings"][0]
    assert binding["cache"] is None
    assert [cache["points"][0]["value"]["text"] for cache in binding["caches"]] == [
        "first",
        "second",
    ]
    assert source["formulas"] == ["Sheet1!$A$1:$A$2"]
    assert source["cached_value_sample"] == ["first", "second"]


def test_canonical_export_keeps_full_chart_caches_only_in_sheet_structure(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "canonical-cache.xlsx")
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    output = tmp_path / "repository"
    export_virtual_repository(inspection, output, profile="canonical")

    structure_text = (output / "sheets" / "Input" / "structure.json").read_text(encoding="utf-8")
    application_text = (output / "application.json").read_text(encoding="utf-8")
    application = json.loads(application_text)
    layout = json.loads((output / "manifest" / "export-layout.json").read_text(encoding="utf-8"))
    chart_node = next(node for node in application["nodes"] if node["type"] == "chart")
    value_binding = chart_node["series"][0]["sources"]["val"]["bindings"][0]

    assert "FY2052" in structure_text
    assert "1.2300E+04" in structure_text
    assert "FY2052" not in application_text
    assert "1.2300E+04" not in application_text
    assert "cache" not in value_binding
    assert "caches" not in value_binding
    assert value_binding["cache_summary"]["observed_total_point_count"] == 27
    assert layout["canonical_sources"]["chart_cache_data"] == "sheets/<sheet>/structure.json"


def test_excluded_sheet_keeps_full_chart_cache_inline_in_application_ir(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "excluded-cache.xlsx")
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    output = tmp_path / "excluded-repository"
    export_virtual_repository(
        inspection,
        output,
        steering={"exclude_sheets": ["Input"]},
        profile="canonical",
    )

    application_text = (output / "application.json").read_text(encoding="utf-8")
    application = json.loads(application_text)
    chart_node = next(node for node in application["nodes"] if node["type"] == "chart")

    assert not (output / "sheets" / "Input" / "structure.json").exists()
    assert chart_node["cache_storage"]["projection"] == "application_inline"
    assert chart_node["series"][0]["sources"]["val"]["bindings"][0]["cache"]["points"][-1]["value"]["text"] == "1.2300E+04"
    assert "FY2052" in application_text


def test_chartsheet_drawing_path_preserves_chart_caches(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "chartsheet-cache.xlsx")
    with zipfile.ZipFile(workbook) as archive:
        content_types = archive.read("[Content_Types].xml").decode("utf-8")
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8")
        workbook_rels = archive.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    content_types = content_types.replace(
        "</Types>",
        '  <Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>\n'
        '  <Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>\n'
        "</Types>",
    )
    workbook_xml = workbook_xml.replace(
        "  </sheets>",
        '    <sheet name="ChartView" sheetId="3" r:id="rId5"/>\n  </sheets>',
    )
    workbook_rels = workbook_rels.replace(
        "</Relationships>",
        '  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/>\n'
        "</Relationships>",
    )
    _rewrite_parts(
        workbook,
        {
            "[Content_Types].xml": content_types,
            "xl/workbook.xml": workbook_xml,
            "xl/_rels/workbook.xml.rels": workbook_rels,
            "xl/chartsheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8"?>
              <chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/>
              </chartsheet>""",
            "xl/chartsheets/_rels/sheet1.xml.rels": """<?xml version="1.0" encoding="UTF-8"?>
              <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/>
              </Relationships>""",
            "xl/drawings/drawing2.xml": """<?xml version="1.0" encoding="UTF-8"?>
              <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                        xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/>
                  <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="ChartSheet Chart"/></xdr:nvGraphicFramePr>
                    <a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic>
                  </xdr:graphicFrame><xdr:clientData/>
                </xdr:absoluteAnchor>
              </xdr:wsDr>""",
            "xl/drawings/_rels/drawing2.xml.rels": """<?xml version="1.0" encoding="UTF-8"?>
              <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
              </Relationships>""",
        },
    )

    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    chart_sheet = next(sheet for sheet in result["sheets"] if sheet["name"] == "ChartView")

    assert chart_sheet["type"] == "chartsheet"
    assert chart_sheet["charts"][0]["state"] == "parsed"
    assert chart_sheet["charts"][0]["cache_statistics"] == {"cache_count": 3, "point_count": 82}
    assert chart_sheet["charts"][0]["series"][0]["sources"]["val"]["bindings"][0]["cache"]["points"][-1]["value"]["text"] == "1.2300E+04"

    bounded = WorkbookInspector(
        workbook,
        options=InspectionOptions(include_cells="none", max_feature_records_per_sheet=0),
    ).inspect()
    bounded_chart_sheet = next(sheet for sheet in bounded["sheets"] if sheet["name"] == "ChartView")
    assert bounded_chart_sheet["drawings"] == []
    assert bounded_chart_sheet["charts"] == []
    assert bounded_chart_sheet["truncated"]["drawing_relationships"] is True
    assert bounded["feature_coverage"]["charts"]["serialized_cache_values"] == "not_parsed"


def test_chart_cache_completeness_follows_drawing_discovery_truncation(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "truncated-discovery.xlsx")
    result = WorkbookInspector(
        workbook,
        options=InspectionOptions(include_cells="none", max_feature_records_per_sheet=0),
    ).inspect()

    assert _input_sheet(result)["truncated"]["drawing_relationships"] is True
    assert result["feature_coverage"]["charts"]["state"] == "not_parsed"
    assert result["feature_coverage"]["charts"]["serialized_cache_values"] == "not_parsed"
    assert result["analysis_scope"]["chart_cache"] == "not_parsed"


def test_missing_chart_relationship_is_not_reported_as_not_present(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "missing-chart-relationship.xlsx")
    with zipfile.ZipFile(workbook) as archive:
        relationships = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode("utf-8")
    relationships = relationships.replace(
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>\n',
        "",
    )
    _rewrite_part(workbook, "xl/drawings/_rels/drawing1.xml.rels", relationships)

    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()

    chart = _input_sheet(result)["charts"][0]
    assert chart["state"] == "missing_relationship"
    assert result["feature_coverage"]["charts"]["state"] == "not_parsed"
    assert result["feature_coverage"]["charts"]["failure_count"] == 1
    assert result["feature_coverage"]["charts"]["serialized_cache_values"] == "not_parsed"
    assert result["analysis_scope"]["chart_cache"] == "not_parsed"


def test_projected_chart_and_image_relationship_ids_obey_character_budget(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "bounded-relationship-ids.xlsx")
    with zipfile.ZipFile(workbook) as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode("utf-8")
        relationships = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode("utf-8")
    long_chart_id = "chart-" + ("C" * 5000)
    long_image_id = "image-" + ("I" * 5000)
    drawing = drawing.replace('r:id="rId1"', f'r:id="{long_chart_id}"', 1)
    drawing = drawing.replace('r:embed="rId2"', f'r:embed="{long_image_id}"', 1)
    relationships = relationships.replace('Id="rId1"', f'Id="{long_chart_id}"', 1)
    relationships = relationships.replace('Id="rId2"', f'Id="{long_image_id}"', 1)
    _rewrite_parts(
        workbook,
        {
            "xl/drawings/drawing1.xml": drawing,
            "xl/drawings/_rels/drawing1.xml.rels": relationships,
        },
    )

    result = WorkbookInspector(
        workbook,
        options=InspectionOptions(
            include_cells="none",
            max_feature_records_per_sheet=100,
            max_drawing_text_characters_per_sheet=10,
        ),
    ).inspect()
    input_sheet = _input_sheet(result)
    projected = json.dumps(
        {
            "drawings": input_sheet["drawings"],
            "charts": input_sheet["charts"],
            "images": input_sheet["images"],
        }
    )

    assert long_chart_id not in projected
    assert long_image_id not in projected
    assert len(input_sheet["charts"][0]["relationship_id"]) <= 10
    assert len(input_sheet["images"][0]["relationship_id"]) <= 10
    assert input_sheet["charts"][0]["state"] == "parsed"
    assert input_sheet["images"][0]["state"] == "parsed"


def test_missing_image_relationship_is_recorded_and_marks_partial_status(tmp_path: Path) -> None:
    workbook = make_drawing_chart_workbook(tmp_path / "missing-image-relationship.xlsx")
    with zipfile.ZipFile(workbook) as archive:
        relationships = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode("utf-8")
    relationships = relationships.replace(
        '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>\n',
        "",
    )
    _rewrite_part(workbook, "xl/drawings/_rels/drawing1.xml.rels", relationships)

    result = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    input_sheet = _input_sheet(result)

    assert input_sheet["drawings"][0]["image_reference_count"] == 1
    assert input_sheet["images"][0]["state"] == "missing_relationship"
    assert result["feature_coverage"]["images"]["state"] == "not_parsed"
    assert result["feature_coverage"]["images"]["failure_count"] == 1
    assert result["status"] == "partial"
    assert any(item["code"] == "IMAGE_PART_UNAVAILABLE" for item in result["diagnostics"])
