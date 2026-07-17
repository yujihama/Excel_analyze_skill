from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest
from fixture_factory import make_advanced_workbook, make_workbook

from excel_application_wiki.benchmark import BenchmarkOptions, benchmark_workbook
from excel_application_wiki.cli import main
from excel_application_wiki.exporter import export_virtual_repository
from excel_application_wiki.formula import analyze_formula
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.ir import build_application_ir
from excel_application_wiki.lineage import build_repository_lineage
from excel_application_wiki.power_query import parse_m_document
from excel_application_wiki.risk import RiskOptions, analyze_risks
from excel_application_wiki.schema import load_schema, schema_names
from excel_application_wiki.structured import resolve_structured_reference


def _rewrite_package(source: Path, target: Path, replacements: dict[str, str], additions: dict[str, str] | None = None) -> Path:
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, value in replacements.items():
        parts[name] = value.encode("utf-8")
    for name, value in (additions or {}).items():
        parts[name] = value.encode("utf-8")
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in parts.items():
            archive.writestr(name, value)
    return target


def _text_part(path: Path, name: str) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode("utf-8")


def test_formula_ast_let_lambda_dynamic_array_and_scope() -> None:
    result = analyze_formula(
        "LET(rate,TaxRate,LAMBDA(x,FILTER(A1:A10,B1:B10>0)*rate+x)(C1))",
        current_sheet="Calc",
        defined_names=["TaxRate"],
    ).as_dict()

    assert result["ast"]["state"] == "parsed"
    assert result["function_counts"] == {"FILTER": 1, "LAMBDA": 1, "LET": 1}
    assert result["dynamic_array"]["candidate"] is True
    assert {item["kind"] for item in result["scope_analysis"]["scopes"]} == {"LET", "LAMBDA"}
    resolutions = {(item["name"], item["resolution"]) for item in result["scope_analysis"]["symbol_references"]}
    assert ("rate", "local_symbol") in resolutions
    assert ("x", "local_symbol") in resolutions
    assert ("TaxRate", "defined_name") in resolutions


def test_dynamic_reference_resolution_is_conservative() -> None:
    indirect = analyze_formula('INDIRECT("Input!A1")', current_sheet="Calc").as_dict()
    offset = analyze_formula("OFFSET(A1,1,2)", current_sheet="Calc").as_dict()
    runtime = analyze_formula("INDIRECT(A1)", current_sheet="Calc").as_dict()

    assert indirect["dynamic_references"]["resolved"][0]["reference"] == "A1"
    assert indirect["dynamic_references"]["resolved"][0]["sheet"] == "Input"
    assert offset["dynamic_references"]["resolved"][0]["reference"] == "C2"
    assert runtime["dynamic_references"]["unresolved"][0]["function"] == "INDIRECT"


def test_structured_reference_resolves_table_geometry() -> None:
    table = {
        "display_name": "Sales",
        "sheet": "Input",
        "ref": "A1:C10",
        "header_row_count": 1,
        "totals_row_count": 1,
        "columns": [{"name": "Qty"}, {"name": "Price"}, {"name": "Amount"}],
    }
    whole_column = resolve_structured_reference(
        {"raw": "Sales[Amount]", "table": "Sales", "columns": ["Amount"], "qualifiers": [], "this_row": False},
        table,
    )
    current_row = resolve_structured_reference(
        {"raw": "Sales[@Amount]", "table": "Sales", "columns": ["Amount"], "qualifiers": [], "this_row": True},
        table,
        current_cell="C5",
    )

    assert whole_column["ranges"][0]["reference"] == "C2:C9"
    assert current_row["ranges"][0]["reference"] == "C5"


def test_inspector_and_ir_include_formula_ast_and_resolved_structured_range(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    calc = next(sheet for sheet in inspection["sheets"] if sheet["name"] == "Calc")
    formula = next(cell["formula"] for cell in calc["formulas"] if cell["address"] == "C1")

    assert formula["ast"]["state"] == "parsed"
    assert formula["function_counts"] == {"SUM": 1}
    ir = build_application_ir(inspection)
    structured_edges = [edge for edge in ir["edges"] if edge["type"] == "reads_from_structured_range"]
    assert any(edge["from"] == "cell:Calc!C1" and edge["to"] == "cell:Input!C2" for edge in structured_edges)


def test_dynamic_array_metadata_is_connected_to_formula_cell(tmp_path: Path) -> None:
    base = make_workbook(tmp_path / "base.xlsx")
    content_types = _text_part(base, "[Content_Types].xml").replace(
        "</Types>",
        '  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>\n</Types>',
    )
    rels = _text_part(base, "xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        '  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>\n</Relationships>',
    )
    sheet = _text_part(base, "xl/worksheets/sheet2.xml").replace('<c r="B1">', '<c r="B1" cm="1">')
    metadata = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" cellMeta="1"/></metadataTypes>
  <futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>"""
    workbook = _rewrite_package(
        base,
        tmp_path / "dynamic.xlsx",
        {
            "[Content_Types].xml": content_types,
            "xl/_rels/workbook.xml.rels": rels,
            "xl/worksheets/sheet2.xml": sheet,
        },
        {"xl/metadata.xml": metadata},
    )

    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    assert inspection["workbook"]["metadata"]["dynamic_array_metadata_present"] is True
    calc = next(item for item in inspection["sheets"] if item["name"] == "Calc")
    cell = next(item for item in calc["formulas"] if item["address"] == "B1")
    resolved = cell["metadata"]["cell"]
    assert resolved["state"] == "resolved"
    dynamic = resolved["block"]["records"][0]["future_metadata"]["dynamic_array_properties"][0]
    assert dynamic["f_dynamic"] is True


def test_power_query_m_parser_extracts_lineage_and_redacts_secrets() -> None:
    document = parse_m_document(
        '''section Section1;
shared Source = let
  Raw = Web.Contents("https://example.com/api?token=secret"),
  Parsed = Json.Document(Raw)
in Parsed;
shared Result = let
  Base = Source,
  Added = Table.AddColumn(Base, "Rate", each 1.2)
in Added;''',
        source="customXml/item1.xml",
    )

    assert document["section"] == "Section1"
    assert document["query_count"] == 2
    source = next(item for item in document["queries"] if item["name"] == "Source")
    result = next(item for item in document["queries"] if item["name"] == "Result")
    assert source["source_calls"][0]["function"] == "Web.Contents"
    assert "secret" not in json.dumps(source, ensure_ascii=False)
    assert result["query_dependencies"] == ["Source"]


def test_inspector_discovers_readable_power_query_and_data_model_xml(tmp_path: Path) -> None:
    base = make_workbook(tmp_path / "base-integrations.xlsx")
    mashup = """<?xml version="1.0" encoding="UTF-8"?>
<mashup><m><![CDATA[section Section1;
shared Sales = let Source = Excel.Workbook(File.Contents("sales.xlsx"), null, true) in Source;]]></m></mashup>"""
    model = """<?xml version="1.0" encoding="UTF-8"?>
<model><table name="Sales"/><table name="Rates"/><relationship fromTable="Sales" fromColumn="RateId" toTable="Rates" toColumn="Id" active="1"/></model>"""
    workbook = _rewrite_package(
        base,
        tmp_path / "integrations.xlsx",
        {},
        {"customXml/item1.xml": mashup, "xl/model/model.xml": model},
    )

    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    power_query = inspection["integrations"]["power_query"]
    data_model = inspection["integrations"]["data_model"]
    assert power_query["statistics"]["query_count"] == 1
    assert power_query["queries"][0]["name"] == "Sales"
    assert data_model["statistics"]["relationship_count"] == 1
    ir = build_application_ir(inspection)
    assert any(node["type"] == "power_query" for node in ir["nodes"])
    assert any(edge["type"] == "data_model_relationship" for edge in ir["edges"])


def test_risk_report_is_deterministic_and_detects_external_signals(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "risk.xlsx")
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    ir = build_application_ir(inspection)
    first = analyze_risks(inspection, ir=ir, options=RiskOptions(pack="standard"))
    second = analyze_risks(inspection, ir=ir, options=RiskOptions(pack="standard"))

    rules = {item["rule_id"] for item in first["findings"]}
    assert {"EXTERNAL_DEPENDENCY", "SAVED_CREDENTIAL_SIGNAL", "HARDCODED_CONSTANT"} <= rules
    assert [item["id"] for item in first["findings"]] == [item["id"] for item in second["findings"]]


def test_numeric_leading_sheet_names_preserve_lineage_and_real_constants(tmp_path: Path) -> None:
    base = make_workbook(tmp_path / "base.xlsx")
    workbook = (
        _text_part(base, "xl/workbook.xml")
        .replace('name="Input"', 'name="01_入力_PL"')
        .replace('name="Calc"', 'name="04_異常値検知"')
        .replace("Input!$E$2", "01_入力_PL!$E$2")
    )
    calculation = _text_part(base, "xl/worksheets/sheet2.xml").replace(
        "<f>'Input'!C2*2</f><v>20</v>",
        "<f>01_入力_PL!C2*365</f><v>3650</v>",
    )
    numeric_sheets = _rewrite_package(
        base,
        tmp_path / "numeric-sheets.xlsx",
        {
            "xl/workbook.xml": workbook,
            "xl/worksheets/sheet2.xml": calculation,
        },
    )

    inspection = WorkbookInspector(numeric_sheets).inspect()
    calculation_sheet = next(sheet for sheet in inspection["sheets"] if sheet["name"] == "04_異常値検知")
    formula = calculation_sheet["formulas"][0]["formula"]
    assert formula["ast"]["state"] == "parsed"
    assert formula["references"] == [
        {
            "external_workbook": None,
            "kind": "cell",
            "qualified": True,
            "raw": "01_入力_PL!C2",
            "reference": "C2",
            "sheet": "01_入力_PL",
            "sheet_end": None,
            "spill": False,
        }
    ]

    ir = build_application_ir(inspection)
    assert ir["sheet_dependencies"] == [
        {"from": "04_異常値検知", "to": "01_入力_PL", "reference_count": 1}
    ]

    report = analyze_risks(inspection, ir=ir, options=RiskOptions(pack="standard"))
    circular = [finding for finding in report["findings"] if finding["rule_id"] == "CIRCULAR_DEPENDENCY"]
    hardcoded = [finding for finding in report["findings"] if finding["rule_id"] == "HARDCODED_CONSTANT"]
    assert circular == []
    assert len(hardcoded) == 1
    assert hardcoded[0]["location"] == {"sheet": "04_異常値検知", "cell": "B1"}
    assert hardcoded[0]["evidence"]["constants"] == [365]


def test_inconsistent_formula_rule_finds_copy_pattern_outlier(tmp_path: Path) -> None:
    base = make_advanced_workbook(tmp_path / "base.xlsx")
    sheet = _text_part(base, "xl/worksheets/sheet2.xml").replace(
        '<c r="B3"><f t="shared" si="0"/><v>60</v></c>',
        '<c r="B3"><f>\'Input\'!C4*3</f><v>90</v></c>',
    )
    workbook = _rewrite_package(base, tmp_path / "outlier.xlsx", {"xl/worksheets/sheet2.xml": sheet})
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    report = analyze_risks(inspection, options=RiskOptions(minimum_formula_run=3))

    outliers = [item for item in report["findings"] if item["rule_id"] == "INCONSISTENT_FORMULA"]
    assert any(item["location"] == {"sheet": "Calc", "cell": "B3"} for item in outliers)


def test_repository_lineage_resolves_local_workbook_by_external_link(tmp_path: Path) -> None:
    make_advanced_workbook(tmp_path / "source.xlsx")
    make_workbook(tmp_path / "rates.xlsx")
    lineage = build_repository_lineage([tmp_path])

    assert lineage["statistics"]["analyzed_workbook_count"] == 2
    assert lineage["statistics"]["resolved_edge_count"] == 1
    edge = next(item for item in lineage["edges"] if item["type"] == "depends_on_workbook")
    assert edge["resolution"] == "basename"
    assert edge["to"].endswith("rates.xlsx")


def test_export_includes_v03_analysis_units(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    result = export_virtual_repository(inspection, output)

    expected = {
        "integrations/power-query.json",
        "integrations/data-model.json",
        "manifest/export-layout.json",
        "manifest/resolved-cell-styles.json",
        "symbols/formula-semantics.json",
        "diagnostics/risk-findings.json",
    }
    assert expected <= set(result["files"])
    assert result["profile"] == "canonical"
    assert "graphs/formula-dependencies.json" not in result["files"]
    assert "graphs/power-query-dependencies.json" not in result["files"]
    application = json.loads((output / "application.json").read_text(encoding="utf-8"))
    assert application["statistics"]["node_count"] == len(application["nodes"])
    assert json.loads((output / "integrations/power-query.json").read_text(encoding="utf-8")) == inspection[
        "integrations"
    ]["power_query"]
    assert json.loads((output / "integrations/data-model.json").read_text(encoding="utf-8")) == inspection[
        "integrations"
    ]["data_model"]
    risk = json.loads((output / "diagnostics/risk-findings.json").read_text(encoding="utf-8"))
    assert risk["summary"]["finding_count"] > 0

    legacy_output = tmp_path / "legacy-repo"
    legacy = export_virtual_repository(inspection, legacy_output, profile="legacy")
    assert legacy["profile"] == "legacy"
    assert "graphs/power-query-dependencies.json" in legacy["files"]
    assert "graphs/data-model-relationships.json" in legacy["files"]


def test_v03_schemas_benchmark_and_cli(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    from jsonschema import Draft202012Validator

    workbook = make_workbook(tmp_path / "book.xlsx")
    formula = analyze_formula("SUM(A1:A3)", current_sheet="Input").as_dict()
    inspection = WorkbookInspector(workbook, options=InspectionOptions(include_cells="none")).inspect()
    risk = analyze_risks(inspection)
    lineage = build_repository_lineage([workbook])
    benchmark = benchmark_workbook(workbook, options=BenchmarkOptions(repeats=1))

    documents = {
        "formula-analysis-v1.schema.json": formula,
        "risk-v1.schema.json": risk,
        "lineage-v1.schema.json": lineage,
        "benchmark-v1.schema.json": benchmark,
    }
    assert set(documents) <= set(schema_names())
    for name, document in documents.items():
        schema = load_schema(name)
        Draft202012Validator.check_schema(schema)
        Draft202012Validator(schema).validate(document)

    assert main(["formula", "SUM(A1:A3)", "--sheet", "Input"]) == 0
    assert '"SUM": 1' in capsys.readouterr().out
    output = tmp_path / "risk.json"
    assert main(["risk", str(workbook), "-o", str(output)]) == 0
    assert json.loads(output.read_text(encoding="utf-8"))["schema_version"] == "1.0"
