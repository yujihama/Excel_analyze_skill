from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest
from fixture_factory import make_duplicate_package, make_workbook

from excel_application_wiki.exceptions import InvalidPackageError
from excel_application_wiki.exporter import export_virtual_repository
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.ir import build_application_ir, trace_cell
from excel_application_wiki.package import OOXMLPackage


def test_inspection_resolves_ooxml_and_features(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    result = WorkbookInspector(workbook_path).inspect()

    assert result["status"] == "ok"
    assert result["format"]["macro_enabled"] is False
    assert [sheet["name"] for sheet in result["sheets"]] == ["Input", "Calc"]
    assert result["workbook"]["defined_names"][0]["name"] == "TaxRate"

    input_sheet = result["sheets"][0]
    assert input_sheet["declared_dimension"] == "A1:XFD1048576"
    assert input_sheet["observed_dimension"] == "A1:E2"
    assert len(input_sheet["tables"]) == 1
    assert input_sheet["tables"][0]["display_name"] == "InputTable"
    assert len(input_sheet["data_validations"]) == 1
    assert input_sheet["data_validations"][0]["formula2"] == "1000"
    assert len(input_sheet["conditional_formatting"]) == 1
    assert input_sheet["hyperlinks"][0]["external"] is True
    assert len(input_sheet["comments"]) == 1
    assert input_sheet["comments"][0]["text"] == "Enter quantity"
    assert len(input_sheet["charts"]) == 1
    assert input_sheet["charts"][0]["title"] == "Amount chart"
    assert len(input_sheet["images"]) == 1

    cells = {cell["address"]: cell for cell in input_sheet["sample_cells"]}
    assert cells["A1"]["value"]["value"] == "Quantity"
    assert cells["C1"]["value"]["runs"][0]["properties"] is not None
    assert cells["C2"]["formula"]["raw_text"] == "A2*B2"
    assert {ref["reference"] for ref in cells["C2"]["formula"]["references"]} == {"A2", "B2"}
    assert cells["D2"]["value"]["kind"] == "date"
    assert cells["D2"]["value"]["value"] == "2024-01-01"

    calc_sheet = result["sheets"][1]
    calc_formula = calc_sheet["formulas"][0]
    assert calc_formula["formula"]["references"][0]["sheet"] == "Input"
    assert calc_formula["formula"]["references"][0]["reference"] == "C2"
    assert any(diagnostic["code"] == "DECLARED_DIMENSION_MISMATCH" for diagnostic in result["diagnostics"])


def test_application_ir_trace_and_export(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    inspection = WorkbookInspector(workbook_path).inspect()
    ir = build_application_ir(inspection)

    assert ir["workbook_classification"]["kind"] == "calculator"
    assert {tuple((item["from"], item["to"])) for item in ir["sheet_dependencies"]} == {("Calc", "Input")}

    trace = trace_cell(ir, "Calc!B1", max_depth=3)
    assert trace["target"]["name"] == "Calc!B1"
    upstream_names = {item["node"].get("sheet", "") + "!" + item["node"].get("reference", "") for item in trace["upstream"]}
    assert "Input!C2" in upstream_names

    reverse_trace = trace_cell(ir, "Input!C2", max_depth=3)
    downstream_names = {item["node"].get("name") for item in reverse_trace["downstream"]}
    assert "Calc!B1" in downstream_names

    output = tmp_path / "virtual-repo"
    summary = export_virtual_repository(inspection, output)
    assert summary["application"]["kind"] == "calculator"
    assert (output / "README.md").exists()
    assert (output / "application.json").exists()
    assert (output / "sheets" / "Input" / "formula-cells.ndjson").exists()
    assert (output / "graphs" / "data-lineage.mmd").read_text(encoding="utf-8").startswith("flowchart LR")
    app = json.loads((output / "application.json").read_text(encoding="utf-8"))
    assert app["statistics"]["formula_cell_count"] == 2
    agents = (output / "AGENTS.md").read_text(encoding="utf-8")
    assert "Cached formula values may be stale" in agents


def test_full_cell_capture_is_opt_in_and_bounded(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    options = InspectionOptions(include_cells="all", max_captured_cells_per_sheet=3)
    result = WorkbookInspector(workbook_path, options=options).inspect()
    input_sheet = result["sheets"][0]
    assert len(input_sheet["cells"]) == 3
    assert input_sheet["truncated"]["cells"] is True
    assert any(item["code"] == "CELL_OUTPUT_TRUNCATED" for item in result["diagnostics"])


def test_feature_capture_reports_each_truncated_collection(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    options = InspectionOptions(include_cells="none", max_feature_records_per_sheet=0)
    result = WorkbookInspector(workbook_path, options=options).inspect()
    input_sheet = result["sheets"][0]

    expected = {
        "hyperlinks",
        "data_validations",
        "conditional_formatting",
        "table_relationships",
        "drawing_relationships",
    }
    assert expected <= {key for key, value in input_sheet["truncated"].items() if value}
    assert input_sheet["hyperlinks"] == []
    assert input_sheet["data_validations"] == []
    assert input_sheet["conditional_formatting"] == []
    diagnostic = next(item for item in result["diagnostics"] if item["code"] == "FEATURE_OUTPUT_TRUNCATED")
    assert diagnostic["location"] == {"sheet": "Input"}
    assert expected <= set(diagnostic["details"]["features"])
    assert diagnostic["details"]["limit_per_feature"] == 0


def test_duplicate_zip_entry_is_rejected(tmp_path: Path) -> None:
    package_path = make_duplicate_package(tmp_path / "duplicate.xlsx")
    with pytest.raises(InvalidPackageError):
        with OOXMLPackage(package_path):
            pass


def test_dtd_entity_is_rejected(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "dangerous.xlsx", dangerous_xml=True)
    result = WorkbookInspector(workbook_path).inspect()
    assert result["status"] == "partial"
    assert any(item["code"] == "XML_SECURITY_LIMIT" for item in result["diagnostics"])


def test_source_launcher_reports_missing_runtime_dependency() -> None:
    root = Path(__file__).resolve().parents[1]
    script = root / "scripts" / "excel_app_wiki.py"
    result = subprocess.run(
        [sys.executable, "-S", str(script), "--help"],
        check=False,
        capture_output=True,
        text=True,
    )

    assert result.returncode == 2
    assert "Missing required dependency 'defusedxml'" in result.stderr
    assert "python -m pip install ." in result.stderr


def test_cli_overview_and_export(tmp_path: Path) -> None:
    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    root = Path(__file__).resolve().parents[1]
    script = root / "scripts" / "excel_app_wiki.py"
    overview = subprocess.run(
        [sys.executable, str(script), "overview", str(workbook_path)],
        check=True,
        capture_output=True,
        text=True,
    )
    parsed = json.loads(overview.stdout)
    assert parsed["workbook"]["sheet_count"] == 2

    output = tmp_path / "repo-cli"
    exported = subprocess.run(
        [sys.executable, str(script), "export", str(workbook_path), str(output)],
        check=True,
        capture_output=True,
        text=True,
    )
    summary = json.loads(exported.stdout)
    assert Path(summary["output_dir"]) == output.resolve()
    assert (output / "README.md").exists()


def test_formula_reference_parser_avoids_function_names_and_invalid_cells() -> None:
    from excel_application_wiki.formula import extract_formula_references

    refs = extract_formula_references(
        "LOG10(A1)+SUM(B1:B2)+'Data Sheet'!c3+XFE1+A1048577",
        current_sheet="Calc",
    )
    assert {(item.sheet, item.reference) for item in refs} == {
        ("Calc", "A1"),
        ("Calc", "B1:B2"),
        ("Data Sheet", "C3"),
    }


def test_external_target_redaction_is_default() -> None:
    from excel_application_wiki.redaction import redact_external_target

    value, changed = redact_external_target(
        "https://user:password@example.com/data?api_key=secret-value&mode=full"
    )
    assert changed is True
    assert "password" not in value
    assert "secret-value" not in value
    assert "mode=full" in value
    assert "<redacted>" in value


def test_bounded_raw_xml_query(tmp_path: Path) -> None:
    from excel_application_wiki.raw_query import query_xml_part

    workbook_path = make_workbook(tmp_path / "sample.xlsx")
    result = query_xml_part(
        workbook_path,
        "/xl/worksheets/sheet1.xml",
        local_name_filter="dataValidation",
        include_xml=True,
        max_results=1,
    )
    assert result["match_count"] == 1
    assert result["returned_count"] == 1
    assert result["matches"][0]["attributes"]["sqref"] == "A2:A100"
    assert "formula1" in result["matches"][0]["xml"]
