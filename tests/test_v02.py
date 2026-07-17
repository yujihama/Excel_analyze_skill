from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from fixture_factory import make_advanced_workbook

from excel_application_wiki.diff import compare_inspections
from excel_application_wiki.exporter import export_virtual_repository
from excel_application_wiki.formula import analyze_formula, translate_formula
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.ir import build_application_ir
from excel_application_wiki.steering import load_steering


def _formula(sheet: dict, address: str) -> dict:
    return next(cell["formula"] for cell in sheet["formulas"] if cell["address"] == address)


def test_v02_advanced_ooxml_features_are_normalized(tmp_path: Path) -> None:
    workbook_path = make_advanced_workbook(tmp_path / "advanced.xlsx")
    result = WorkbookInspector(workbook_path).inspect()

    assert result["status"] == "ok"
    assert result["schema_version"] == "1.1"
    assert result["styles"]["theme"]["colors"]["accent1"] == "4F81BD"
    assert result["styles"]["differential_format_count"] == 1

    input_sheet, calc_sheet = result["sheets"]
    styled = next(cell for cell in input_sheet["sample_cells"] if cell["address"] == "C2")
    assert styled["style"]["effective"]["font"]["bold"] is True
    assert styled["style"]["effective"]["font"]["color"]["resolved_rgb"] == "729ACA"
    assert styled["style"]["effective"]["fill"]["foreground"]["resolved_rgb"] == "FFFF00"
    dxf = input_sheet["conditional_formatting"][0]["rules"][0]["differential_style"]
    assert dxf["style"]["fill"]["foreground"]["resolved_rgb"] == "FFC000"

    assert input_sheet["threaded_comments"][0]["text"] == "Review the amount formula"
    assert input_sheet["threaded_comments"][0]["person"]["display_name"] == "Advanced Analyst"
    assert input_sheet["sparklines"][0]["sparklines"][0] == {
        "source": "Input!C2:C3",
        "location": "F2",
    }
    assert input_sheet["pivot_tables"][0]["name"] == "AmountPivot"
    assert input_sheet["pivot_tables"][0]["data_fields"][0]["subtotal"] == "sum"
    assert input_sheet["query_tables"][0]["connection_id"] == "1"

    follower = _formula(calc_sheet, "B2")
    assert follower["raw_text"] == ""
    assert follower["effective_text"] == "'Input'!C3*2"
    assert follower["shared_formula"]["expanded"] is True
    structured = _formula(calc_sheet, "C1")["structured_references"][0]
    assert structured["table"] == "InputTable"
    assert structured["columns"] == ["Amount"]
    assert _formula(calc_sheet, "E1")["defined_name_references"][0]["name"] == "TaxRate"

    connection = result["integrations"]["connections"][0]
    connection_string = connection["properties"]["dbPr"]["connection"]
    assert "topsecret" not in connection_string
    assert "Password=<redacted>" in connection_string
    external = result["integrations"]["external_links"][0]
    assert external["external_target_redacted"] is True
    assert "secret" not in external["external_target"]
    cache = result["integrations"]["pivot_caches"][0]["definition"]
    assert cache["worksheet_source"]["sheet"] == "Input"
    assert cache["records"]["record_count"] == 1
    assert result["integrations"]["power_query"]["state"] == "inventory_only"

    ir = build_application_ir(result)
    edge_types = {edge["type"] for edge in ir["edges"]}
    assert {"reads_from_table", "reads_from_column", "reads_from_name", "uses_cache", "refreshes_from"} <= edge_types
    assert ir["statistics"]["connection_count"] == 1
    assert ir["statistics"]["pivot_table_count"] == 1
    amount_column = next(
        node for node in ir["nodes"]
        if node.get("type") == "table_column" and node.get("table") == "InputTable" and node.get("name") == "Amount"
    )
    assert amount_column["formula_analysis"]["references"][0]["reference"] == "A2"
    amount_dependencies = {
        edge["to"] for edge in ir["edges"]
        if edge["from"] == amount_column["id"] and edge["type"] == "reads_from"
    }
    assert {"cell:Input!A2", "cell:Input!B2"} <= amount_dependencies


def test_formula_analysis_and_shared_translation_cover_excel_reference_forms() -> None:
    analysis = analyze_formula(
        "SUM(Sheet1:Sheet3!A1)+[Budget.xlsx]'Rates'!$B$2+Table1[[#Data],[Amount]]+TaxRate+A:A+1:3+A1#",
        current_sheet="Calc",
        defined_names=["TaxRate"],
        table_names=["Table1"],
    ).as_dict()
    assert any(ref["kind"] == "three_d" and ref["sheet_end"] == "Sheet3" for ref in analysis["references"])
    assert any(ref["external_workbook"] == "Budget.xlsx" for ref in analysis["references"])
    assert any(ref["kind"] == "column_range" and ref["reference"] == "A:A" for ref in analysis["references"])
    assert any(ref["kind"] == "row_range" and ref["reference"] == "1:3" for ref in analysis["references"])
    assert analysis["structured_references"][0]["table"] == "Table1"
    assert analysis["defined_names"][0]["name"] == "TaxRate"
    assert analysis["operators"]["spill"] is True

    translated = translate_formula(
        "=$A1+B$1+$C$1+'Input'!D2+Table1[Amount]+\"A1\"",
        origin_cell="B2",
        target_cell="D4",
    )
    assert translated == "=$A3+D$1+$C$1+'Input'!F4+Table1[Amount]+\"A1\""


def test_formula_analysis_supports_unquoted_numeric_leading_sheet_names() -> None:
    analysis = analyze_formula(
        "IFERROR(01_入力_PL!D17/01_入力_PL!D10,\"\")"
        "+02_入力_BS!D9+02_入力_BS!D:E+[Budget.xlsx]03_予算!$A$1"
        "+01_Start:03_End!B2+123!C3+123!1:3",
        current_sheet="06_整合性チェック",
    ).as_dict()

    assert analysis["ast"]["state"] == "parsed"
    assert analysis["function_counts"] == {"IFERROR": 1}
    assert {
        (
            reference["sheet"],
            reference["sheet_end"],
            reference["reference"],
            reference["external_workbook"],
            reference["qualified"],
        )
        for reference in analysis["references"]
    } == {
        ("01_入力_PL", None, "D17", None, True),
        ("01_入力_PL", None, "D10", None, True),
        ("02_入力_BS", None, "D9", None, True),
        ("02_入力_BS", None, "D:E", None, True),
        ("03_予算", None, "$A$1", "Budget.xlsx", True),
        ("01_Start", "03_End", "B2", None, True),
        ("123", None, "C3", None, True),
        ("123", None, "1:3", None, True),
    }

    translated = translate_formula(
        "=01_入力_PL!D2+[Budget.xlsx]03_予算!$A$1+01_Start:03_End!B2+123!C3",
        origin_cell="B2",
        target_cell="D4",
    )
    assert translated == "=01_入力_PL!F4+[Budget.xlsx]03_予算!$A$1+01_Start:03_End!D4+123!E5"

    dynamic = analyze_formula('INDIRECT("01_入力_PL!A1")', current_sheet="Calc").as_dict()
    assert dynamic["dynamic_references"]["resolved"] == [
        {
            "confidence": "high",
            "external_workbook": None,
            "function": "INDIRECT",
            "reference": "A1",
            "sheet": "01_入力_PL",
            "source": "constant_string",
        }
    ]

    unsupported = analyze_formula("Unsupported! A1+B2", current_sheet="Calc").as_dict()
    assert [(reference["sheet"], reference["reference"]) for reference in unsupported["references"]] == [
        ("Calc", "B2")
    ]


def test_steering_and_incremental_export_preserve_unmanaged_files(tmp_path: Path) -> None:
    workbook_path = make_advanced_workbook(tmp_path / "advanced.xlsx")
    config_path = tmp_path / ".excelwiki.json"
    config_path.write_text(
        json.dumps(
            {
                "language": "ja",
                "sheet_roles": {"Input": "input", "Calc": "calculation"},
                "business_terms": {"Amount": "数量と単価から計算した売上金額"},
                "workbook_notes": [{"content": "月次レビュー用", "author": "経理部"}],
                "pages": [{"title": "売上計算", "purpose": "計算経路を説明する"}],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    inspection = WorkbookInspector(workbook_path).inspect()
    steering = load_steering(workbook_path)
    output = tmp_path / "repo"
    first = export_virtual_repository(inspection, output, steering=steering, profile="legacy")
    assert first["mode"] == "create"
    assert (output / "graphs" / "formula-dependencies.json").exists()
    assert (output / "sheets" / "Calc" / "README.md").exists()
    assert "月次レビュー用" in (output / "README.md").read_text(encoding="utf-8")
    assert "売上計算" in (output / "wiki" / "page-plan.json").read_text(encoding="utf-8")
    assert "数量と単価" in (output / "symbols" / "business-glossary.md").read_text(encoding="utf-8")

    unmanaged = output / "openwiki" / "custom.md"
    unmanaged.parent.mkdir(parents=True)
    unmanaged.write_text("keep me", encoding="utf-8")
    config = json.loads(config_path.read_text(encoding="utf-8"))
    config["exclude_sheets"] = ["Calc"]
    config_path.write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")
    steering = load_steering(workbook_path)
    second = export_virtual_repository(inspection, output, incremental=True, steering=steering)

    assert second["mode"] == "incremental"
    assert "Calc" in second["excluded_sheets"]
    assert not (output / "sheets" / "Calc").exists()
    assert unmanaged.read_text(encoding="utf-8") == "keep me"
    assert any(item.startswith("sheets/Calc/") for item in second["changes"]["removed"])
    assert "graphs/formula-dependencies.json" in second["changes"]["removed"]
    assert not (output / "graphs" / "formula-dependencies.json").exists()
    app = json.loads((output / "application.json").read_text(encoding="utf-8"))
    calc_node = next(node for node in app["nodes"] if node.get("type") == "sheet" and node.get("name") == "Calc")
    assert calc_node["excluded_from_wiki"] is True
    assert app["statistics"]["excluded_sheet_count"] == 1


def test_semantic_diff_expands_shared_formulas_and_reports_impact(tmp_path: Path) -> None:
    before_path = make_advanced_workbook(tmp_path / "before.xlsx", multiplier=2)
    after_path = make_advanced_workbook(tmp_path / "after.xlsx", multiplier=3)
    options = InspectionOptions(include_cells="none")
    before = WorkbookInspector(before_path, options=options).inspect()
    after = WorkbookInspector(after_path, options=options).inspect()
    result = compare_inspections(before, after)

    assert result["status"] == "changed"
    modified = {item["key"] for item in result["formulas"]["modified"]}
    assert {"Calc!B1", "Calc!B2", "Calc!B3"} <= modified
    b2 = next(item for item in result["formulas"]["modified"] if item["key"] == "Calc!B2")
    assert b2["before"]["formula"]["effective_text"] == "'Input'!C3*2"
    assert b2["after"]["formula"]["effective_text"] == "'Input'!C3*3"
    impacted_names = {item["node"].get("name") for item in result["impact"]["impacted_nodes"]}
    assert "Calc!D1" in impacted_names
    assert "Calc" in result["impact"]["affected_sheets"]

    unchanged = compare_inspections(after, after)
    assert unchanged["status"] == "unchanged"
    assert unchanged["summary"]["change_count"] == 0


def test_cli_application_diff_and_incremental_export(tmp_path: Path) -> None:
    before = make_advanced_workbook(tmp_path / "before.xlsx", multiplier=2)
    after = make_advanced_workbook(tmp_path / "after.xlsx", multiplier=3)
    root = Path(__file__).resolve().parents[1]
    script = root / "scripts" / "excel_app_wiki.py"

    application = subprocess.run(
        [sys.executable, str(script), "application", str(after)],
        check=True,
        capture_output=True,
        text=True,
    )
    assert json.loads(application.stdout)["statistics"]["connection_count"] == 1

    diff = subprocess.run(
        [sys.executable, str(script), "diff", str(before), str(after), "--max-changes", "100"],
        check=True,
        capture_output=True,
        text=True,
    )
    assert json.loads(diff.stdout)["summary"]["changed_formula_cells"] >= 3

    output = tmp_path / "repo-cli-v02"
    subprocess.run(
        [sys.executable, str(script), "export", str(after), str(output)],
        check=True,
        capture_output=True,
        text=True,
    )
    rerun = subprocess.run(
        [sys.executable, str(script), "export", str(after), str(output), "--incremental"],
        check=True,
        capture_output=True,
        text=True,
    )
    changes = json.loads(rerun.stdout)["changes"]
    assert changes["unchanged"]
    assert not changes["updated"]


def test_corpus_evaluation_runner_supports_inspection_and_application_projections(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    manifest = tmp_path / "corpus.json"
    manifest.write_text(
        json.dumps(
            {
                "schema_version": "1.0",
                "cases": [
                    {
                        "name": "advanced inspection",
                        "workbook": workbook.name,
                        "projection": "inspection",
                        "assertions": [
                            {"pointer": "/status", "op": "eq", "expected": "ok"},
                            {"pointer": "/sheets", "op": "length_eq", "expected": 2},
                            {"pointer": "/integrations/connections", "op": "length_eq", "expected": 1},
                            {
                                "pointer": "/sheets/0/threaded_comments/0/text",
                                "op": "contains",
                                "expected": "amount formula",
                            },
                        ],
                    },
                    {
                        "name": "advanced application",
                        "workbook": workbook.name,
                        "projection": "application",
                        "assertions": [
                            {"pointer": "/schema_version", "op": "eq", "expected": "1.1"},
                            {"pointer": "/statistics/connection_count", "op": "eq", "expected": 1},
                            {"pointer": "/edges", "op": "length_gte", "expected": 1},
                        ],
                    },
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    from excel_application_wiki.evaluation import evaluate_corpus

    result = evaluate_corpus(manifest)
    assert result["status"] == "passed"
    assert result["summary"] == {
        "case_count": 2,
        "passed_cases": 2,
        "failed_cases": 0,
        "assertion_count": 7,
        "passed_assertions": 7,
        "failed_assertions": 0,
    }

    root = Path(__file__).resolve().parents[1]
    script = root / "scripts" / "excel_app_wiki.py"
    completed = subprocess.run(
        [sys.executable, str(script), "evaluate", str(manifest), "--no-diagnostics"],
        check=True,
        capture_output=True,
        text=True,
    )
    cli_result = json.loads(completed.stdout)
    assert cli_result["status"] == "passed"
    assert "diagnostics" not in cli_result["cases"][0]


def test_public_json_schemas_validate_v02_outputs(tmp_path: Path) -> None:
    from jsonschema import Draft202012Validator

    from excel_application_wiki.diff import compare_workbooks
    from excel_application_wiki.evaluation import evaluate_corpus

    before = make_advanced_workbook(tmp_path / "before.xlsx", multiplier=2)
    after = make_advanced_workbook(tmp_path / "after.xlsx", multiplier=3)
    inspection = WorkbookInspector(after, options=InspectionOptions(include_cells="none")).inspect()
    application = build_application_ir(inspection)
    difference = compare_workbooks(
        str(before),
        str(after),
        inspection_options=InspectionOptions(include_cells="none"),
    )
    manifest = tmp_path / "manifest.json"
    manifest.write_text(
        json.dumps(
            {
                "schema_version": "1.0",
                "cases": [
                    {
                        "workbook": after.name,
                        "assertions": [{"pointer": "/status", "op": "eq", "expected": "ok"}],
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    evaluation = evaluate_corpus(manifest)

    root = Path(__file__).resolve().parents[1]

    def validate(name: str, document: dict) -> None:
        schema = json.loads((root / "schemas" / name).read_text(encoding="utf-8"))
        Draft202012Validator.check_schema(schema)
        Draft202012Validator(schema).validate(document)

    validate("inspection-v1.schema.json", inspection)
    validate("application-ir-v1.1.schema.json", application)
    validate("diff-v1.schema.json", difference)
    validate("evaluation-result-v1.schema.json", evaluation)
    validate("evaluation-manifest-v1.schema.json", json.loads(manifest.read_text(encoding="utf-8")))
    validate(
        "steering-v1.schema.json",
        json.loads((root / "examples" / "excelwiki.example.json").read_text(encoding="utf-8")),
    )


def test_mcp_feature_projection_is_bounded_and_allow_listed(tmp_path: Path) -> None:
    from excel_application_wiki.mcp_server import feature_result

    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    threaded = feature_result(str(workbook), "threaded_comments", "Input")
    assert threaded["feature"] == "threaded_comments"
    assert threaded["sheets"][0]["value"][0]["text"] == "Review the amount formula"

    import pytest

    with pytest.raises(ValueError, match="Unsupported feature"):
        feature_result(str(workbook), "arbitrary_python")


def test_bundled_schema_resources_match_source_schemas() -> None:
    from excel_application_wiki.schema import load_schema, schema_names

    root = Path(__file__).resolve().parents[1]
    assert "inspection-v1.1.schema.json" in schema_names()
    for name in schema_names():
        bundled = load_schema(name)
        source = json.loads((root / "schemas" / name).read_text(encoding="utf-8"))
        assert bundled == source
