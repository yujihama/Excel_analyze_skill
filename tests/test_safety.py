from __future__ import annotations

import inspect
import json
import subprocess
import sys
import types
import zipfile
from pathlib import Path

import pytest
from fixture_factory import make_advanced_workbook

from excel_application_wiki.exceptions import OutputExistsError
from excel_application_wiki.exporter import export_virtual_repository
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.langchain_tools import create_langchain_tools

PIVOT_SOURCE_TARGET = (
    "https://pivot-user:pivot-password@example.com/source.xlsx?"
    "access_token=SUPER_SECRET_TOKEN&mode=full"
)
UNUSED_EXTERNAL_TARGET = "https://example.com/unused?api_key=UNUSED_SECRET"


def _add_external_pivot_relationships(path: Path) -> None:
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}

    definition_name = "xl/pivotCache/pivotCacheDefinition1.xml"
    definition = parts[definition_name].decode("utf-8").replace(
        '<worksheetSource ref="A1:E2" sheet="Input"/>',
        '<worksheetSource ref="A1:E2" sheet="Input" r:id="rId2"/>',
    )
    parts[definition_name] = definition.encode("utf-8")

    relationships_name = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"
    relationships = parts[relationships_name].decode("utf-8").replace(
        "</Relationships>",
        """  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="https://pivot-user:pivot-password@example.com/source.xlsx?access_token=SUPER_SECRET_TOKEN&amp;mode=full" TargetMode="External"/>
  <Relationship Id="rId3" Type="urn:example:unusedExternalSource" Target="https://example.com/unused?api_key=UNUSED_SECRET" TargetMode="External"/>
</Relationships>""",
    )
    parts[relationships_name] = relationships.encode("utf-8")

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _pivot_definition(result: dict) -> dict:
    return result["integrations"]["pivot_caches"][0]["definition"]


def test_pivot_cache_external_targets_are_redacted_by_default(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "pivot-external.xlsx")
    _add_external_pivot_relationships(workbook)

    definition = _pivot_definition(WorkbookInspector(workbook).inspect())
    worksheet_source = definition["worksheet_source"]
    assert worksheet_source["external_target_redacted"] is True
    assert worksheet_source["external_target"] != PIVOT_SOURCE_TARGET
    assert "SUPER_SECRET_TOKEN" not in worksheet_source["external_target"]
    assert "pivot-password" not in worksheet_source["external_target"]

    external_relationships = {
        relationship["id"]: relationship
        for relationship in definition["relationships"]
        if relationship["external"]
    }
    assert external_relationships["rId2"]["target_redacted"] is True
    assert external_relationships["rId3"]["target_redacted"] is True
    assert "SUPER_SECRET_TOKEN" not in external_relationships["rId2"]["target"]
    assert "UNUSED_SECRET" not in external_relationships["rId3"]["target"]
    assert "SUPER_SECRET_TOKEN" not in json.dumps(definition)
    assert "UNUSED_SECRET" not in json.dumps(definition)


def test_pivot_cache_external_targets_can_be_explicitly_unredacted(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "pivot-external.xlsx")
    _add_external_pivot_relationships(workbook)

    options = InspectionOptions(redact_external_targets=False)
    definition = _pivot_definition(WorkbookInspector(workbook, options=options).inspect())
    worksheet_source = definition["worksheet_source"]
    assert worksheet_source["external_target"] == PIVOT_SOURCE_TARGET
    assert worksheet_source["external_target_redacted"] is False

    relationships = {relationship["id"]: relationship for relationship in definition["relationships"]}
    assert relationships["rId2"]["target"] == PIVOT_SOURCE_TARGET
    assert relationships["rId2"]["target_redacted"] is False
    assert relationships["rId3"]["target"] == UNUSED_EXTERNAL_TARGET
    assert relationships["rId3"]["target_redacted"] is False


def _install_fake_langchain(monkeypatch: pytest.MonkeyPatch) -> None:
    langchain_core = types.ModuleType("langchain_core")
    tools = types.ModuleType("langchain_core.tools")
    tools.tool = lambda function: function  # type: ignore[attr-defined]
    langchain_core.tools = tools  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "langchain_core", langchain_core)
    monkeypatch.setitem(sys.modules, "langchain_core.tools", tools)


def test_langchain_export_tool_does_not_expose_or_honor_force(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _install_fake_langchain(monkeypatch)
    export_tool = next(
        tool
        for tool in create_langchain_tools()
        if tool.__name__ == "export_excel_virtual_repository"
    )
    assert "force" not in inspect.signature(export_tool).parameters

    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    output = tmp_path / "existing-output"
    output.mkdir()
    sentinel = output / "do-not-delete.txt"
    sentinel.write_text("preserve", encoding="utf-8")

    with pytest.raises(TypeError):
        export_tool(str(workbook), str(output), force=True)
    assert sentinel.read_text(encoding="utf-8") == "preserve"

    with pytest.raises(OutputExistsError):
        export_tool(str(workbook), str(output))
    assert sentinel.read_text(encoding="utf-8") == "preserve"


def test_direct_api_and_cli_force_remain_available(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection_result = WorkbookInspector(workbook).inspect()

    api_output = tmp_path / "api-output"
    api_output.mkdir()
    (api_output / "replace-me.txt").write_text("replace", encoding="utf-8")
    api_result = export_virtual_repository(inspection_result, api_output, force=True)
    assert api_result["mode"] == "force"
    assert not (api_output / "replace-me.txt").exists()

    cli_output = tmp_path / "cli-output"
    cli_output.mkdir()
    (cli_output / "replace-me.txt").write_text("replace", encoding="utf-8")
    script = Path(__file__).resolve().parents[1] / "scripts" / "excel_app_wiki.py"
    completed = subprocess.run(
        [sys.executable, str(script), "export", str(workbook), str(cli_output), "--force"],
        check=True,
        capture_output=True,
        text=True,
    )
    assert json.loads(completed.stdout)["mode"] == "force"
    assert not (cli_output / "replace-me.txt").exists()
