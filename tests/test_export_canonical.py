from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace

import pytest
from fixture_factory import make_advanced_workbook

from excel_application_wiki.exceptions import InvalidConfigurationError, OutputExistsError
from excel_application_wiki.exporter import (
    _canonical_sheet_records,
    _export_lock,
    _is_link_like,
    _ManagedWriter,
    _mermaid,
    _remove_stale_managed,
    export_virtual_repository,
)
from excel_application_wiki.inspector import InspectionOptions, WorkbookInspector
from excel_application_wiki.ir import build_application_ir


def _ndjson_records(path: Path) -> list[dict[str, object]]:
    return [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line]


def test_canonical_export_keeps_complete_facts_once(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(
        workbook,
        options=InspectionOptions(include_cells="all"),
    ).inspect()
    expected_ir = build_application_ir(inspection)
    output = tmp_path / "repo"

    result = export_virtual_repository(inspection, output)

    assert result["profile"] == "canonical"
    assert not (output / "graphs" / "formula-dependencies.json").exists()
    assert not (output / "graphs" / "sheet-dependencies.json").exists()
    assert not (output / "manifest" / "integrations.json").exists()
    assert not (output / "symbols" / "defined-names.json").exists()
    assert not (output / "symbols" / "tables.json").exists()

    application = json.loads((output / "application.json").read_text(encoding="utf-8"))
    assert application["nodes"] == expected_ir["nodes"]
    assert application["edges"] == expected_ir["edges"]
    assert application["sheet_dependencies"] == expected_ir["sheet_dependencies"]

    layout = json.loads((output / "manifest" / "export-layout.json").read_text(encoding="utf-8"))
    assert layout["profile"] == "canonical"
    catalog = json.loads(
        (output / "manifest" / "resolved-cell-styles.json").read_text(encoding="utf-8")
    )["styles"]

    exported_formula_count = 0
    original_styles = {
        (sheet["name"], str(record["address"])): record.get("style")
        for sheet in inspection["sheets"]
        for collection in (sheet["sample_cells"], sheet["cells"], sheet["formulas"])
        for record in collection
    }
    sheet_index = json.loads((output / "manifest" / "sheet-index.json").read_text(encoding="utf-8"))
    for item in sheet_index:
        directory = output / item["directory"]
        seen_addresses: set[str] = set()
        for filename in ("formula-cells.ndjson", "cells.ndjson", "sample-cells.ndjson"):
            path = directory / filename
            if not path.exists():
                continue
            assert path.stat().st_size > 0
            records = _ndjson_records(path)
            if filename == "formula-cells.ndjson":
                exported_formula_count += len(records)
            for record in records:
                address = str(record["address"])
                assert address not in seen_addresses
                seen_addresses.add(address)
                assert "style" not in record
                if "style_ref" in record:
                    assert catalog[int(record["style_ref"])] == original_styles[(item["name"], address)]

    expected_formula_count = sum(len(sheet["formulas"]) for sheet in inspection["sheets"])
    assert exported_formula_count == expected_formula_count
    assert not (output / ".excel-app-wiki" / "tmp").exists()
    assert not (tmp_path / "inspection.json").exists()


def test_none_cell_capture_does_not_retain_samples(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(
        workbook,
        options=InspectionOptions(include_cells="none"),
    ).inspect()

    assert all(not sheet["sample_cells"] for sheet in inspection["sheets"])
    assert all(not sheet["cells"] for sheet in inspection["sheets"])
    assert sum(len(sheet["formulas"]) for sheet in inspection["sheets"]) > 0


def test_managed_writer_cleans_reserved_temporary_files_on_failure(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    output = tmp_path / "repo"
    target = output / "manifest" / "value.json"
    target.parent.mkdir(parents=True)
    target.write_text("old\n", encoding="utf-8")
    orphan = output / ".excel-app-wiki" / "tmp" / "orphan.tmp-excel-app-wiki"
    orphan.parent.mkdir(parents=True)
    orphan.write_text("orphan", encoding="utf-8")
    writer = _ManagedWriter(output)
    assert orphan.read_text(encoding="utf-8") == "orphan"

    original_replace = Path.replace

    def fail_temporary_replace(path: Path, destination: str | Path) -> Path:
        if path.name.endswith(".tmp-excel-app-wiki"):
            raise OSError("injected replace failure")
        return original_replace(path, destination)

    monkeypatch.setattr(Path, "replace", fail_temporary_replace)
    with pytest.raises(OSError, match="injected replace failure"):
        writer.text("manifest/value.json", "new\n")

    assert target.read_text(encoding="utf-8") == "old\n"
    assert orphan.read_text(encoding="utf-8") == "orphan"
    assert not list(orphan.parent.glob("run-*"))


def test_cleanup_preserves_directory_conflicts_and_unmanaged_empty_directories(tmp_path: Path) -> None:
    output = tmp_path / "repo"
    conflict = output / "README.md"
    conflict.mkdir(parents=True)
    marker = conflict / "custom.md"
    marker.write_text("keep", encoding="utf-8")

    writer = _ManagedWriter(output)
    with pytest.raises(OutputExistsError, match="occupied by a directory"):
        writer.text("README.md", "generated\n")
    assert marker.read_text(encoding="utf-8") == "keep"

    retired = output / "graphs" / "formula-dependencies.json"
    retired.parent.mkdir(parents=True)
    retired.write_text("{}\n", encoding="utf-8")
    unmanaged_empty = output / "openwiki" / "drafts"
    unmanaged_empty.mkdir(parents=True)
    unmanaged = output / "openwiki" / "custom.md"
    unmanaged.write_text("keep", encoding="utf-8")

    removed = _remove_stale_managed(
        output,
        {"graphs/formula-dependencies.json", "openwiki", "openwiki/custom.md"},
        set(),
    )
    assert removed == ["graphs/formula-dependencies.json"]
    assert not retired.exists()
    assert unmanaged_empty.is_dir()
    assert unmanaged.read_text(encoding="utf-8") == "keep"


def test_writer_rejects_linked_temporary_ancestor(tmp_path: Path) -> None:
    output = tmp_path / "repo"
    output.mkdir()
    external = tmp_path / "external"
    external.mkdir()
    marker = external / "marker.txt"
    marker.write_text("keep", encoding="utf-8")
    linked = output / ".excel-app-wiki"
    try:
        linked.symlink_to(external, target_is_directory=True)
    except OSError as exc:
        pytest.skip(f"Directory symlinks are unavailable: {exc}")

    with pytest.raises(InvalidConfigurationError, match="managed path|ancestor"):
        _ManagedWriter(output)
    assert marker.read_text(encoding="utf-8") == "keep"


def test_writer_rejects_linked_managed_parent_inside_output(tmp_path: Path) -> None:
    output = tmp_path / "repo"
    output.mkdir()
    unmanaged = output / "unmanaged"
    unmanaged.mkdir()
    marker = unmanaged / "value.json"
    marker.write_text("keep\n", encoding="utf-8")
    linked = output / "manifest"
    try:
        linked.symlink_to(unmanaged, target_is_directory=True)
    except OSError as exc:
        pytest.skip(f"Directory symlinks are unavailable: {exc}")

    writer = _ManagedWriter(output)
    with pytest.raises(InvalidConfigurationError, match="ancestor"):
        writer.text("manifest/value.json", "replace\n")
    assert marker.read_text(encoding="utf-8") == "keep\n"


def test_reparse_point_fallback_supports_pre_python_312_windows() -> None:
    class ReparsePoint:
        @staticmethod
        def is_symlink() -> bool:
            return False

        @staticmethod
        def lstat() -> SimpleNamespace:
            return SimpleNamespace(st_file_attributes=0x400)

    assert _is_link_like(ReparsePoint()) is True  # type: ignore[arg-type]


def test_export_lock_rejects_concurrent_writer_and_cleans_lock(tmp_path: Path) -> None:
    output = tmp_path / "repo"
    with _export_lock(output):
        with pytest.raises(OutputExistsError, match="already using"):
            with _export_lock(output):
                pass
    assert not list(tmp_path.glob(".excel-app-wiki-*.lock"))


def test_incremental_rejects_nonempty_unmanaged_directory(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    output.mkdir()
    unmanaged = output / "README.md"
    unmanaged.write_text("user content\n", encoding="utf-8")

    with pytest.raises(InvalidConfigurationError, match="without managed state"):
        export_virtual_repository(inspection, output, incremental=True)
    assert unmanaged.read_text(encoding="utf-8") == "user content\n"


def test_incremental_rejects_invalid_state_without_overwriting_user_file(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    state = output / ".excel-app-wiki" / "state.json"
    state.parent.mkdir(parents=True)
    state.write_text("{}\n", encoding="utf-8")
    unmanaged = output / "README.md"
    unmanaged.write_text("user content\n", encoding="utf-8")

    with pytest.raises(InvalidConfigurationError, match="Invalid managed export state"):
        export_virtual_repository(inspection, output, incremental=True)
    assert unmanaged.read_text(encoding="utf-8") == "user content\n"


def test_profile_switch_does_not_replace_unmanaged_future_path(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    export_virtual_repository(inspection, output, profile="legacy")
    collision = output / "manifest" / "resolved-cell-styles.json"
    collision.write_text("user content\n", encoding="utf-8")
    application_before = (output / "application.json").read_bytes()
    layout_before = (output / "manifest" / "export-layout.json").read_bytes()

    with pytest.raises(OutputExistsError, match="unmanaged file"):
        export_virtual_repository(inspection, output, incremental=True, profile="canonical")
    assert collision.read_text(encoding="utf-8") == "user content\n"
    assert (output / "application.json").read_bytes() == application_before
    assert (output / "manifest" / "export-layout.json").read_bytes() == layout_before


def test_incremental_preserves_openwiki_marker_blocks(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    export_virtual_repository(inspection, output)
    block = "<!-- OPENWIKI:START -->\nOpenWiki-managed text\n<!-- OPENWIKI:END -->"
    for name in ("AGENTS.md", "CLAUDE.md"):
        path = output / name
        path.write_text(path.read_text(encoding="utf-8").rstrip() + "\n\n" + block + "\n", encoding="utf-8")

    export_virtual_repository(inspection, output, incremental=True)
    for name in ("AGENTS.md", "CLAUDE.md"):
        text = (output / name).read_text(encoding="utf-8")
        assert text.count("<!-- OPENWIKI:START -->") == 1
        assert text.count("<!-- OPENWIKI:END -->") == 1
        assert block in text


def test_canonical_records_reject_conflicting_duplicate_addresses(tmp_path: Path) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    formula = inspection["sheets"][1]["formulas"][0]
    conflicting = dict(formula)
    conflicting["value"] = {"kind": "number", "source": "cell", "value": 999}

    with pytest.raises(InvalidConfigurationError, match="Conflicting duplicate cell address"):
        _canonical_sheet_records(
            {"name": "Calc", "formulas": [formula, conflicting], "cells": [], "sample_cells": []}
        )


def test_mermaid_ids_do_not_collide_for_similar_sheet_names() -> None:
    diagram = _mermaid(
        {
            "sheet_dependencies": [
                {"from": "A B", "to": "A_B", "reference_count": 1},
                {"from": "A_B", "to": "A-B", "reference_count": 2},
            ]
        }
    )

    node_lines = [line for line in diagram.splitlines() if '["' in line]
    assert len(node_lines) == 3
    assert len({line.strip().split("[")[0] for line in node_lines}) == 3


@pytest.mark.parametrize("incremental", [False, True])
def test_failed_create_removes_partial_repository(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    incremental: bool,
) -> None:
    workbook = make_advanced_workbook(tmp_path / "advanced.xlsx")
    inspection = WorkbookInspector(workbook).inspect()
    output = tmp_path / "repo"
    original_json = _ManagedWriter.json
    call_count = 0

    def fail_second_json(
        writer: _ManagedWriter,
        relative: str | Path,
        data: object,
        *,
        compact: bool = False,
    ) -> None:
        nonlocal call_count
        call_count += 1
        if call_count == 2:
            raise OSError("injected export failure")
        original_json(writer, relative, data, compact=compact)

    monkeypatch.setattr(_ManagedWriter, "json", fail_second_json)
    with pytest.raises(OSError, match="injected export failure"):
        export_virtual_repository(inspection, output, incremental=incremental)

    assert not output.exists()
