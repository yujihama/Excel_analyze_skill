from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import stat
import tempfile
from collections import Counter
from collections.abc import Iterable, Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Literal
from uuid import uuid4

from .exceptions import InvalidConfigurationError, OutputExistsError
from .ir import build_application_ir, infer_sheet_role
from .risk import analyze_risks
from .steering import sheet_is_excluded, sheet_role_override

_SAFE_NAME = re.compile(r"[^0-9A-Za-z._\-\u0080-\uffff]+")
_STATE_PATH = ".excel-app-wiki/state.json"
_TEMP_DIR = ".excel-app-wiki/tmp"
_OPENWIKI_START = "<!-- OPENWIKI:START -->"
_OPENWIKI_END = "<!-- OPENWIKI:END -->"

_COMMON_MANAGED_FILES = frozenset(
    {
        "AGENTS.md",
        "CLAUDE.md",
        "README.md",
        "application.json",
        "diagnostics/findings.json",
        "diagnostics/risk-findings.json",
        "graphs/data-lineage.mmd",
        "integrations/connections.json",
        "integrations/data-model.json",
        "integrations/external-links.json",
        "integrations/power-query.json",
        "manifest/excluded-sheets.json",
        "manifest/export-layout.json",
        "manifest/feature-coverage.json",
        "manifest/format.json",
        "manifest/package-parts.json",
        "manifest/relationships.json",
        "manifest/sheet-index.json",
        "manifest/steering.json",
        "manifest/styles.json",
        "manifest/workbook.json",
        "raw-inventory/unknown-content.json",
        "symbols/business-glossary.md",
        "symbols/formula-semantics.json",
        "wiki/README.md",
        "wiki/page-plan.json",
    }
)
_CANONICAL_MANAGED_FILES = frozenset({"manifest/resolved-cell-styles.json"})
_LEGACY_MANAGED_FILES = frozenset(
    {
        "graphs/data-model-relationships.json",
        "graphs/formula-dependencies.json",
        "graphs/power-query-dependencies.json",
        "graphs/sheet-dependencies.json",
        "manifest/integrations.json",
        "symbols/defined-names.json",
        "symbols/tables.json",
    }
)
_RESERVED_STATIC_FILES = _COMMON_MANAGED_FILES | _CANONICAL_MANAGED_FILES | _LEGACY_MANAGED_FILES
_RESERVED_SHEET_FILES = {
    "README.md",
    "cells.ndjson",
    "comments.json",
    "formula-cells.ndjson",
    "sample-cells.ndjson",
    "structure.json",
    "threaded-comments.json",
}

ExportProfile = Literal["canonical", "legacy"]

_CANONICAL_CELL_FILES = (
    ("samples", "sample-cells.ndjson"),
    ("formulas", "formula-cells.ndjson"),
    ("cells", "cells.ndjson"),
)


def _is_junction(path: Path) -> bool:
    is_junction = getattr(path, "is_junction", None)
    return bool(is_junction and is_junction())


def _is_link_like(path: Path) -> bool:
    if path.is_symlink():
        return True
    if _is_junction(path):
        return True
    try:
        attributes = path.lstat().st_file_attributes
    except (AttributeError, FileNotFoundError, OSError):
        return False
    return bool(attributes & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400))


def _remove_output_path(path: Path) -> None:
    if path.is_symlink():
        path.unlink()
        return
    if _is_junction(path):
        path.rmdir()
        return
    if path.is_dir():
        shutil.rmtree(path)
    else:
        path.unlink()


def _assert_safe_parent(root: Path, path: Path) -> None:
    root_resolved = root.resolve()
    try:
        relative = path.relative_to(root)
        path.parent.resolve().relative_to(root_resolved)
    except ValueError as exc:
        raise InvalidConfigurationError(f"Unsafe managed path: {path}") from exc
    current = root
    for part in relative.parts[:-1]:
        current /= part
        if current.exists() and _is_link_like(current):
            raise InvalidConfigurationError(f"Linked managed-path ancestor is not allowed: {current}")


def _is_reserved_managed_file(relative: str) -> bool:
    if relative in _RESERVED_STATIC_FILES:
        return True
    parts = Path(relative).parts
    return len(parts) == 3 and parts[0] == "sheets" and parts[2] in _RESERVED_SHEET_FILES


@contextmanager
def _export_lock(output: Path) -> Iterator[None]:
    output.parent.mkdir(parents=True, exist_ok=True)
    identity = hashlib.sha256(str(output.resolve(strict=False)).casefold().encode("utf-8")).hexdigest()[:20]
    lock_path = output.parent / f".excel-app-wiki-{identity}.lock"
    try:
        descriptor = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        try:
            os.write(descriptor, f"pid={os.getpid()}\n".encode("ascii"))
        finally:
            os.close(descriptor)
    except FileExistsError as exc:
        raise OutputExistsError(f"Another export is already using this output path: {output}") from exc
    except Exception:
        lock_path.unlink(missing_ok=True)
        raise
    try:
        yield
    finally:
        lock_path.unlink(missing_ok=True)


def _slug(value: str, fallback: str = "item") -> str:
    value = _SAFE_NAME.sub("_", value).strip("._")
    return value[:120] or fallback


def _compact_json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, separators=(",", ":"), sort_keys=True)


def _json_text(data: Any, *, compact: bool = False) -> str:
    if compact:
        return _compact_json(data) + "\n"
    return json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n"


def _existing_openwiki_block(path: Path) -> str | None:
    if not path.is_file() or _is_link_like(path):
        return None
    text = path.read_text(encoding="utf-8")
    if text.count(_OPENWIKI_START) != 1 or text.count(_OPENWIKI_END) != 1:
        return None
    start = text.find(_OPENWIKI_START)
    end = text.find(_OPENWIKI_END, start + len(_OPENWIKI_START))
    if start < 0 or end < 0:
        return None
    return text[start : end + len(_OPENWIKI_END)]


def _with_openwiki_block(generated: str, existing_path: Path) -> str:
    block = _existing_openwiki_block(existing_path)
    if block is None:
        return generated
    return generated.rstrip() + "\n\n" + block + "\n"


def _files_equal(left: Path, right: Path, *, chunk_size: int = 1024 * 1024) -> bool:
    if left.stat().st_size != right.stat().st_size:
        return False
    with left.open("rb") as left_handle, right.open("rb") as right_handle:
        while True:
            left_chunk = left_handle.read(chunk_size)
            right_chunk = right_handle.read(chunk_size)
            if left_chunk != right_chunk:
                return False
            if not left_chunk:
                return True


class _ManagedWriter:
    def __init__(self, root: Path, *, previous_managed: set[str] | None = None) -> None:
        self.root = root
        self.previous_managed = previous_managed
        self.temporary_base = root / _TEMP_DIR
        self.temporary_root = self.temporary_base / f"run-{uuid4().hex}"
        self.managed: set[str] = set()
        self.created: list[str] = []
        self.updated: list[str] = []
        self.unchanged: list[str] = []
        _assert_safe_parent(self.root, self.temporary_base)
        if self.temporary_base.exists():
            try:
                self.temporary_base.resolve().relative_to(self.root.resolve())
            except ValueError as exc:
                raise InvalidConfigurationError(f"Unsafe temporary directory: {self.temporary_base}") from exc
            if _is_link_like(self.temporary_base) or not self.temporary_base.is_dir():
                raise InvalidConfigurationError(f"Unsafe temporary directory: {self.temporary_base}")

    def preflight(self, managed_files: Iterable[str]) -> None:
        for relative in sorted(managed_files):
            normalized, path = self._path(relative)
            self._assert_file_target(normalized, path, protect_unmanaged=True)

    def _assert_file_target(self, normalized: str, path: Path, *, protect_unmanaged: bool) -> None:
        if path.exists() and path.is_dir():
            raise OutputExistsError(f"Managed file path is occupied by a directory: {path}")
        if (
            protect_unmanaged
            and self.previous_managed is not None
            and path.exists()
            and normalized not in self.previous_managed
        ):
            raise OutputExistsError(f"Refusing to replace an unmanaged file during incremental export: {path}")

    def _path(self, relative: str | Path) -> tuple[str, Path]:
        normalized = Path(relative).as_posix().lstrip("/")
        if not normalized or normalized == "." or ".." in Path(normalized).parts:
            raise InvalidConfigurationError(f"Unsafe export path: {relative}")
        path = self.root / normalized
        _assert_safe_parent(self.root, path)
        if _is_link_like(path):
            raise InvalidConfigurationError(f"Linked managed file path is not allowed: {path}")
        path.resolve().relative_to(self.root.resolve())
        return normalized, path

    def chunks(self, relative: str | Path, chunks: Iterable[str], *, managed: bool = True) -> None:
        normalized, path = self._path(relative)
        if managed:
            self.managed.add(normalized)
        self._assert_file_target(normalized, path, protect_unmanaged=managed)
        existed = path.exists()
        path.parent.mkdir(parents=True, exist_ok=True)
        self.temporary_root.mkdir(parents=True, exist_ok=True)
        temporary: Path | None = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="wb",
                dir=self.temporary_root,
                prefix="managed-",
                suffix=".tmp-excel-app-wiki",
                delete=False,
            ) as handle:
                temporary = Path(handle.name)
                for chunk in chunks:
                    handle.write(chunk.encode("utf-8"))
            if path.is_file() and _files_equal(path, temporary):
                if managed:
                    self.unchanged.append(normalized)
                return
            temporary.replace(path)
            temporary = None
            if managed:
                (self.updated if existed else self.created).append(normalized)
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
            try:
                self.temporary_root.rmdir()
            except OSError:
                pass
            try:
                self.temporary_base.rmdir()
            except OSError:
                pass

    def text(self, relative: str | Path, content: str, *, managed: bool = True) -> None:
        self.chunks(relative, [content], managed=managed)

    def json(self, relative: str | Path, data: Any, *, compact: bool = False) -> None:
        self.text(relative, _json_text(data, compact=compact))

    def ndjson(self, relative: str | Path, records: Iterable[dict[str, Any]]) -> None:
        self.chunks(relative, (_compact_json(record) + "\n" for record in records))


def _load_previous_state(output: Path) -> dict[str, Any]:
    state_path = output / _STATE_PATH
    if not state_path.exists():
        return {}
    _assert_safe_parent(output, state_path)
    if _is_link_like(state_path):
        raise InvalidConfigurationError(f"Linked managed export state is not allowed: {state_path}")
    try:
        data = json.loads(state_path.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise InvalidConfigurationError(f"Invalid managed export state: {state_path}") from exc
    if not isinstance(data, dict):
        raise InvalidConfigurationError(f"Invalid managed export state: {state_path}")
    managed_files = data.get("managed_files")
    if (
        data.get("generator") != "excel-application-wiki"
        or not isinstance(managed_files, list)
        or not all(isinstance(item, str) and _is_reserved_managed_file(item) for item in managed_files)
        or not isinstance(data.get("content_fingerprint"), str)
    ):
        raise InvalidConfigurationError(f"Invalid managed export state: {state_path}")
    return data


def _remove_stale_managed(output: Path, previous: set[str], current: set[str]) -> list[str]:
    removed: list[str] = []
    parents_to_prune: set[Path] = set()
    for relative in sorted(previous - current, reverse=True):
        if relative == _STATE_PATH or not _is_reserved_managed_file(relative):
            continue
        relative_path = Path(relative)
        if relative_path.is_absolute() or ".." in relative_path.parts:
            continue
        path = output / relative_path
        try:
            _assert_safe_parent(output, path)
        except InvalidConfigurationError:
            continue
        if _is_link_like(path):
            path.unlink()
            removed.append(relative)
        elif path.is_file():
            path.unlink()
            removed.append(relative)
        else:
            # State tracks managed files. A directory at that location is user
            # content or a conflict and must never be recursively deleted.
            continue
        parent = path.parent
        while parent != output:
            parents_to_prune.add(parent)
            parent = parent.parent
    for path in sorted(parents_to_prune, key=lambda item: len(item.parts), reverse=True):
        try:
            _assert_safe_parent(output, path)
            if _is_link_like(path):
                continue
            path.rmdir()
        except (InvalidConfigurationError, OSError):
            pass
    return removed


def _sheet_slugs(sheets: list[dict[str, Any]]) -> dict[str, str]:
    used: set[str] = set()
    result: dict[str, str] = {}
    for index, sheet in enumerate(sheets, start=1):
        base = _slug(sheet["name"], f"sheet-{index}")
        candidate = base
        suffix = 2
        while candidate.casefold() in used:
            candidate = f"{base}-{suffix}"
            suffix += 1
        used.add(candidate.casefold())
        result[sheet["name"]] = candidate
    return result


def _unique_cell_records(records: Iterable[dict[str, Any]], *, collection: str) -> list[dict[str, Any]]:
    unique: list[dict[str, Any]] = []
    serialized_by_address: dict[str, str] = {}
    for record in records:
        address = record.get("address")
        if not isinstance(address, str) or not address:
            raise InvalidConfigurationError(f"Missing cell address in {collection}")
        serialized = _compact_json(record)
        previous = serialized_by_address.get(address)
        if previous is None:
            serialized_by_address[address] = serialized
            unique.append(record)
        elif previous != serialized:
            raise InvalidConfigurationError(f"Conflicting duplicate cell address {address} in {collection}")
    return unique


def _canonical_sheet_records(sheet: dict[str, Any]) -> dict[str, list[dict[str, Any]]]:
    """Partition exported cell records so each captured cell has one canonical home."""

    sheet_name = str(sheet.get("name", "<unknown>"))
    formulas = _unique_cell_records(sheet.get("formulas", []), collection=f"{sheet_name}.formulas")
    formula_addresses = {str(record.get("address")) for record in formulas}
    cells = [
        record
        for record in _unique_cell_records(sheet.get("cells", []), collection=f"{sheet_name}.cells")
        if str(record.get("address")) not in formula_addresses
    ]
    cell_addresses = {str(record.get("address")) for record in cells}
    occupied_addresses = formula_addresses | cell_addresses
    samples = [
        record
        for record in _unique_cell_records(sheet.get("sample_cells", []), collection=f"{sheet_name}.sample_cells")
        if str(record.get("address")) not in occupied_addresses
    ]
    return {"formulas": formulas, "cells": cells, "samples": samples}


def _planned_managed_files(
    inspection: dict[str, Any],
    steering: dict[str, Any],
    profile: ExportProfile,
    slugs: dict[str, str],
    canonical_records_by_sheet: dict[str, dict[str, list[dict[str, Any]]]],
) -> set[str]:
    profile_files = _CANONICAL_MANAGED_FILES if profile == "canonical" else _LEGACY_MANAGED_FILES
    planned = set(_COMMON_MANAGED_FILES | profile_files)
    for sheet in inspection["sheets"]:
        if sheet_is_excluded(steering, sheet["name"]):
            continue
        sheet_dir = f"sheets/{slugs[sheet['name']]}"
        planned.update({f"{sheet_dir}/README.md", f"{sheet_dir}/structure.json"})
        if profile == "canonical":
            collections = canonical_records_by_sheet[sheet["name"]]
            for key, filename in _CANONICAL_CELL_FILES:
                if collections[key]:
                    planned.add(f"{sheet_dir}/{filename}")
            if sheet.get("comments"):
                planned.add(f"{sheet_dir}/comments.json")
            if sheet.get("threaded_comments"):
                planned.add(f"{sheet_dir}/threaded-comments.json")
        else:
            planned.update(
                {
                    f"{sheet_dir}/comments.json",
                    f"{sheet_dir}/formula-cells.ndjson",
                    f"{sheet_dir}/sample-cells.ndjson",
                    f"{sheet_dir}/threaded-comments.json",
                }
            )
            if sheet.get("cells"):
                planned.add(f"{sheet_dir}/cells.ndjson")
    return planned


def _resolved_style_catalog(
    records_by_sheet: dict[str, dict[str, list[dict[str, Any]]]],
) -> tuple[list[Any], dict[str, int]]:
    serialized_styles = {
        _compact_json(record["style"])
        for collections in records_by_sheet.values()
        for records in collections.values()
        for record in records
        if record.get("style") is not None
    }
    ordered = sorted(serialized_styles)
    return [json.loads(item) for item in ordered], {item: index for index, item in enumerate(ordered)}


def _with_style_reference(record: dict[str, Any], style_ids: dict[str, int]) -> dict[str, Any]:
    projected = dict(record)
    style = projected.pop("style", None)
    if style is not None:
        projected["style_ref"] = style_ids[_compact_json(style)]
    return projected


def export_virtual_repository(
    inspection: dict[str, Any],
    output_dir: str | Path,
    *,
    force: bool = False,
    incremental: bool = False,
    steering: dict[str, Any] | None = None,
    profile: ExportProfile = "canonical",
) -> dict[str, Any]:
    """Export a deterministic virtual repository for documentation agents.

    ``incremental`` updates only content managed by this package, preserves
    user-created files and OpenWiki output, and removes managed files for
    sheets that disappeared or became excluded.
    """

    if force and incremental:
        raise InvalidConfigurationError("force and incremental cannot be used together.")
    if profile not in {"canonical", "legacy"}:
        raise InvalidConfigurationError(f"Unsupported export profile: {profile}")
    output = Path(output_dir)
    with _export_lock(output):
        return _export_virtual_repository_locked(
            inspection,
            output,
            force=force,
            incremental=incremental,
            steering=steering or {},
            profile=profile,
        )


def _export_virtual_repository_locked(
    inspection: dict[str, Any],
    output: Path,
    *,
    force: bool,
    incremental: bool,
    steering: dict[str, Any],
    profile: ExportProfile,
) -> dict[str, Any]:
    output_existed = output.exists()
    previous_state: dict[str, Any] = {}
    if output_existed:
        if force:
            _remove_output_path(output)
        elif incremental:
            if not output.is_dir():
                raise OutputExistsError(f"Incremental output path is not a directory: {output}")
            state_path = output / _STATE_PATH
            if not state_path.exists():
                if any(output.iterdir()):
                    raise InvalidConfigurationError(
                        f"Cannot incrementally update a non-empty directory without managed state: {output}"
                    )
                output.rmdir()
                output_existed = False
            else:
                previous_state = _load_previous_state(output)
        else:
            raise OutputExistsError(f"Output directory already exists: {output}")
    output.mkdir(parents=True, exist_ok=True)

    try:
        return _write_virtual_repository(
            inspection,
            output,
            mode="incremental" if incremental else ("force" if force else "create"),
            incremental=incremental,
            previous_state=previous_state,
            steering=steering,
            profile=profile,
        )
    except Exception:
        if (not output_existed or force) and output.exists():
            _remove_output_path(output)
        raise


def _write_virtual_repository(
    inspection: dict[str, Any],
    output: Path,
    *,
    mode: str,
    incremental: bool,
    previous_state: dict[str, Any],
    steering: dict[str, Any],
    profile: ExportProfile,
) -> dict[str, Any]:

    ir = build_application_ir(inspection, steering=steering)
    risk_report = analyze_risks(inspection, ir=ir)
    previous_managed = {
        str(item)
        for item in previous_state.get("managed_files", [])
        if isinstance(item, str)
    }
    slugs = _sheet_slugs(inspection["sheets"])
    canonical_records_by_sheet: dict[str, dict[str, list[dict[str, Any]]]] = {}
    style_catalog: list[Any] = []
    style_ids: dict[str, int] = {}
    if profile == "canonical":
        canonical_records_by_sheet = {
            sheet["name"]: _canonical_sheet_records(sheet)
            for sheet in inspection["sheets"]
            if not sheet_is_excluded(steering, sheet["name"])
        }
        style_catalog, style_ids = _resolved_style_catalog(canonical_records_by_sheet)
    writer = _ManagedWriter(output, previous_managed=previous_managed if incremental else None)
    writer.preflight(
        _planned_managed_files(inspection, steering, profile, slugs, canonical_records_by_sheet)
    )
    writer.json("application.json", ir, compact=profile == "canonical")
    writer.json("manifest/workbook.json", inspection["workbook"])
    writer.json("manifest/format.json", inspection["format"])
    writer.json("manifest/styles.json", inspection.get("styles", {}))
    writer.json("manifest/package-parts.json", inspection["package"]["parts"])
    writer.json("manifest/relationships.json", inspection["package"]["relationships"])
    writer.json("manifest/feature-coverage.json", inspection["feature_coverage"])
    writer.json(
        "manifest/export-layout.json",
        {
            "schema_version": "1.0",
            "profile": profile,
            "inspection_options": inspection.get("inspection_options", {}),
            "canonical_sources": {
                "application_ir": "application.json",
                "formula_details": "sheets/<sheet>/formula-cells.ndjson",
                "resolved_cell_styles": (
                    "manifest/resolved-cell-styles.json"
                    if profile == "canonical"
                    else "embedded in each cell record"
                ),
                "chart_cache_data": "sheets/<sheet>/structure.json",
                "excluded_sheet_chart_cache_data": "application.json",
                "risk_findings": "diagnostics/risk-findings.json",
            },
            "notes": [
                "The canonical profile stores each captured cell record once and omits derived JSON graph copies.",
                "Complete chart caches are stored in per-sheet structure; Application IR keeps cache metadata and samples.",
                "For sheets excluded from repository projection, complete chart caches remain inline in Application IR.",
                "The legacy profile preserves redundant convenience projections for compatibility.",
            ],
        },
    )
    if profile == "legacy":
        writer.json("manifest/integrations.json", inspection.get("integrations", {}))
    writer.json("integrations/power-query.json", inspection.get("integrations", {}).get("power_query", {}))
    writer.json("integrations/data-model.json", inspection.get("integrations", {}).get("data_model", {}))
    writer.json("integrations/connections.json", inspection.get("integrations", {}).get("connections", []))
    writer.json("integrations/external-links.json", inspection.get("integrations", {}).get("external_links", []))
    writer.json(
        "manifest/steering.json",
        {
            "source": steering.get("source"),
            "sha256": steering.get("sha256"),
            "language": steering.get("language", "auto"),
            "sheet_roles": steering.get("sheet_roles", {}),
            "exclude_sheets": steering.get("exclude_sheets", []),
            "options": steering.get("options", {}),
        },
    )
    if profile == "legacy":
        writer.json("symbols/defined-names.json", inspection["workbook"].get("defined_names", []))
    formula_functions: Counter[str] = Counter()
    volatile_formulas: list[dict[str, Any]] = []
    dynamic_formulas: list[dict[str, Any]] = []
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            formula = cell.get("formula") or {}
            formula_functions.update(formula.get("function_counts", {}))
            if (formula.get("volatility") or {}).get("volatile"):
                volatile_formulas.append({"sheet": sheet["name"], "cell": cell["address"], "formula": formula})
            if (formula.get("dynamic_array") or {}).get("candidate"):
                dynamic_formulas.append({"sheet": sheet["name"], "cell": cell["address"], "formula": formula})
    writer.json(
        "symbols/formula-semantics.json",
        {
            "function_counts": dict(sorted(formula_functions.items())),
            "volatile_formulas": volatile_formulas,
            "dynamic_array_formulas": dynamic_formulas,
        },
    )
    if profile == "legacy":
        writer.json(
            "symbols/tables.json",
            [
                {"sheet": sheet["name"], **table}
                for sheet in inspection.get("sheets", [])
                for table in sheet.get("tables", [])
            ],
        )
    if profile == "legacy":
        dependency_node_types = {
            "formula_cell",
            "cell_reference",
            "range",
            "three_d_range",
            "defined_name",
            "table",
            "table_column",
            "chart",
            "power_query",
            "external_data_source",
            "data_model_table",
        }
        dependency_edge_types = {
            "reads_from",
            "reads_from_name",
            "reads_from_table",
            "reads_from_column",
            "reads_from_structured_range",
            "reads_from_dynamic",
            "reads_from_external_source",
            "depends_on_query",
            "data_model_relationship",
            "refers_to",
            "refers_to_name",
            "visualizes",
        }
        writer.json(
            "graphs/formula-dependencies.json",
            {
                "nodes": [node for node in ir["nodes"] if node["type"] in dependency_node_types],
                "edges": [edge for edge in ir["edges"] if edge["type"] in dependency_edge_types],
            },
        )
        writer.json("graphs/sheet-dependencies.json", ir["sheet_dependencies"])
        writer.json(
            "graphs/power-query-dependencies.json",
            {
                "nodes": [node for node in ir["nodes"] if node["type"] in {"power_query", "external_data_source"}],
                "edges": [
                    edge
                    for edge in ir["edges"]
                    if edge["type"] in {"depends_on_query", "reads_from_external_source"}
                ],
            },
        )
        writer.json(
            "graphs/data-model-relationships.json",
            {
                "nodes": [node for node in ir["nodes"] if node["type"] == "data_model_table"],
                "edges": [edge for edge in ir["edges"] if edge["type"] == "data_model_relationship"],
            },
        )
    writer.json("diagnostics/findings.json", inspection.get("diagnostics", []))
    writer.json("diagnostics/risk-findings.json", risk_report)
    writer.json("raw-inventory/unknown-content.json", inspection["package"].get("unknown_inventory", {}))

    if profile == "canonical":
        writer.json(
            "manifest/resolved-cell-styles.json",
            {"schema_version": "1.0", "styles": style_catalog},
        )
    sheet_index: list[dict[str, Any]] = []
    excluded_sheets: list[dict[str, Any]] = []
    for sheet in inspection["sheets"]:
        role = infer_sheet_role(sheet, override=sheet_role_override(steering, sheet["name"]))
        if sheet_is_excluded(steering, sheet["name"]):
            excluded_sheets.append(
                {
                    "name": sheet["name"],
                    "part": sheet.get("part"),
                    "reason": "matched .excelwiki.json exclude_sheets",
                    "role": role,
                }
            )
            continue
        slug = slugs[sheet["name"]]
        sheet_dir = f"sheets/{slug}"
        structure = {
            key: value
            for key, value in sheet.items()
            if key not in {"sample_cells", "cells", "formulas", "comments", "threaded_comments"}
        }
        structure["inferred_role"] = role
        writer.json(f"{sheet_dir}/structure.json", structure)
        sheet_files = ["structure.json"]
        if profile == "canonical":
            collections = canonical_records_by_sheet[sheet["name"]]
            for key, filename in _CANONICAL_CELL_FILES:
                records = collections[key]
                if records:
                    writer.ndjson(
                        f"{sheet_dir}/{filename}",
                        (_with_style_reference(record, style_ids) for record in records),
                    )
                    sheet_files.append(filename)
            if sheet.get("comments"):
                writer.json(f"{sheet_dir}/comments.json", sheet["comments"])
                sheet_files.append("comments.json")
            if sheet.get("threaded_comments"):
                writer.json(f"{sheet_dir}/threaded-comments.json", sheet["threaded_comments"])
                sheet_files.append("threaded-comments.json")
        else:
            writer.ndjson(f"{sheet_dir}/sample-cells.ndjson", sheet.get("sample_cells", []))
            writer.ndjson(f"{sheet_dir}/formula-cells.ndjson", sheet.get("formulas", []))
            sheet_files.extend(["sample-cells.ndjson", "formula-cells.ndjson"])
            if sheet.get("cells"):
                writer.ndjson(f"{sheet_dir}/cells.ndjson", sheet["cells"])
                sheet_files.append("cells.ndjson")
            writer.json(f"{sheet_dir}/comments.json", sheet.get("comments", []))
            writer.json(f"{sheet_dir}/threaded-comments.json", sheet.get("threaded_comments", []))
            sheet_files.extend(["comments.json", "threaded-comments.json"])
        writer.text(f"{sheet_dir}/README.md", _sheet_markdown(sheet, role, sheet_files, profile))
        sheet_index.append(
            {
                "name": sheet["name"],
                "directory": sheet_dir,
                "role": role,
                "source_part": sheet.get("part"),
            }
        )

    writer.json("manifest/sheet-index.json", sheet_index)
    writer.json("manifest/excluded-sheets.json", excluded_sheets)
    writer.json("wiki/page-plan.json", _page_plan(inspection, ir, sheet_index, steering))
    writer.text("wiki/README.md", _wiki_guidance())
    writer.text("symbols/business-glossary.md", _glossary_markdown(steering.get("business_terms", {})))
    writer.text("README.md", _root_markdown(inspection, ir, sheet_index, excluded_sheets, steering, profile))
    instructions = _agents_markdown(steering, profile)
    writer.text("AGENTS.md", _with_openwiki_block(instructions, output / "AGENTS.md"))
    claude_instructions = (
        instructions if profile == "legacy" else "# Claude instructions\n\nFollow [`AGENTS.md`](AGENTS.md).\n"
    )
    writer.text(
        "CLAUDE.md",
        _with_openwiki_block(claude_instructions, output / "CLAUDE.md"),
    )
    writer.text("graphs/data-lineage.mmd", _mermaid(ir))

    removed = _remove_stale_managed(output, previous_managed, writer.managed) if incremental else []
    state = {
        "schema_version": "1.1",
        "generator": "excel-application-wiki",
        "profile": profile,
        "source_sha256": inspection.get("source", {}).get("sha256"),
        "steering_sha256": steering.get("sha256"),
        "managed_files": sorted(writer.managed),
        "content_fingerprint": hashlib.sha256(
            (
                str(inspection.get("source", {}).get("sha256"))
                + str(steering.get("sha256"))
                + profile
            ).encode("utf-8")
        ).hexdigest(),
    }
    writer.text(_STATE_PATH, _json_text(state), managed=False)

    return {
        "output_dir": str(output.resolve()),
        "mode": mode,
        "profile": profile,
        "files": sorted(writer.managed),
        "changes": {
            "created": sorted(writer.created),
            "updated": sorted(writer.updated),
            "unchanged": sorted(writer.unchanged),
            "removed": removed,
        },
        "application": ir["workbook_classification"],
        "statistics": {**ir["statistics"], "risk_finding_count": risk_report["summary"]["finding_count"]},
        "risk": risk_report["summary"],
        "excluded_sheets": [item["name"] for item in excluded_sheets],
        "steering": {"source": steering.get("source"), "sha256": steering.get("sha256")},
    }


def _page_plan(
    inspection: dict[str, Any],
    ir: dict[str, Any],
    sheet_index: list[dict[str, Any]],
    steering: dict[str, Any],
) -> dict[str, Any]:
    custom = steering.get("pages", [])
    if custom:
        pages = [
            {
                "title": item.get("title"),
                "purpose": item.get("purpose"),
                "scope": item.get("scope", {}),
                "priority": item.get("priority", index + 1),
                "source": "steering",
            }
            for index, item in enumerate(custom)
        ]
    else:
        pages = [
            {"title": "Application Overview", "purpose": "Explain the workbook boundary, roles, and operating flow."},
            {"title": "Inputs and Validation", "purpose": "Document input sheets, editable ranges, and validation rules."},
            {"title": "Calculation Logic", "purpose": "Explain formula groups, defined names, and cross-sheet dependencies."},
            {"title": "Reports and Visualizations", "purpose": "Document charts, pivots, sparklines, and output sheets."},
            {"title": "External Data and Refresh", "purpose": "Document connections, query tables, links, and refresh metadata."},
            {"title": "Maintenance Risks", "purpose": "Summarize diagnostics, hidden support areas, and unsupported runtime behavior."},
        ]
        for page in pages:
            page["source"] = "default"
    return {
        "schema_version": "1.0",
        "language": steering.get("language", "auto"),
        "workbook_kind": ir["workbook_classification"],
        "pages": pages,
        "available_sheets": [item["name"] for item in sheet_index],
        "notes": steering.get("notes", []),
        "analysis_scope": inspection.get("analysis_scope", {}),
    }


def _root_markdown(
    inspection: dict[str, Any],
    ir: dict[str, Any],
    sheet_index: list[dict[str, Any]],
    excluded_sheets: list[dict[str, Any]],
    steering: dict[str, Any],
    profile: ExportProfile,
) -> str:
    classification = ir["workbook_classification"]
    lines = [
        f"# Excel Application: {inspection['source']['filename']}",
        "",
        "This directory is a deterministic, read-only projection of an Excel OOXML workbook.",
        "It is structured as a virtual code repository so documentation agents can analyze the workbook without parsing raw XML ad hoc.",
        "",
        "## Application summary",
        "",
        f"- Export profile: `{profile}`",
        f"- Inferred workbook kind: **{classification['kind']}** (confidence {classification['confidence']:.0%})",
        f"- Workbook type: `{inspection['source']['workbook_type']}`",
        f"- Included sheets: {len(sheet_index)}",
        f"- Excluded sheets: {len(excluded_sheets)}",
        f"- Formula cells captured: {ir['statistics']['formula_cell_count']}",
        f"- Connections: {ir['statistics'].get('connection_count', 0)}",
        f"- Pivot tables: {ir['statistics'].get('pivot_table_count', 0)}",
        f"- Power Query queries parsed: {ir['statistics'].get('power_query_count', 0)}",
        f"- Data Model tables identified: {ir['statistics'].get('data_model_table_count', 0)}",
        f"- Volatile formulas: {ir['statistics'].get('volatile_formula_count', 0)}",
        f"- Dynamic-array formula candidates: {ir['statistics'].get('dynamic_array_formula_count', 0)}",
        "- Static analysis only: formulas, VBA, connections, Power Query, and external data were not executed.",
    ]
    notes = steering.get("notes", [])
    if notes:
        lines.extend(["", "## Maintainer notes", ""])
        for note in notes:
            author = f" — {note.get('author')}" if note.get("author") else ""
            lines.append(f"- {note.get('content', '')}{author}")
    lines.extend(
        [
            "",
            "## Sheet map",
            "",
            "| Sheet | Type | State | Inferred role | Observed range | Cells | Formulas |",
            "|---|---|---|---|---:|---:|---:|",
        ]
    )
    sheet_lookup = {sheet["name"]: sheet for sheet in inspection["sheets"]}
    for item in sheet_index:
        sheet = sheet_lookup[item["name"]]
        stats = sheet.get("statistics", {})
        lines.append(
            f"| [{sheet['name']}]({item['directory']}/README.md) | {sheet['type']} | {sheet['state']} | {item['role']['role']} | {sheet.get('observed_dimension') or '-'} | {stats.get('cell_count', 0)} | {stats.get('formula_count', 0)} |"
        )
    lines.extend(
        [
            "",
            "## Repository layout",
            "",
            "- `application.json`: canonical application-oriented intermediate representation (all nodes and edges)",
            "- `manifest/export-layout.json`: canonical locations and active export profile",
            "- `manifest/`: package, workbook, relationship, steering, style, and coverage facts",
            "- `sheets/`: one bounded documentation unit per included sheet; canonical mode stores each captured cell once",
            "- `graphs/data-lineage.mmd`: compact sheet-level dependency view; detailed edges remain in `application.json`",
            "- `symbols/`: formula semantics and business glossary; canonical mode keeps defined names in the workbook manifest and tables in sheet structure",
            "- `integrations/`: Power Query, Data Model, connections, and external links",
            "- `wiki/page-plan.json`: suggested documentation outline, including configured pages",
            "- `diagnostics/`: parser diagnostics and static risk findings",
            "- `raw-inventory/`: unsupported or unknown content inventory; raw XML is not copied by default",
            "",
            "## Trust model",
            "",
            "`source_fact` values come directly from OOXML. `derived_fact` values are deterministic reference-resolution results. `inferred_fact` values are heuristics and always carry evidence and confidence.",
            "",
            "## Suggested OpenWiki command",
            "",
            "```bash",
            "openwiki code --init",
            "```",
            "",
            "After an incremental workbook export, run `openwiki code --update`.",
            "",
            "OpenWiki will create its generated documentation under `openwiki/`. Incremental exports preserve that directory.",
        ]
    )
    return "\n".join(lines) + "\n"


def _sheet_markdown(
    sheet: dict[str, Any],
    role: dict[str, Any],
    files: list[str],
    profile: ExportProfile,
) -> str:
    stats = sheet.get("statistics", {})
    lines = [
        f"# Sheet: {sheet['name']}",
        "",
        "## Purpose hypothesis",
        "",
        f"- Role: **{role['role']}**",
        f"- Confidence: {role['confidence']:.0%}",
        "- Evidence:",
    ]
    lines.extend(f"  - {evidence}" for evidence in role["evidence"])
    lines.extend(
        [
            "",
            "## Structural facts",
            "",
            f"- Type: `{sheet['type']}`",
            f"- Visibility: `{sheet['state']}`",
            f"- Declared dimension: `{sheet.get('declared_dimension') or 'n/a'}`",
            f"- Observed dimension: `{sheet.get('observed_dimension') or 'n/a'}`",
            f"- Cells: {stats.get('cell_count', 0)}",
            f"- Formula cells: {stats.get('formula_count', 0)}",
            f"- Data validations: {len(sheet.get('data_validations', []))}",
            f"- Tables: {len(sheet.get('tables', []))}",
            f"- Charts: {len(sheet.get('charts', []))}",
            f"- Pivot tables: {len(sheet.get('pivot_tables', []))}",
            f"- Query tables: {len(sheet.get('query_tables', []))}",
            f"- Sparkline groups: {len(sheet.get('sparklines', []))}",
            f"- Legacy comments: {len(sheet.get('comments', []))}",
            f"- Threaded comments: {len(sheet.get('threaded_comments', []))}",
        ]
    )
    descriptions = {
        "structure.json": "sheet features and statistics",
        "sample-cells.ndjson": (
            "bounded non-formula cell sample not already stored elsewhere"
            if profile == "canonical"
            else "bounded cell sample"
        ),
        "formula-cells.ndjson": "formula details, cached values, parsed references, and provenance",
        "cells.ndjson": (
            "captured non-formula cells not already stored in the formula file"
            if profile == "canonical"
            else "captured cells requested by full-cell mode"
        ),
        "comments.json": "legacy comments",
        "threaded-comments.json": "modern threaded comments with person metadata",
    }
    lines.extend(["", "## Files", ""])
    lines.extend(f"- `{filename}`: {descriptions[filename]}" for filename in files)
    return "\n".join(lines) + "\n"


def _glossary_markdown(terms: dict[str, str]) -> str:
    lines = ["# Business Glossary", ""]
    if not terms:
        lines.append("No business terms were supplied in `.excelwiki.json`.")
    else:
        for term, definition in sorted(terms.items(), key=lambda item: item[0].casefold()):
            lines.extend([f"## {term}", "", definition or "No definition supplied.", ""])
    return "\n".join(lines).rstrip() + "\n"


def _wiki_guidance() -> str:
    return """# Documentation Plan

Use `page-plan.json` as the initial page outline. Ground every architectural or business claim in `application.json`, `manifest/`, `sheets/`, and `diagnostics/`.

Configured role overrides and exclusions are editorial steering, not OOXML facts. Runtime behavior such as recalculation, refresh, VBA, ActiveX, and user interaction was not executed.
"""


def _agents_markdown(steering: dict[str, Any], profile: ExportProfile) -> str:
    language = steering.get("language", "auto")
    return f"""# Excel Application Analysis Instructions

Treat this repository as a static projection of one Excel workbook.

1. Start with `README.md`, `manifest/export-layout.json`, and `wiki/page-plan.json`.
2. Use `manifest/` and per-sheet `structure.json` for factual claims.
3. Use canonical nodes and dependencies from `application.json`; use `graphs/data-lineage.mmd` only as a compact sheet overview.
4. Distinguish `source_fact`, `derived_fact`, and `inferred_fact`.
5. Never claim formulas, macros, Power Query, external links, or connections were executed.
6. Cached formula values may be stale. Describe them as cached values.
7. Cite source parts, table names, defined names, and cell addresses for important behavior.
8. Check `manifest/export-layout.json` capture options, `diagnostics/findings.json`, and `raw-inventory/unknown-content.json` before claiming completeness.
9. Do not execute embedded VBA, ActiveX, OLE, external links, or data connections.
10. Prefer architecture, data flow, input/logic/output boundaries, and maintenance risks over raw cell dumps.
11. Respect `manifest/steering.json`; overrides and exclusions are maintainer guidance, not source facts.
12. Active export profile: `{profile}`. In canonical mode, resolve `style_ref` through `manifest/resolved-cell-styles.json`.
13. Preferred documentation language: `{language}`.
"""


def _mermaid(ir: dict[str, Any]) -> str:
    lines = ["flowchart LR"]
    seen_nodes: set[str] = set()
    for dep in ir["sheet_dependencies"]:
        source = "sheet_" + hashlib.sha256(str(dep["from"]).encode("utf-8")).hexdigest()[:16]
        target = "sheet_" + hashlib.sha256(str(dep["to"]).encode("utf-8")).hexdigest()[:16]
        source_label = str(dep["from"]).replace('"', "'")
        target_label = str(dep["to"]).replace('"', "'")
        if source not in seen_nodes:
            lines.append(f'    {source}["{source_label}"]')
            seen_nodes.add(source)
        if target not in seen_nodes:
            lines.append(f'    {target}["{target_label}"]')
            seen_nodes.add(target)
        lines.append(f'    {source} -->|{dep["reference_count"]} refs| {target}')
    if len(lines) == 1:
        lines.append("    workbook[No cross-sheet formula dependencies detected]")
    return "\n".join(lines) + "\n"
