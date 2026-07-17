from __future__ import annotations

import collections
import os
import re
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
from typing import Any
from urllib.parse import unquote, urlparse

from ._graph import strongly_connected_components
from .inspector import WorkbookInspector
from .models import InspectionOptions

_WORKBOOK_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm"}
_SECRET_RE = re.compile(r"(?i)(password|pwd|token|api[_-]?key|secret)=([^;&\s]+)")


@dataclass(slots=True)
class LineageOptions:
    recursive: bool = True
    max_workbooks: int = 1_000
    include_inspections: bool = False


def discover_workbooks(
    inputs: Iterable[str | Path],
    *,
    recursive: bool = True,
    max_workbooks: int = 1_000,
) -> list[Path]:
    discovered: dict[str, Path] = {}
    for value in inputs:
        path = Path(value).expanduser()
        if path.is_file() and path.suffix.lower() in _WORKBOOK_SUFFIXES:
            resolved = path.resolve()
            discovered[str(resolved)] = resolved
            continue
        if not path.is_dir():
            continue
        iterator = path.rglob("*") if recursive else path.glob("*")
        for candidate in iterator:
            if candidate.is_file() and candidate.suffix.lower() in _WORKBOOK_SUFFIXES:
                resolved = candidate.resolve()
                discovered[str(resolved)] = resolved
                if len(discovered) >= max_workbooks:
                    break
        if len(discovered) >= max_workbooks:
            break
    return [discovered[key] for key in sorted(discovered)[:max_workbooks]]


def _target_basename(target: str | None) -> str | None:
    if not target:
        return None
    value = unquote(str(target)).strip().strip("[]")
    parsed = urlparse(value)
    if parsed.scheme and parsed.path:
        value = parsed.path
    value = value.replace("\\", "/")
    name = PurePosixPath(value).name
    return name or None


def _canonical_dependency(target: str | None) -> str:
    if not target:
        return "<unknown>"
    return _SECRET_RE.sub(r"\1=<redacted>", unquote(str(target)).strip())


def _formula_dependencies(inspection: dict[str, Any]) -> list[dict[str, Any]]:
    dependencies: list[dict[str, Any]] = []
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            formula = cell.get("formula") or {}
            for reference in formula.get("references", []):
                external = reference.get("external_workbook")
                if external:
                    dependencies.append(
                        {
                            "kind": "formula_external_reference",
                            "target": external,
                            "sheet": sheet.get("name"),
                            "cell": cell.get("address"),
                            "reference": reference,
                        }
                    )
    return dependencies


def _integration_dependencies(inspection: dict[str, Any]) -> list[dict[str, Any]]:
    dependencies: list[dict[str, Any]] = []
    integrations = inspection.get("integrations", {})
    for link in integrations.get("external_links", []):
        dependencies.append(
            {
                "kind": "external_link",
                "target": link.get("external_target") or link.get("target"),
                "part": link.get("part"),
                "sheet_names": link.get("sheet_names", []),
            }
        )
    for query in integrations.get("power_query", {}).get("queries", []):
        for source in query.get("source_calls", []):
            for literal in source.get("literal_arguments", []):
                lowered = str(literal).lower()
                if lowered.endswith(tuple(_WORKBOOK_SUFFIXES)) or source.get("function") == "Excel.Workbook":
                    dependencies.append(
                        {
                            "kind": "power_query_source",
                            "target": literal,
                            "query": query.get("name"),
                            "function": source.get("function"),
                        }
                    )
    return dependencies


def _cycles(graph: dict[str, set[str]]) -> list[list[str]]:
    result: list[list[str]] = []
    for component in strongly_connected_components(graph):
        if len(component) > 1 or (component and component[0] in graph.get(component[0], set())):
            result.append(sorted(component))
    return sorted(result)


def _nearest_candidate(source: str, candidates: list[str]) -> str:
    source_dir = str(Path(source).parent)

    def rank(candidate: str) -> tuple[int, int, str]:
        try:
            common = os.path.commonpath([source_dir, str(Path(candidate).parent)])
            common_depth = len(Path(common).parts)
        except ValueError:
            common_depth = 0
        distance = abs(len(Path(candidate).parts) - len(Path(source).parts))
        return (-common_depth, distance, candidate)

    return sorted(candidates, key=rank)[0]


def build_repository_lineage(
    inputs: Iterable[str | Path],
    *,
    options: LineageOptions | None = None,
    inspection_options: InspectionOptions | None = None,
) -> dict[str, Any]:
    options = options or LineageOptions()
    input_list = [str(item) for item in inputs]
    files = discover_workbooks(
        input_list,
        recursive=options.recursive,
        max_workbooks=options.max_workbooks,
    )
    inspect_options = inspection_options or InspectionOptions(include_cells="none")
    inspections: dict[str, dict[str, Any]] = {}
    errors: list[dict[str, Any]] = []
    for path in files:
        try:
            inspections[str(path)] = WorkbookInspector(path, options=inspect_options).inspect()
        except Exception as exc:  # repository analysis should continue past one malformed workbook
            errors.append({"path": str(path), "error": str(exc), "type": type(exc).__name__})

    by_basename: dict[str, list[str]] = collections.defaultdict(list)
    for path in inspections:
        by_basename[Path(path).name.casefold()].append(path)

    nodes: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    unresolved: list[dict[str, Any]] = []
    graph: dict[str, set[str]] = collections.defaultdict(set)
    external_node_ids: set[str] = set()
    for path, inspection in inspections.items():
        node_id = f"workbook:{path}"
        nodes.append(
            {
                "id": node_id,
                "type": "workbook",
                "name": Path(path).name,
                "path": path,
                "sha256": inspection.get("source", {}).get("sha256"),
                "sheet_count": len(inspection.get("sheets", [])),
                "status": inspection.get("status"),
            }
        )
        dependencies = [*_formula_dependencies(inspection), *_integration_dependencies(inspection)]
        for dependency in dependencies:
            raw_target = dependency.get("target")
            basename = _target_basename(raw_target)
            candidates = by_basename.get(str(basename).casefold(), []) if basename else []
            target_path: str | None = None
            resolution = "unresolved"
            if len(candidates) == 1:
                target_path = candidates[0]
                resolution = "basename"
            elif len(candidates) > 1:
                target_path = _nearest_candidate(path, candidates)
                resolution = "ambiguous_basename_nearest"
            if target_path:
                target_id = f"workbook:{target_path}"
                graph[node_id].add(target_id)
                edges.append(
                    {
                        "from": node_id,
                        "to": target_id,
                        "type": "depends_on_workbook",
                        "resolution": resolution,
                        "evidence": dependency,
                    }
                )
                continue
            canonical = _canonical_dependency(raw_target)
            target_id = f"external:{canonical}"
            if target_id not in external_node_ids:
                external_node_ids.add(target_id)
                nodes.append(
                    {
                        "id": target_id,
                        "type": "external_dependency",
                        "name": basename or canonical,
                        "target": canonical,
                    }
                )
            edges.append(
                {
                    "from": node_id,
                    "to": target_id,
                    "type": "depends_on_external",
                    "resolution": "unresolved",
                    "evidence": dependency,
                }
            )
            unresolved.append({"source": path, **dependency, "canonical_target": canonical})

    cycles = _cycles(graph)
    result: dict[str, Any] = {
        "schema_version": "1.0",
        "inputs": input_list,
        "options": {
            "recursive": options.recursive,
            "max_workbooks": options.max_workbooks,
        },
        "statistics": {
            "discovered_workbook_count": len(files),
            "analyzed_workbook_count": len(inspections),
            "failed_workbook_count": len(errors),
            "node_count": len(nodes),
            "edge_count": len(edges),
            "resolved_edge_count": sum(1 for item in edges if item["type"] == "depends_on_workbook"),
            "unresolved_edge_count": len(unresolved),
            "cycle_count": len(cycles),
            "truncated": len(files) >= options.max_workbooks,
        },
        "nodes": nodes,
        "edges": edges,
        "unresolved_dependencies": unresolved,
        "cycles": cycles,
        "errors": errors,
        "analysis_scope": {
            "static_only": True,
            "resolution_methods": ["exact local basename", "nearest-directory heuristic"],
            "external_targets_fetched": False,
        },
    }
    if options.include_inspections:
        result["inspections"] = inspections
    return result
