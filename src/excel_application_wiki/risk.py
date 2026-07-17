from __future__ import annotations

import collections
import hashlib
import json
from dataclasses import dataclass
from typing import Any, Literal

from ._graph import strongly_connected_components as _strongly_connected_components
from .formula import analyze_formula, formula_fingerprint
from .formula_ast import walk_ast
from .ir import build_application_ir

RiskPackName = Literal["standard", "strict", "audit"]


@dataclass(slots=True)
class RiskOptions:
    pack: RiskPackName = "standard"
    max_findings: int = 10_000
    minimum_formula_run: int = 3
    inconsistent_dominance: float = 0.6


_PACK_SEVERITY: dict[str, dict[str, str]] = {
    "standard": {
        "HARDCODED_CONSTANT": "info",
        "INCONSISTENT_FORMULA": "warning",
        "HIDDEN_LOGIC": "warning",
        "VERY_HIDDEN_SHEET": "warning",
        "MISSING_FORMULA_CACHE": "info",
        "MANUAL_CALCULATION": "warning",
        "BROKEN_REFERENCE": "error",
        "CIRCULAR_DEPENDENCY": "error",
        "VOLATILE_FORMULA": "info",
        "DYNAMIC_REFERENCE": "warning",
        "EXTERNAL_DEPENDENCY": "warning",
        "SAVED_CREDENTIAL_SIGNAL": "error",
    },
    "strict": {
        "HARDCODED_CONSTANT": "warning",
        "INCONSISTENT_FORMULA": "error",
        "HIDDEN_LOGIC": "error",
        "VERY_HIDDEN_SHEET": "error",
        "MISSING_FORMULA_CACHE": "warning",
        "MANUAL_CALCULATION": "error",
        "BROKEN_REFERENCE": "error",
        "CIRCULAR_DEPENDENCY": "error",
        "VOLATILE_FORMULA": "warning",
        "DYNAMIC_REFERENCE": "error",
        "EXTERNAL_DEPENDENCY": "error",
        "SAVED_CREDENTIAL_SIGNAL": "error",
    },
    "audit": {
        "HARDCODED_CONSTANT": "info",
        "INCONSISTENT_FORMULA": "warning",
        "HIDDEN_LOGIC": "warning",
        "VERY_HIDDEN_SHEET": "warning",
        "MISSING_FORMULA_CACHE": "info",
        "MANUAL_CALCULATION": "warning",
        "BROKEN_REFERENCE": "error",
        "CIRCULAR_DEPENDENCY": "error",
        "VOLATILE_FORMULA": "info",
        "DYNAMIC_REFERENCE": "warning",
        "EXTERNAL_DEPENDENCY": "warning",
        "SAVED_CREDENTIAL_SIGNAL": "error",
    },
}


def _severity(options: RiskOptions, rule_id: str) -> str:
    return _PACK_SEVERITY[options.pack].get(rule_id, "warning")


def _stable_id(rule_id: str, location: dict[str, Any], title: str) -> str:
    payload = json.dumps(
        {"rule_id": rule_id, "location": location, "title": title},
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    )
    return f"{rule_id.lower()}:{hashlib.sha256(payload.encode('utf-8')).hexdigest()[:16]}"


def _finding(
    rule_id: str,
    severity: str,
    title: str,
    description: str,
    *,
    location: dict[str, Any] | None = None,
    evidence: dict[str, Any] | list[Any] | None = None,
    remediation: str | None = None,
    confidence: str = "high",
) -> dict[str, Any]:
    normalized_location = location or {}
    return {
        "id": _stable_id(rule_id, normalized_location, title),
        "rule_id": rule_id,
        "severity": severity,
        "title": title,
        "description": description,
        "location": normalized_location,
        "evidence": evidence or {},
        "remediation": remediation,
        "confidence": confidence,
        "source_kind": "derived_fact",
    }


def _formula_analysis(cell: dict[str, Any], sheet_name: str) -> dict[str, Any]:
    formula = cell.get("formula") or {}
    if formula.get("ast"):
        return formula
    text = formula.get("effective_text") or formula.get("raw_text") or ""
    return analyze_formula(text, current_sheet=sheet_name).as_dict()


def _hardcoded_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    ignored = {0.0, 1.0, 100.0}
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            formula = cell.get("formula") or {}
            analysis = _formula_analysis(cell, sheet["name"])
            root = (analysis.get("ast") or {}).get("root")
            numbers: list[int | float] = []
            for node in walk_ast(root):
                if node.get("type") == "number" and isinstance(node.get("value"), int | float):
                    value = float(node["value"])
                    if value not in ignored:
                        numbers.append(node["value"])
            if not numbers or (isinstance(root, dict) and root.get("type") in {"number", "array_constant"}):
                continue
            findings.append(
                _finding(
                    "HARDCODED_CONSTANT",
                    _severity(options, "HARDCODED_CONSTANT"),
                    "Formula contains hard-coded numeric assumptions",
                    f"{sheet['name']}!{cell['address']} contains numeric literals that may encode business assumptions.",
                    location={"sheet": sheet["name"], "cell": cell["address"]},
                    evidence={
                        "constants": numbers[:20],
                        "formula": formula.get("effective_text") or formula.get("raw_text"),
                    },
                    remediation="Move material assumptions to documented input cells or defined names.",
                    confidence="medium",
                )
            )
    return findings


def _inconsistent_formula_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for sheet in inspection.get("sheets", []):
        by_column: dict[int, list[dict[str, Any]]] = collections.defaultdict(list)
        for cell in sheet.get("formulas", []):
            by_column[int(cell.get("column") or 0)].append(cell)
        for cells in by_column.values():
            cells.sort(key=lambda item: int(item.get("row") or 0))
            runs: list[list[dict[str, Any]]] = []
            current: list[dict[str, Any]] = []
            previous_row: int | None = None
            for cell in cells:
                row = int(cell.get("row") or 0)
                if previous_row is None or row - previous_row <= 1:
                    current.append(cell)
                else:
                    if current:
                        runs.append(current)
                    current = [cell]
                previous_row = row
            if current:
                runs.append(current)
            for run in runs:
                if len(run) < options.minimum_formula_run:
                    continue
                counts: collections.Counter[str] = collections.Counter()
                grouped: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
                for cell in run:
                    formula = cell.get("formula") or {}
                    text = formula.get("effective_text") or formula.get("raw_text") or ""
                    fingerprint = formula_fingerprint(text, origin_cell=cell["address"], current_sheet=sheet["name"])
                    counts[fingerprint] += 1
                    grouped[fingerprint].append(cell)
                dominant, dominant_count = counts.most_common(1)[0]
                if len(counts) == 1 or dominant_count / len(run) < options.inconsistent_dominance:
                    continue
                for fingerprint, outliers in grouped.items():
                    if fingerprint == dominant:
                        continue
                    for cell in outliers:
                        formula = cell.get("formula") or {}
                        findings.append(
                            _finding(
                                "INCONSISTENT_FORMULA",
                                _severity(options, "INCONSISTENT_FORMULA"),
                                "Formula differs from the surrounding copy pattern",
                                f"{sheet['name']}!{cell['address']} differs from the dominant copied-formula pattern.",
                                location={"sheet": sheet["name"], "cell": cell["address"]},
                                evidence={
                                    "formula": formula.get("effective_text") or formula.get("raw_text"),
                                    "fingerprint": fingerprint,
                                    "dominant_fingerprint": dominant,
                                    "run_size": len(run),
                                    "dominant_count": dominant_count,
                                },
                                remediation="Verify whether the deviation is intentional; document exceptions or restore the copied formula.",
                            )
                        )
    return findings


def _hidden_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for sheet in inspection.get("sheets", []):
        formula_count = int(sheet.get("statistics", {}).get("formula_count", 0))
        state = sheet.get("state")
        if state in {"hidden", "veryHidden"} and formula_count:
            rule_id = "VERY_HIDDEN_SHEET" if state == "veryHidden" else "HIDDEN_LOGIC"
            findings.append(
                _finding(
                    rule_id,
                    _severity(options, rule_id),
                    "Hidden sheet contains calculation logic",
                    f"Sheet {sheet['name']} is {state} and contains {formula_count} formula cells.",
                    location={"sheet": sheet["name"]},
                    evidence={"state": state, "formula_count": formula_count},
                    remediation="Document the hidden module and verify that reviewers understand its role.",
                )
            )
    for defined_name in inspection.get("workbook", {}).get("defined_names", []):
        if defined_name.get("hidden"):
            findings.append(
                _finding(
                    "HIDDEN_LOGIC",
                    _severity(options, "HIDDEN_LOGIC"),
                    "Hidden defined name may conceal logic",
                    f"Defined name {defined_name.get('name')} is hidden.",
                    location={"defined_name": defined_name.get("name")},
                    evidence={"formula": defined_name.get("formula")},
                    remediation="Review and document hidden names, especially those used by formulas or macros.",
                    confidence="medium",
                )
            )
    return findings


def _cache_and_reference_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    calculation = inspection.get("workbook", {}).get("calculation", {})
    if str(calculation.get("calcMode", "")).lower() == "manual":
        findings.append(
            _finding(
                "MANUAL_CALCULATION",
                _severity(options, "MANUAL_CALCULATION"),
                "Workbook calculation mode is manual",
                "Cached formula results can remain stale until a user or automation recalculates the workbook.",
                location={"workbook": inspection.get("source", {}).get("filename")},
                evidence=calculation,
                remediation="Recalculate before distribution or document the required recalculation procedure.",
            )
        )
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            formula = cell.get("formula") or {}
            text = formula.get("effective_text") or formula.get("raw_text") or ""
            if formula.get("cache_status") == "missing":
                findings.append(
                    _finding(
                        "MISSING_FORMULA_CACHE",
                        _severity(options, "MISSING_FORMULA_CACHE"),
                        "Formula has no cached result",
                        f"{sheet['name']}!{cell['address']} has no saved calculation result.",
                        location={"sheet": sheet["name"], "cell": cell["address"]},
                        evidence={"formula": text},
                        remediation="Recalculate in a trusted Excel-compatible engine when saved results are required.",
                    )
                )
            if "#REF!" in text.upper():
                findings.append(
                    _finding(
                        "BROKEN_REFERENCE",
                        _severity(options, "BROKEN_REFERENCE"),
                        "Formula contains a broken reference",
                        f"{sheet['name']}!{cell['address']} contains #REF!.",
                        location={"sheet": sheet["name"], "cell": cell["address"]},
                        evidence={"formula": text},
                        remediation="Restore the deleted or moved source range and update the formula.",
                    )
                )
    for defined_name in inspection.get("workbook", {}).get("defined_names", []):
        formula = str(defined_name.get("formula", ""))
        if "#REF!" in formula.upper():
            findings.append(
                _finding(
                    "BROKEN_REFERENCE",
                    _severity(options, "BROKEN_REFERENCE"),
                    "Defined name contains a broken reference",
                    f"Defined name {defined_name.get('name')} contains #REF!.",
                    location={"defined_name": defined_name.get("name")},
                    evidence={"formula": formula},
                    remediation="Repair or remove the invalid defined name.",
                )
            )
    return findings


def _volatile_and_dynamic_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for sheet in inspection.get("sheets", []):
        for cell in sheet.get("formulas", []):
            formula = cell.get("formula") or {}
            analysis = _formula_analysis(cell, sheet["name"])
            volatility = analysis.get("volatility") or {}
            if volatility.get("volatile"):
                findings.append(
                    _finding(
                        "VOLATILE_FORMULA",
                        _severity(options, "VOLATILE_FORMULA"),
                        "Volatile formula may increase recalculation cost",
                        f"{sheet['name']}!{cell['address']} uses volatile function(s).",
                        location={"sheet": sheet["name"], "cell": cell["address"]},
                        evidence={
                            "functions": volatility.get("functions", []),
                            "formula": formula.get("effective_text") or formula.get("raw_text"),
                        },
                        remediation="Use non-volatile alternatives where practical and document unavoidable volatility.",
                    )
                )
            dynamic = analysis.get("dynamic_references") or {}
            if dynamic.get("unresolved"):
                findings.append(
                    _finding(
                        "DYNAMIC_REFERENCE",
                        _severity(options, "DYNAMIC_REFERENCE"),
                        "Dynamic reference cannot be fully resolved statically",
                        f"{sheet['name']}!{cell['address']} uses runtime-dependent addressing.",
                        location={"sheet": sheet["name"], "cell": cell["address"]},
                        evidence={
                            "unresolved": dynamic.get("unresolved"),
                            "formula": formula.get("effective_text") or formula.get("raw_text"),
                        },
                        remediation="Prefer direct references or add tests and documentation for dynamic addressing.",
                    )
                )
    return findings


def _external_findings(inspection: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    integrations = inspection.get("integrations", {})
    for link in integrations.get("external_links", []):
        findings.append(
            _finding(
                "EXTERNAL_DEPENDENCY",
                _severity(options, "EXTERNAL_DEPENDENCY"),
                "Workbook depends on an external workbook or link",
                "External links can become unavailable, stale, or environment-dependent.",
                location={"part": link.get("part")},
                evidence={
                    "target": link.get("external_target"),
                    "sheet_names": link.get("sheet_names", []),
                    "kind": link.get("kind"),
                },
                remediation="Document ownership, refresh behavior, and a fallback for unavailable sources.",
            )
        )
    for connection in integrations.get("connections", []):
        connection_name = connection.get("name") or connection.get("id")
        findings.append(
            _finding(
                "EXTERNAL_DEPENDENCY",
                _severity(options, "EXTERNAL_DEPENDENCY"),
                "Workbook contains an external data connection",
                f"Connection {connection_name} may require network access, credentials, or refresh permissions.",
                location={"connection": connection_name},
                evidence={
                    "type": connection.get("type"),
                    "refresh_on_load": connection.get("refresh_on_load"),
                },
                remediation="Document data ownership, credentials, refresh cadence, and failure behavior.",
            )
        )
        if connection.get("save_password"):
            findings.append(
                _finding(
                    "SAVED_CREDENTIAL_SIGNAL",
                    _severity(options, "SAVED_CREDENTIAL_SIGNAL"),
                    "Connection is configured to save a password",
                    "OOXML metadata signals saved credentials; secret values remain redacted in output.",
                    location={"connection": connection_name},
                    evidence={"save_password": True},
                    remediation="Remove embedded credentials and use managed authentication where possible.",
                )
            )
    return findings


def _circular_findings(ir: dict[str, Any], options: RiskOptions) -> list[dict[str, Any]]:
    node_index = {node["id"]: node for node in ir.get("nodes", [])}
    formula_nodes = {node_id for node_id, node in node_index.items() if node.get("type") == "formula_cell"}
    graph: dict[str, set[str]] = collections.defaultdict(set)
    for edge in ir.get("edges", []):
        if edge.get("type") not in {"reads_from", "reads_from_dynamic", "reads_from_structured_range"}:
            continue
        source_id = edge.get("from")
        target_id = edge.get("to")
        if source_id in formula_nodes and target_id in formula_nodes:
            graph[source_id].add(target_id)
    findings: list[dict[str, Any]] = []
    for component in _strongly_connected_components(graph):
        self_loop = len(component) == 1 and component[0] in graph.get(component[0], set())
        if len(component) <= 1 and not self_loop:
            continue
        cells = sorted(node_index.get(node_id, {}).get("name", node_id) for node_id in component)
        findings.append(
            _finding(
                "CIRCULAR_DEPENDENCY",
                _severity(options, "CIRCULAR_DEPENDENCY"),
                "Static formula dependency cycle detected",
                "A strongly connected component exists in the static formula dependency graph.",
                location={"cells": cells},
                evidence={"node_ids": sorted(component), "cells": cells},
                remediation="Review iterative-calculation intent and break accidental cycles.",
            )
        )
    return findings


def analyze_risks(
    inspection: dict[str, Any],
    *,
    ir: dict[str, Any] | None = None,
    options: RiskOptions | None = None,
) -> dict[str, Any]:
    options = options or RiskOptions()
    if options.pack not in _PACK_SEVERITY:
        raise ValueError(f"Unknown risk pack: {options.pack}")
    application = ir or build_application_ir(inspection)
    findings: list[dict[str, Any]] = []
    for producer in (
        _hardcoded_findings,
        _inconsistent_formula_findings,
        _hidden_findings,
        _cache_and_reference_findings,
        _volatile_and_dynamic_findings,
        _external_findings,
    ):
        findings.extend(producer(inspection, options))
    findings.extend(_circular_findings(application, options))

    severity_order = {"error": 0, "warning": 1, "info": 2}
    findings.sort(
        key=lambda item: (
            severity_order.get(item["severity"], 9),
            item["rule_id"],
            json.dumps(item.get("location", {}), ensure_ascii=False, sort_keys=True),
        )
    )
    truncated = len(findings) > options.max_findings
    findings = findings[: options.max_findings]
    severity_counts = collections.Counter(item["severity"] for item in findings)
    rule_counts = collections.Counter(item["rule_id"] for item in findings)
    score = min(100, severity_counts["error"] * 20 + severity_counts["warning"] * 5 + severity_counts["info"])
    rating = "high" if score >= 50 else "medium" if score >= 15 else "low"
    return {
        "schema_version": "1.0",
        "source": inspection.get("source", {}),
        "pack": options.pack,
        "summary": {
            "finding_count": len(findings),
            "severity_counts": dict(severity_counts),
            "rule_counts": dict(rule_counts),
            "risk_score": score,
            "risk_rating": rating,
            "truncated": truncated,
        },
        "findings": findings,
        "analysis_scope": {
            "static_only": True,
            "formula_execution": "not_executed",
            "external_refresh": "not_executed",
            "limitations": [
                "Risk findings are review signals, not proof of a defect.",
                "Runtime-dependent references, macros, and external refresh behavior cannot be fully resolved statically.",
            ],
        },
    }
