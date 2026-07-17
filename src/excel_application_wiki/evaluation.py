from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .exceptions import InvalidConfigurationError
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir
from .steering import load_steering

_ALLOWED_OPERATORS = {
    "eq",
    "ne",
    "exists",
    "not_exists",
    "truthy",
    "falsy",
    "length_eq",
    "length_gte",
    "contains",
    "gte",
    "lte",
}


@dataclass(slots=True)
class EvaluationOptions:
    stop_on_failure: bool = False
    include_diagnostics: bool = True


def _decode_pointer_segment(segment: str) -> str:
    return segment.replace("~1", "/").replace("~0", "~")


def resolve_json_pointer(document: Any, pointer: str) -> tuple[bool, Any]:
    """Resolve an RFC 6901 JSON Pointer without evaluating arbitrary code."""

    if pointer == "":
        return True, document
    if not pointer.startswith("/"):
        raise InvalidConfigurationError(
            "Evaluation assertion pointers must be RFC 6901 JSON Pointers.",
            details={"pointer": pointer},
        )
    current = document
    for raw_segment in pointer.split("/")[1:]:
        segment = _decode_pointer_segment(raw_segment)
        if isinstance(current, dict):
            if segment not in current:
                return False, None
            current = current[segment]
        elif isinstance(current, list):
            try:
                index = int(segment)
            except ValueError:
                return False, None
            if index < 0 or index >= len(current):
                return False, None
            current = current[index]
        else:
            return False, None
    return True, current


def _evaluate_assertion(document: Any, assertion: dict[str, Any]) -> dict[str, Any]:
    pointer = assertion.get("pointer")
    operator = assertion.get("op", "eq")
    expected = assertion.get("expected")
    if not isinstance(pointer, str):
        raise InvalidConfigurationError("Evaluation assertions require a string pointer.")
    if operator not in _ALLOWED_OPERATORS:
        raise InvalidConfigurationError(
            "Unsupported evaluation assertion operator.",
            details={"operator": operator, "allowed": sorted(_ALLOWED_OPERATORS)},
        )
    exists, actual = resolve_json_pointer(document, pointer)
    passed = False
    error: str | None = None
    try:
        if operator == "exists":
            passed = exists
        elif operator == "not_exists":
            passed = not exists
        elif not exists:
            passed = False
        elif operator == "eq":
            passed = actual == expected
        elif operator == "ne":
            passed = actual != expected
        elif operator == "truthy":
            passed = bool(actual)
        elif operator == "falsy":
            passed = not bool(actual)
        elif operator == "length_eq":
            passed = len(actual) == expected
        elif operator == "length_gte":
            passed = len(actual) >= expected
        elif operator == "contains":
            passed = expected in actual
        elif operator == "gte":
            passed = actual >= expected
        elif operator == "lte":
            passed = actual <= expected
    except (TypeError, ValueError) as exc:
        passed = False
        error = str(exc)
    result = {
        "pointer": pointer,
        "operator": operator,
        "passed": passed,
        "exists": exists,
        "actual": actual,
    }
    if "expected" in assertion:
        result["expected"] = expected
    if assertion.get("description"):
        result["description"] = assertion["description"]
    if error:
        result["error"] = error
    return result


def _read_manifest(path: Path) -> dict[str, Any]:
    try:
        manifest = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise InvalidConfigurationError(
            f"Could not read evaluation manifest: {path}",
            details={"error": str(exc)},
        ) from exc
    if not isinstance(manifest, dict) or not isinstance(manifest.get("cases"), list):
        raise InvalidConfigurationError("Evaluation manifest must be an object containing a cases array.")
    return manifest


def evaluate_corpus(
    manifest_path: str | Path,
    *,
    inspection_options: InspectionOptions | None = None,
    options: EvaluationOptions | None = None,
) -> dict[str, Any]:
    """Evaluate a workbook corpus against declarative normalized-output assertions."""

    path = Path(manifest_path).resolve()
    manifest = _read_manifest(path)
    options = options or EvaluationOptions()
    inspection_options = inspection_options or InspectionOptions(include_cells="none")
    cases: list[dict[str, Any]] = []
    assertion_count = 0
    passed_assertions = 0

    for index, raw_case in enumerate(manifest["cases"]):
        if not isinstance(raw_case, dict):
            raise InvalidConfigurationError(
                "Each evaluation case must be an object.",
                details={"index": index},
            )
        name = str(raw_case.get("name") or f"case-{index + 1}")
        workbook_value = raw_case.get("workbook")
        if not isinstance(workbook_value, str) or not workbook_value:
            raise InvalidConfigurationError(
                "Each evaluation case requires a workbook path.",
                details={"case": name},
            )
        workbook_path = Path(workbook_value)
        if not workbook_path.is_absolute():
            workbook_path = path.parent / workbook_path
        projection = raw_case.get("projection", "inspection")
        if projection not in {"inspection", "application"}:
            raise InvalidConfigurationError(
                "Evaluation projection must be inspection or application.",
                details={"case": name, "projection": projection},
            )

        inspection = WorkbookInspector(workbook_path, options=inspection_options).inspect()
        if projection == "application":
            config_value = raw_case.get("config")
            config_path = None
            if isinstance(config_value, str):
                candidate = Path(config_value)
                config_path = candidate if candidate.is_absolute() else path.parent / candidate
            steering = load_steering(workbook_path, config_path)
            document = build_application_ir(inspection, steering=steering)
        else:
            document = inspection

        assertions = raw_case.get("assertions", [])
        if not isinstance(assertions, list) or not all(isinstance(item, dict) for item in assertions):
            raise InvalidConfigurationError(
                "Evaluation case assertions must be an array of objects.",
                details={"case": name},
            )
        results = [_evaluate_assertion(document, assertion) for assertion in assertions]
        assertion_count += len(results)
        passed_assertions += sum(1 for item in results if item["passed"])
        passed = all(item["passed"] for item in results)
        case_result: dict[str, Any] = {
            "name": name,
            "workbook": str(workbook_path.resolve()),
            "projection": projection,
            "passed": passed,
            "assertions": results,
        }
        if options.include_diagnostics:
            case_result["diagnostics"] = inspection.get("diagnostics", [])
        cases.append(case_result)
        if options.stop_on_failure and not passed:
            break

    passed_cases = sum(1 for item in cases if item["passed"])
    return {
        "schema_version": "1.0",
        "status": "passed" if passed_cases == len(cases) else "failed",
        "manifest": str(path),
        "summary": {
            "case_count": len(cases),
            "passed_cases": passed_cases,
            "failed_cases": len(cases) - passed_cases,
            "assertion_count": assertion_count,
            "passed_assertions": passed_assertions,
            "failed_assertions": assertion_count - passed_assertions,
        },
        "cases": cases,
    }
