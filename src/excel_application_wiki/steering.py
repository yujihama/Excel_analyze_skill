from __future__ import annotations

import fnmatch
import hashlib
import json
from pathlib import Path
from typing import Any

from .exceptions import InvalidConfigurationError

_ALLOWED_ROLES = {
    "input",
    "calculation",
    "data",
    "report",
    "dashboard",
    "support_hidden",
    "mixed",
    "unknown",
}
_HINT_KEYS = {
    "input_sheets": "input",
    "calculation_sheets": "calculation",
    "data_sheets": "data",
    "report_sheets": "report",
    "dashboard_sheets": "dashboard",
    "support_sheets": "support_hidden",
}


def _default() -> dict[str, Any]:
    return {
        "schema_version": "1.0",
        "source": None,
        "language": "auto",
        "sheet_roles": {},
        "exclude_sheets": [],
        "business_terms": {},
        "notes": [],
        "pages": [],
        "options": {},
        "sha256": None,
    }


def _candidate_paths(workbook: str | Path | None) -> list[Path]:
    if workbook is None:
        return []
    workbook_path = Path(workbook)
    return [
        workbook_path.parent / ".excelwiki.json",
        workbook_path.with_suffix(".excelwiki.json"),
    ]


def load_steering(
    workbook: str | Path | None = None,
    config_path: str | Path | None = None,
) -> dict[str, Any]:
    path: Path | None = Path(config_path) if config_path else None
    if path is None:
        path = next((candidate for candidate in _candidate_paths(workbook) if candidate.exists()), None)
    if path is None:
        return _default()
    if not path.exists() or not path.is_file():
        raise InvalidConfigurationError(f"Steering configuration does not exist: {path}")
    try:
        raw_bytes = path.read_bytes()
        raw = json.loads(raw_bytes.decode("utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise InvalidConfigurationError(
            f"Could not read steering configuration: {path}",
            details={"error": str(exc)},
        ) from exc
    if not isinstance(raw, dict):
        raise InvalidConfigurationError("Steering configuration root must be a JSON object.")

    result = _default()
    result["source"] = str(path.resolve())
    result["sha256"] = hashlib.sha256(raw_bytes).hexdigest()
    language = raw.get("language", "auto")
    if not isinstance(language, str):
        raise InvalidConfigurationError("language must be a string.")
    result["language"] = language

    roles: dict[str, str] = {}
    direct_roles = raw.get("sheet_roles", {})
    if direct_roles is not None:
        if not isinstance(direct_roles, dict):
            raise InvalidConfigurationError("sheet_roles must be an object mapping sheet names to roles.")
        for sheet, role in direct_roles.items():
            if not isinstance(sheet, str) or not isinstance(role, str) or role not in _ALLOWED_ROLES:
                raise InvalidConfigurationError(
                    "Invalid sheet role override.",
                    details={"sheet": sheet, "role": role, "allowed": sorted(_ALLOWED_ROLES)},
                )
            roles[sheet] = role
    hints = raw.get("semantic_hints", {}) or {}
    if not isinstance(hints, dict):
        raise InvalidConfigurationError("semantic_hints must be an object.")
    for key, role in _HINT_KEYS.items():
        values = hints.get(key, []) or []
        if not isinstance(values, list) or not all(isinstance(item, str) for item in values):
            raise InvalidConfigurationError(f"semantic_hints.{key} must be a list of sheet names.")
        for sheet in values:
            roles.setdefault(sheet, role)
    result["sheet_roles"] = roles

    exclusions = raw.get("exclude_sheets", raw.get("exclusions", {}).get("sheets", [])) or []
    if not isinstance(exclusions, list) or not all(isinstance(item, str) for item in exclusions):
        raise InvalidConfigurationError("exclude_sheets must be a list of names or glob patterns.")
    result["exclude_sheets"] = exclusions

    terms = raw.get("business_terms", {}) or {}
    if isinstance(terms, list):
        normalized_terms: dict[str, str] = {}
        for item in terms:
            if not isinstance(item, dict) or not isinstance(item.get("term"), str):
                raise InvalidConfigurationError("business_terms list items require a string term.")
            normalized_terms[item["term"]] = str(item.get("definition", ""))
        terms = normalized_terms
    if not isinstance(terms, dict) or not all(isinstance(key, str) for key in terms):
        raise InvalidConfigurationError("business_terms must be an object or a list of term records.")
    result["business_terms"] = {key: str(value) for key, value in terms.items()}

    notes = raw.get("workbook_notes", raw.get("notes", [])) or []
    if not isinstance(notes, list):
        raise InvalidConfigurationError("workbook_notes must be a list.")
    normalized_notes: list[dict[str, Any]] = []
    for item in notes:
        if isinstance(item, str):
            normalized_notes.append({"content": item})
        elif isinstance(item, dict) and isinstance(item.get("content"), str):
            normalized_notes.append(dict(item))
        else:
            raise InvalidConfigurationError("Each workbook note must be a string or an object with content.")
    result["notes"] = normalized_notes

    pages = raw.get("pages", []) or []
    if not isinstance(pages, list) or not all(isinstance(item, dict) and item.get("title") for item in pages):
        raise InvalidConfigurationError("pages must be a list of objects with title.")
    result["pages"] = pages
    options = raw.get("options", {}) or {}
    if not isinstance(options, dict):
        raise InvalidConfigurationError("options must be an object.")
    result["options"] = options
    return result


def sheet_role_override(steering: dict[str, Any] | None, sheet_name: str) -> str | None:
    if not steering:
        return None
    roles = steering.get("sheet_roles", {})
    if sheet_name in roles:
        return roles[sheet_name]
    for pattern, role in roles.items():
        if any(char in pattern for char in "*?[") and fnmatch.fnmatchcase(sheet_name, pattern):
            return role
    return None


def sheet_is_excluded(steering: dict[str, Any] | None, sheet_name: str) -> bool:
    return bool(
        steering
        and any(fnmatch.fnmatchcase(sheet_name, pattern) for pattern in steering.get("exclude_sheets", []))
    )
