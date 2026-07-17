from __future__ import annotations

import json
from importlib import resources
from typing import Any

_SCHEMA_NAMES = (
    "application-ir-v1.1.schema.json",
    "benchmark-v1.schema.json",
    "diff-v1.schema.json",
    "evaluation-manifest-v1.schema.json",
    "evaluation-result-v1.schema.json",
    "formula-analysis-v1.schema.json",
    "inspection-v1.schema.json",
    "inspection-v1.1.schema.json",
    "lineage-v1.schema.json",
    "risk-v1.schema.json",
    "steering-v1.schema.json",
)


def schema_names() -> tuple[str, ...]:
    """Return the stable names of JSON Schemas bundled in the package."""

    return _SCHEMA_NAMES


def load_schema(name: str) -> dict[str, Any]:
    """Load a bundled public JSON Schema by its stable file name."""

    if name not in _SCHEMA_NAMES:
        raise KeyError(f"Unknown schema {name!r}. Available: {', '.join(_SCHEMA_NAMES)}")
    schema_resource = resources.files("excel_application_wiki.schemas").joinpath(name)
    return json.loads(schema_resource.read_text(encoding="utf-8"))
