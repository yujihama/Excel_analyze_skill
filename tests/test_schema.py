from __future__ import annotations

import pytest
from jsonschema import Draft202012Validator, ValidationError

from excel_application_wiki.schema import load_schema


def _minimal_inspection_v11() -> dict:
    return {
        "schema_version": "1.1",
        "status": "ok",
        "source": {"filename": "offline.xlsx"},
        "format": {},
        "package": {
            "part_count": 0,
            "relationship_count": 0,
            "parts": [],
            "relationships": [],
        },
        "workbook": {},
        "styles": {},
        "sheets": [],
        "integrations": {},
        "feature_coverage": {},
        "diagnostics": [],
        "analysis_scope": {},
    }


def test_loaded_inspection_v11_schema_validates_without_external_registry(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    remote_requests: list[str] = []

    def reject_remote_request(request: object, *args: object, **kwargs: object) -> None:
        remote_requests.append(str(request))
        raise AssertionError("schema validation attempted a remote request")

    monkeypatch.setattr("urllib.request.urlopen", reject_remote_request)
    schema = load_schema("inspection-v1.1.schema.json")

    Draft202012Validator.check_schema(schema)
    Draft202012Validator(schema).validate(_minimal_inspection_v11())
    assert remote_requests == []


@pytest.mark.parametrize("missing", ["styles", "integrations"])
def test_loaded_inspection_v11_schema_preserves_required_extensions(missing: str) -> None:
    document = _minimal_inspection_v11()
    del document[missing]

    with pytest.raises(ValidationError):
        Draft202012Validator(load_schema("inspection-v1.1.schema.json")).validate(document)


def test_loaded_inspection_v11_schema_rejects_other_schema_versions() -> None:
    document = _minimal_inspection_v11()
    document["schema_version"] = "1.0"

    with pytest.raises(ValidationError):
        Draft202012Validator(load_schema("inspection-v1.1.schema.json")).validate(document)
