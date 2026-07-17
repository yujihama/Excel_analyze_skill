from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Literal

Severity = Literal["info", "warning", "error"]


@dataclass(slots=True)
class Diagnostic:
    severity: Severity
    code: str
    message: str
    part: str | None = None
    location: dict[str, Any] | None = None
    details: dict[str, Any] | None = None

    def as_dict(self) -> dict[str, Any]:
        return {key: value for key, value in asdict(self).items() if value is not None}


@dataclass(slots=True)
class PackageLimits:
    max_zip_entries: int = 20_000
    max_total_uncompressed_bytes: int = 4 * 1024 * 1024 * 1024
    max_single_part_bytes: int = 1024 * 1024 * 1024
    max_xml_part_bytes: int = 512 * 1024 * 1024
    max_compression_ratio: float = 100_000.0
    compression_ratio_min_bytes: int = 16 * 1024 * 1024


@dataclass(slots=True)
class Relationship:
    source: str
    id: str
    type: str
    target: str
    target_mode: str = "Internal"
    resolved_target: str | None = None

    @property
    def external(self) -> bool:
        return self.target_mode.lower() == "external"

    def as_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class InspectionOptions:
    include_cells: Literal["none", "sample", "all"] = "sample"
    max_sample_cells_per_sheet: int = 200
    max_captured_cells_per_sheet: int = 250_000
    max_formula_cells_per_sheet: int = 250_000
    max_feature_records_per_sheet: int = 10_000
    max_drawing_text_characters_per_sheet: int = 2_000_000
    max_drawing_group_depth: int = 64
    resolve_styles: bool = True
    include_part_hashes: bool = False
    include_unknown_xml_inventory: bool = True
    redact_external_targets: bool = True
    limits: PackageLimits = field(default_factory=PackageLimits)

    def as_dict(self) -> dict[str, Any]:
        data = asdict(self)
        return data
