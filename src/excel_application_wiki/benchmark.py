from __future__ import annotations

import statistics
import time
import tracemalloc
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal, cast

from .inspector import WorkbookInspector
from .models import InspectionOptions


@dataclass(slots=True)
class BenchmarkOptions:
    repeats: int = 1
    include_cells: Literal["none", "sample", "all"] = "none"
    warmup: bool = False


def benchmark_workbook(
    workbook: str | Path,
    *,
    options: BenchmarkOptions | None = None,
    inspection_options: InspectionOptions | None = None,
) -> dict[str, Any]:
    options = options or BenchmarkOptions()
    if options.repeats < 1:
        raise ValueError("repeats must be at least 1")
    inspect_options = inspection_options or InspectionOptions(include_cells=cast(Any, options.include_cells))
    if options.warmup:
        WorkbookInspector(workbook, options=inspect_options).overview()
    runs: list[dict[str, Any]] = []
    last_result: dict[str, Any] | None = None
    for run_number in range(1, options.repeats + 1):
        tracemalloc.start()
        started = time.perf_counter()
        result = WorkbookInspector(workbook, options=inspect_options).inspect()
        elapsed = time.perf_counter() - started
        current, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        runs.append(
            {
                "run": run_number,
                "elapsed_seconds": round(elapsed, 6),
                "python_current_bytes": current,
                "python_peak_bytes": peak,
            }
        )
        last_result = result
    assert last_result is not None
    elapsed_values = [item["elapsed_seconds"] for item in runs]
    peak_values = [item["python_peak_bytes"] for item in runs]
    return {
        "schema_version": "1.0",
        "source": last_result.get("source", {}),
        "options": {
            "repeats": options.repeats,
            "include_cells": options.include_cells,
            "warmup": options.warmup,
        },
        "runs": runs,
        "summary": {
            "elapsed_min_seconds": min(elapsed_values),
            "elapsed_median_seconds": statistics.median(elapsed_values),
            "elapsed_max_seconds": max(elapsed_values),
            "python_peak_min_bytes": min(peak_values),
            "python_peak_median_bytes": int(statistics.median(peak_values)),
            "python_peak_max_bytes": max(peak_values),
        },
        "workbook_characteristics": {
            "part_count": last_result.get("package", {}).get("part_count", 0),
            "relationship_count": last_result.get("package", {}).get("relationship_count", 0),
            "sheet_count": len(last_result.get("sheets", [])),
            "cell_count": sum(
                int(item.get("statistics", {}).get("cell_count", 0)) for item in last_result.get("sheets", [])
            ),
            "formula_count": sum(
                int(item.get("statistics", {}).get("formula_count", 0)) for item in last_result.get("sheets", [])
            ),
            "style_count": last_result.get("styles", {}).get("cell_format_count", 0),
            "shared_string_count": last_result.get("shared_strings", {}).get("count", 0),
        },
        "status": last_result.get("status"),
        "diagnostic_count": len(last_result.get("diagnostics", [])),
        "notes": [
            "Peak memory is Python allocator memory measured by tracemalloc, not total process RSS.",
            "Results depend on storage, CPU, Python version, workbook compression, and capture mode.",
        ],
    }


def benchmark_corpus(
    workbooks: Iterable[str | Path],
    *,
    options: BenchmarkOptions | None = None,
) -> dict[str, Any]:
    results = [benchmark_workbook(path, options=options) for path in workbooks]
    return {
        "schema_version": "1.0",
        "results": results,
        "summary": {
            "workbook_count": len(results),
            "total_median_seconds": round(
                sum(item["summary"]["elapsed_median_seconds"] for item in results),
                6,
            ),
            "max_peak_bytes": max(
                (item["summary"]["python_peak_max_bytes"] for item in results),
                default=0,
            ),
        },
    }
