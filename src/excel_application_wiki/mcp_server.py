from __future__ import annotations

import argparse
from typing import Any

from . import __version__
from .diff import DiffOptions, compare_workbooks
from .formula import analyze_formula
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir, trace_cell
from .lineage import LineageOptions, build_repository_lineage
from .raw_query import query_xml_part
from .risk import RiskOptions, analyze_risks
from .steering import load_steering

_SHEET_FEATURES = {
    "formulas",
    "tables",
    "comments",
    "threaded_comments",
    "charts",
    "drawings",
    "smartart",
    "images",
    "pivot_tables",
    "query_tables",
    "data_validations",
    "conditional_formatting",
    "sparklines",
    "hyperlinks",
}
_WORKBOOK_FEATURES = {
    "styles",
    "defined_names",
    "connections",
    "external_links",
    "pivot_caches",
    "integrations",
    "power_query",
    "data_model",
    "diagnostics",
    "feature_coverage",
    "sheets",
}


def _inspection(path: str, *, include_cells: str = "none") -> dict[str, Any]:
    return WorkbookInspector(path, options=InspectionOptions(include_cells=include_cells)).inspect()


def feature_result(path: str, feature: str, sheet: str = "") -> dict[str, Any]:
    """Return one bounded normalized feature without exposing arbitrary code execution."""

    feature = feature.strip()
    allowed = sorted(_SHEET_FEATURES | _WORKBOOK_FEATURES)
    if feature not in allowed:
        raise ValueError(f"Unsupported feature {feature!r}. Allowed: {', '.join(allowed)}")
    inspection = _inspection(path)
    if feature in _SHEET_FEATURES:
        selected = [item for item in inspection["sheets"] if not sheet or item["name"] == sheet]
        if sheet and not selected:
            raise ValueError(f"Sheet not found: {sheet}")
        return {
            "source": inspection["source"],
            "feature": feature,
            "sheets": [
                {
                    "name": item["name"],
                    "part": item.get("part"),
                    "value": item.get(feature, []),
                    "truncated": item.get("truncated", {}),
                }
                for item in selected
            ],
            "diagnostics": inspection.get("diagnostics", []),
        }
    mapping = {
        "styles": inspection.get("styles", {}),
        "defined_names": inspection.get("workbook", {}).get("defined_names", []),
        "connections": inspection.get("integrations", {}).get("connections", []),
        "external_links": inspection.get("integrations", {}).get("external_links", []),
        "pivot_caches": inspection.get("integrations", {}).get("pivot_caches", []),
        "integrations": inspection.get("integrations", {}),
        "power_query": inspection.get("integrations", {}).get("power_query", {}),
        "data_model": inspection.get("integrations", {}).get("data_model", {}),
        "diagnostics": inspection.get("diagnostics", []),
        "feature_coverage": inspection.get("feature_coverage", {}),
        "sheets": [
            {
                "name": item["name"],
                "type": item["type"],
                "state": item["state"],
                "part": item.get("part"),
                "observed_dimension": item.get("observed_dimension"),
                "statistics": item.get("statistics", {}),
            }
            for item in inspection.get("sheets", [])
        ],
    }
    return {
        "source": inspection["source"],
        "feature": feature,
        "value": mapping[feature],
    }


def create_mcp_server():
    """Create an optional FastMCP server from the official Python SDK."""

    try:
        from mcp.server.fastmcp import FastMCP
    except ImportError as exc:  # pragma: no cover - optional dependency
        raise RuntimeError(
            "Install the MCP integration with: pip install 'excel-application-wiki[mcp]'"
        ) from exc

    mcp = FastMCP("Excel Application Wiki")

    @mcp.tool()
    def workbook_overview(path: str) -> dict[str, Any]:
        """Read a bounded factual overview of an OOXML Excel workbook."""
        return WorkbookInspector(path, options=InspectionOptions(include_cells="none")).overview()

    @mcp.tool()
    def workbook_application(path: str, config_path: str = "") -> dict[str, Any]:
        """Build application roles, symbols, integrations, and dependency edges."""
        inspection = _inspection(path)
        steering = load_steering(path, config_path or None)
        return build_application_ir(inspection, steering=steering)

    @mcp.tool()
    def trace_cell_dependencies(
        path: str,
        cell: str,
        max_depth: int = 5,
        config_path: str = "",
    ) -> dict[str, Any]:
        """Trace static upstream and downstream dependencies for Sheet!A1."""
        inspection = _inspection(path)
        steering = load_steering(path, config_path or None)
        return trace_cell(build_application_ir(inspection, steering=steering), cell, max_depth=max_depth)

    @mcp.tool()
    def read_workbook_feature(path: str, feature: str, sheet: str = "") -> dict[str, Any]:
        """Read a normalized feature such as formulas, tables, pivots, styles, or connections."""
        return feature_result(path, feature, sheet)

    @mcp.tool()
    def list_package_parts(path: str, include_hashes: bool = False) -> dict[str, Any]:
        """List OOXML parts and relationships without extracting or executing embedded content."""
        options = InspectionOptions(include_cells="none", include_part_hashes=include_hashes)
        inspection = WorkbookInspector(path, options=options).inspect()
        return {
            "source": inspection["source"],
            "parts": inspection["package"]["parts"],
            "relationships": inspection["package"]["relationships"],
            "unknown_inventory": inspection["package"].get("unknown_inventory", {}),
            "diagnostics": inspection["diagnostics"],
        }

    @mcp.tool()
    def query_workbook_xml(
        path: str,
        part: str,
        local_name: str = "",
        namespace: str = "",
        max_results: int = 20,
        include_xml: bool = False,
    ) -> dict[str, Any]:
        """Query one XML part by namespace/local name with bounded output and no arbitrary XPath."""
        return query_xml_part(
            path,
            part,
            local_name_filter=local_name or None,
            namespace_filter=namespace or None,
            max_results=max_results,
            include_xml=include_xml,
        )

    @mcp.tool()
    def analyze_formula_semantics(
        formula: str,
        current_sheet: str = "Sheet1",
    ) -> dict[str, Any]:
        """Parse one formula into an AST, scopes, functions, and static dynamic references."""
        return analyze_formula(formula, current_sheet=current_sheet).as_dict()

    @mcp.tool()
    def analyze_workbook_risks(
        path: str,
        pack: str = "standard",
        config_path: str = "",
    ) -> dict[str, Any]:
        """Run deterministic static risk rules without recalculating or refreshing the workbook."""
        inspection = _inspection(path)
        steering = load_steering(path, config_path or None)
        application = build_application_ir(inspection, steering=steering)
        return analyze_risks(inspection, ir=application, options=RiskOptions(pack=pack))  # type: ignore[arg-type]

    @mcp.tool()
    def analyze_workbook_repository(
        paths: list[str],
        recursive: bool = True,
        max_workbooks: int = 1000,
    ) -> dict[str, Any]:
        """Build a cross-workbook dependency graph for files and directories."""
        return build_repository_lineage(
            paths,
            options=LineageOptions(recursive=recursive, max_workbooks=max_workbooks),
        )

    @mcp.tool()
    def compare_workbook_versions(
        before_path: str,
        after_path: str,
        include_impact: bool = True,
        config_path: str = "",
    ) -> dict[str, Any]:
        """Compare normalized workbook semantics and report static downstream impact."""
        steering = load_steering(after_path, config_path or None)
        return compare_workbooks(
            before_path,
            after_path,
            inspection_options=InspectionOptions(include_cells="none"),
            steering=steering,
            diff_options=DiffOptions(include_impact=include_impact),
        )

    return mcp


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="excel-app-wiki-mcp")
    parser.add_argument("--version", action="version", version=__version__)
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http"],
        default="stdio",
        help="MCP transport; stdio is the default for local hosts",
    )
    args = parser.parse_args(argv)
    server = create_mcp_server()
    server.run(transport=args.transport)
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
