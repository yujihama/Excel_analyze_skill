from __future__ import annotations

import json

from .diff import DiffOptions, compare_workbooks
from .exporter import export_virtual_repository
from .formula import analyze_formula
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir, trace_cell
from .lineage import LineageOptions, build_repository_lineage
from .raw_query import query_xml_part
from .risk import RiskOptions, analyze_risks
from .steering import load_steering


def create_langchain_tools():
    """Create optional LangChain tools without making LangChain a hard dependency."""

    try:
        from langchain_core.tools import tool
    except ImportError as exc:  # pragma: no cover - optional integration
        raise RuntimeError(
            "Install the optional integration with: pip install 'excel-application-wiki[langchain]'"
        ) from exc

    @tool
    def inspect_excel_workbook(path: str) -> str:
        """Inspect an OOXML Excel workbook and return a bounded factual overview as JSON."""
        result = WorkbookInspector(path).overview()
        return json.dumps(result, ensure_ascii=False)

    @tool
    def analyze_excel_application(path: str, config_path: str = "") -> str:
        """Build the application IR with sheet roles, symbols, integrations, and dependency edges."""
        options = InspectionOptions(include_cells="none")
        inspection = WorkbookInspector(path, options=options).inspect()
        steering = load_steering(path, config_path or None)
        result = build_application_ir(inspection, steering=steering)
        return json.dumps(result, ensure_ascii=False)

    @tool
    def trace_excel_cell(path: str, cell: str, max_depth: int = 5, config_path: str = "") -> str:
        """Trace upstream and downstream static dependencies for a cell such as 'Sheet1!B7'."""
        options = InspectionOptions(include_cells="none")
        inspection = WorkbookInspector(path, options=options).inspect()
        steering = load_steering(path, config_path or None)
        result = trace_cell(build_application_ir(inspection, steering=steering), cell, max_depth=max_depth)
        return json.dumps(result, ensure_ascii=False)

    @tool
    def compare_excel_workbooks(
        before_path: str,
        after_path: str,
        include_impact: bool = True,
        config_path: str = "",
    ) -> str:
        """Compare workbook structure and formulas, including static downstream impact."""
        options = InspectionOptions(include_cells="none")
        steering = load_steering(after_path, config_path or None)
        result = compare_workbooks(
            before_path,
            after_path,
            inspection_options=options,
            steering=steering,
            diff_options=DiffOptions(include_impact=include_impact),
        )
        return json.dumps(result, ensure_ascii=False)

    @tool
    def parse_excel_formula(formula: str, current_sheet: str = "Sheet1") -> str:
        """Parse one Excel formula into AST, scope, function, and dynamic-reference information."""
        return json.dumps(analyze_formula(formula, current_sheet=current_sheet).as_dict(), ensure_ascii=False)

    @tool
    def analyze_excel_risks(path: str, pack: str = "standard", config_path: str = "") -> str:
        """Run deterministic static risk rules without recalculating formulas or refreshing data."""
        inspection = WorkbookInspector(path, options=InspectionOptions(include_cells="none")).inspect()
        steering = load_steering(path, config_path or None)
        application = build_application_ir(inspection, steering=steering)
        result = analyze_risks(inspection, ir=application, options=RiskOptions(pack=pack))  # type: ignore[arg-type]
        return json.dumps(result, ensure_ascii=False)

    @tool
    def analyze_excel_repository(paths: list[str], recursive: bool = True, max_workbooks: int = 1000) -> str:
        """Build a static cross-workbook dependency graph for Excel files and directories."""
        result = build_repository_lineage(
            paths,
            options=LineageOptions(recursive=recursive, max_workbooks=max_workbooks),
        )
        return json.dumps(result, ensure_ascii=False)

    @tool
    def export_excel_virtual_repository(
        path: str,
        output_dir: str,
        incremental: bool = False,
        config_path: str = "",
        profile: str = "canonical",
    ) -> str:
        """Export an agent-readable repository without replacing pre-existing output."""
        inspection = WorkbookInspector(path).inspect()
        steering = load_steering(path, config_path or None)
        result = export_virtual_repository(
            inspection,
            output_dir,
            incremental=incremental,
            steering=steering,
            profile=profile,
        )
        return json.dumps(result, ensure_ascii=False)

    @tool
    def query_excel_xml_part(
        path: str,
        part: str,
        local_name: str = "",
        namespace: str = "",
        max_results: int = 20,
    ) -> str:
        """Inspect selected elements in one XML part without arbitrary XPath or external access."""
        result = query_xml_part(
            path,
            part,
            local_name_filter=local_name or None,
            namespace_filter=namespace or None,
            max_results=max_results,
        )
        return json.dumps(result, ensure_ascii=False)

    return [
        inspect_excel_workbook,
        analyze_excel_application,
        trace_excel_cell,
        compare_excel_workbooks,
        parse_excel_formula,
        analyze_excel_risks,
        analyze_excel_repository,
        export_excel_virtual_repository,
        query_excel_xml_part,
    ]
