from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .benchmark import BenchmarkOptions, benchmark_workbook
from .diff import DiffOptions, compare_workbooks
from .evaluation import EvaluationOptions, evaluate_corpus
from .exceptions import ExcelWikiError
from .exporter import export_virtual_repository
from .formula import analyze_formula
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir, trace_cell
from .lineage import LineageOptions, build_repository_lineage
from .models import PackageLimits
from .raw_query import query_xml_part
from .risk import RiskOptions, analyze_risks
from .steering import load_steering


def _json_dump(data, path: str | None = None) -> None:
    text = json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n"
    if path:
        Path(path).write_text(text, encoding="utf-8")
    else:
        sys.stdout.write(text)


def _options(args) -> InspectionOptions:
    return InspectionOptions(
        include_cells=getattr(args, "include_cells", "sample"),
        max_sample_cells_per_sheet=getattr(args, "max_sample_cells", 200),
        max_captured_cells_per_sheet=getattr(args, "max_cells", 250_000),
        max_formula_cells_per_sheet=getattr(args, "max_formulas", 250_000),
        include_part_hashes=getattr(args, "part_hashes", False),
        redact_external_targets=not getattr(args, "show_external_targets", False),
        limits=PackageLimits(
            max_zip_entries=getattr(args, "max_zip_entries", 20_000),
            max_total_uncompressed_bytes=getattr(args, "max_total_bytes", 4 * 1024 * 1024 * 1024),
            max_single_part_bytes=getattr(args, "max_part_bytes", 1024 * 1024 * 1024),
            max_xml_part_bytes=getattr(args, "max_xml_bytes", 512 * 1024 * 1024),
        ),
    )


def _add_common(parser: argparse.ArgumentParser, *, cells: bool = True) -> None:
    if cells:
        parser.add_argument("--include-cells", choices=["none", "sample", "all"], default="sample")
        parser.add_argument("--max-sample-cells", type=int, default=200)
        parser.add_argument("--max-cells", type=int, default=250_000)
        parser.add_argument("--max-formulas", type=int, default=250_000)
    parser.add_argument("--part-hashes", action="store_true")
    parser.add_argument(
        "--show-external-targets",
        action="store_true",
        help="Do not redact credentials or token-like values in external targets and connection strings",
    )
    parser.add_argument("--max-zip-entries", type=int, default=20_000)
    parser.add_argument("--max-total-bytes", type=int, default=4 * 1024 * 1024 * 1024)
    parser.add_argument("--max-part-bytes", type=int, default=1024 * 1024 * 1024)
    parser.add_argument("--max-xml-bytes", type=int, default=512 * 1024 * 1024)


def _add_config(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--config",
        help="Path to .excelwiki.json. By default it is discovered next to the workbook.",
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-app-wiki",
        description="Inspect Excel OOXML as a static application and export an agent-readable virtual repository.",
    )
    parser.add_argument("--version", action="version", version=__version__)
    subparsers = parser.add_subparsers(dest="command", required=True)

    overview = subparsers.add_parser("overview", help="Print a bounded workbook overview")
    overview.add_argument("workbook")
    overview.add_argument("-o", "--output")
    _add_common(overview, cells=False)

    inspect = subparsers.add_parser("inspect", help="Write the complete normalized inspection JSON")
    inspect.add_argument("workbook")
    inspect.add_argument("-o", "--output")
    _add_common(inspect)

    application = subparsers.add_parser(
        "application",
        help="Build the application-oriented IR with roles, symbols, and dependency edges",
    )
    application.add_argument("workbook")
    application.add_argument("-o", "--output")
    _add_config(application)
    _add_common(application, cells=False)

    export = subparsers.add_parser("export", help="Export a virtual code repository for OpenWiki/agents")
    export.add_argument("workbook")
    export.add_argument("output_dir")
    mode = export.add_mutually_exclusive_group()
    mode.add_argument("--force", action="store_true", help="Replace the output directory")
    mode.add_argument(
        "--incremental",
        action="store_true",
        help="Update managed files while preserving OpenWiki and user-created content",
    )
    export.add_argument(
        "--profile",
        choices=["canonical", "legacy"],
        default="canonical",
        help="Use canonical storage without redundant projections, or the legacy compatibility layout",
    )
    _add_config(export)
    _add_common(export)

    trace = subparsers.add_parser("trace", help="Trace static dependencies for a cell")
    trace.add_argument("workbook")
    trace.add_argument("cell", help="Cell in Sheet!A1 form")
    trace.add_argument("--max-depth", type=int, default=5)
    trace.add_argument("-o", "--output")
    _add_config(trace)
    _add_common(trace, cells=False)

    diff = subparsers.add_parser("diff", help="Compare two workbooks by normalized OOXML semantics")
    diff.add_argument("before")
    diff.add_argument("after")
    diff.add_argument("-o", "--output")
    diff.add_argument("--no-impact", action="store_true", help="Skip downstream impact analysis")
    diff.add_argument("--max-changes", type=int, default=10_000)
    diff.add_argument("--max-impact-nodes", type=int, default=5_000)
    diff.add_argument("--impact-depth", type=int, default=10)
    _add_config(diff)
    _add_common(diff, cells=False)

    parts = subparsers.add_parser("parts", help="List package parts and relationships")
    parts.add_argument("workbook")
    parts.add_argument("-o", "--output")
    _add_common(parts, cells=False)

    evaluate = subparsers.add_parser(
        "evaluate",
        help="Evaluate a workbook corpus using declarative JSON Pointer assertions",
    )
    evaluate.add_argument("manifest")
    evaluate.add_argument("-o", "--output")
    evaluate.add_argument("--stop-on-failure", action="store_true")
    evaluate.add_argument("--no-diagnostics", action="store_true")
    _add_common(evaluate, cells=False)

    formula = subparsers.add_parser(
        "formula",
        help="Parse one Excel formula into an AST and static semantic summary",
    )
    formula.add_argument("formula")
    formula.add_argument("--sheet", default="Sheet1")
    formula.add_argument("--defined-name", action="append", default=[])
    formula.add_argument("--table-name", action="append", default=[])
    formula.add_argument("-o", "--output")

    risk = subparsers.add_parser(
        "risk",
        help="Run static workbook risk rules without executing formulas or connections",
    )
    risk.add_argument("workbook")
    risk.add_argument("--pack", choices=["standard", "strict", "audit"], default="standard")
    risk.add_argument("--max-findings", type=int, default=10_000)
    risk.add_argument("--minimum-formula-run", type=int, default=3)
    risk.add_argument("--inconsistent-dominance", type=float, default=0.6)
    risk.add_argument("-o", "--output")
    _add_config(risk)
    _add_common(risk, cells=False)

    lineage = subparsers.add_parser(
        "lineage",
        help="Build a static dependency graph across multiple Excel workbooks",
    )
    lineage.add_argument("inputs", nargs="+", help="Workbook files and/or directories")
    lineage.add_argument("--no-recursive", action="store_true")
    lineage.add_argument("--max-workbooks", type=int, default=1_000)
    lineage.add_argument("--include-inspections", action="store_true")
    lineage.add_argument("-o", "--output")
    _add_common(lineage, cells=False)

    benchmark = subparsers.add_parser(
        "benchmark",
        help="Measure inspection time and Python allocator peak memory",
    )
    benchmark.add_argument("workbook")
    benchmark.add_argument("--repeats", type=int, default=1)
    benchmark.add_argument("--include-cells", choices=["none", "sample", "all"], default="none")
    benchmark.add_argument("--warmup", action="store_true")
    benchmark.add_argument("-o", "--output")
    _add_common(benchmark, cells=False)

    xml_query = subparsers.add_parser(
        "xml-query",
        help="Safely query one XML part by namespace URI and/or local element name",
    )
    xml_query.add_argument("workbook")
    xml_query.add_argument("part", help="OPC part URI, for example /xl/worksheets/sheet1.xml")
    xml_query.add_argument("--local-name")
    xml_query.add_argument("--namespace")
    xml_query.add_argument("--max-results", type=int, default=20)
    xml_query.add_argument("--include-xml", action="store_true")
    xml_query.add_argument("--max-text-chars", type=int, default=2000)
    xml_query.add_argument("--max-xml-chars", type=int, default=20000)
    xml_query.add_argument("-o", "--output")
    _add_common(xml_query, cells=False)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "overview":
            options = _options(args)
            options.include_cells = "none"
            result = WorkbookInspector(args.workbook, options=options).overview()
            _json_dump(result, args.output)
        elif args.command == "inspect":
            result = WorkbookInspector(args.workbook, options=_options(args)).inspect()
            _json_dump(result, args.output)
        elif args.command == "application":
            options = _options(args)
            options.include_cells = "none"
            inspection = WorkbookInspector(args.workbook, options=options).inspect()
            steering = load_steering(args.workbook, args.config)
            _json_dump(build_application_ir(inspection, steering=steering), args.output)
        elif args.command == "export":
            inspection = WorkbookInspector(args.workbook, options=_options(args)).inspect()
            steering = load_steering(args.workbook, args.config)
            result = export_virtual_repository(
                inspection,
                args.output_dir,
                force=args.force,
                incremental=args.incremental,
                steering=steering,
                profile=args.profile,
            )
            _json_dump(result)
        elif args.command == "trace":
            options = _options(args)
            options.include_cells = "none"
            inspection = WorkbookInspector(args.workbook, options=options).inspect()
            steering = load_steering(args.workbook, args.config)
            result = trace_cell(
                build_application_ir(inspection, steering=steering),
                args.cell,
                max_depth=args.max_depth,
            )
            _json_dump(result, args.output)
        elif args.command == "diff":
            options = _options(args)
            options.include_cells = "none"
            steering = load_steering(args.after, args.config)
            result = compare_workbooks(
                args.before,
                args.after,
                inspection_options=options,
                steering=steering,
                diff_options=DiffOptions(
                    include_impact=not args.no_impact,
                    max_changes=args.max_changes,
                    max_impact_nodes=args.max_impact_nodes,
                    impact_depth=args.impact_depth,
                ),
            )
            _json_dump(result, args.output)
        elif args.command == "evaluate":
            options = _options(args)
            options.include_cells = "none"
            result = evaluate_corpus(
                args.manifest,
                inspection_options=options,
                options=EvaluationOptions(
                    stop_on_failure=args.stop_on_failure,
                    include_diagnostics=not args.no_diagnostics,
                ),
            )
            _json_dump(result, args.output)
            if result["status"] != "passed":
                return 1
        elif args.command == "parts":
            inspection = WorkbookInspector(args.workbook, options=_options(args)).inspect()
            _json_dump(
                {
                    "source": inspection["source"],
                    "parts": inspection["package"]["parts"],
                    "relationships": inspection["package"]["relationships"],
                    "diagnostics": inspection["diagnostics"],
                },
                args.output,
            )
        elif args.command == "formula":
            result = analyze_formula(
                args.formula,
                current_sheet=args.sheet,
                defined_names=args.defined_name,
                table_names=args.table_name,
            ).as_dict()
            _json_dump(result, args.output)
        elif args.command == "risk":
            options = _options(args)
            options.include_cells = "none"
            inspection = WorkbookInspector(args.workbook, options=options).inspect()
            steering = load_steering(args.workbook, args.config)
            application = build_application_ir(inspection, steering=steering)
            result = analyze_risks(
                inspection,
                ir=application,
                options=RiskOptions(
                    pack=args.pack,
                    max_findings=args.max_findings,
                    minimum_formula_run=args.minimum_formula_run,
                    inconsistent_dominance=args.inconsistent_dominance,
                ),
            )
            _json_dump(result, args.output)
        elif args.command == "lineage":
            options = _options(args)
            options.include_cells = "none"
            result = build_repository_lineage(
                args.inputs,
                options=LineageOptions(
                    recursive=not args.no_recursive,
                    max_workbooks=args.max_workbooks,
                    include_inspections=args.include_inspections,
                ),
                inspection_options=options,
            )
            _json_dump(result, args.output)
        elif args.command == "benchmark":
            result = benchmark_workbook(
                args.workbook,
                options=BenchmarkOptions(
                    repeats=args.repeats,
                    include_cells=args.include_cells,
                    warmup=args.warmup,
                ),
                inspection_options=_options(args),
            )
            _json_dump(result, args.output)
        elif args.command == "xml-query":
            options = _options(args)
            result = query_xml_part(
                args.workbook,
                args.part,
                local_name_filter=args.local_name,
                namespace_filter=args.namespace,
                max_results=args.max_results,
                include_xml=args.include_xml,
                max_text_chars=args.max_text_chars,
                max_xml_chars=args.max_xml_chars,
                limits=options.limits,
            )
            _json_dump(result, args.output)
        return 0
    except ExcelWikiError as exc:
        sys.stderr.write(json.dumps({"status": "error", "error": exc.as_dict()}, ensure_ascii=False, indent=2) + "\n")
        return 2
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
