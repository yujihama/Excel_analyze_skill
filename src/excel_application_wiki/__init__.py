"""Excel Application Wiki.

A read-only OOXML inspector that converts an Excel workbook into an
application-oriented intermediate representation and an agent-readable
virtual repository.
"""

from .benchmark import BenchmarkOptions, benchmark_corpus, benchmark_workbook
from .diff import DiffOptions, compare_inspections, compare_workbooks
from .evaluation import EvaluationOptions, evaluate_corpus
from .exporter import export_virtual_repository
from .formula import analyze_formula, formula_fingerprint
from .inspector import InspectionOptions, WorkbookInspector
from .ir import build_application_ir, trace_cell
from .lineage import LineageOptions, build_repository_lineage, discover_workbooks
from .raw_query import query_xml_part
from .risk import RiskOptions, analyze_risks
from .schema import load_schema, schema_names
from .steering import load_steering

__all__ = [
    "BenchmarkOptions",
    "DiffOptions",
    "EvaluationOptions",
    "InspectionOptions",
    "LineageOptions",
    "RiskOptions",
    "WorkbookInspector",
    "analyze_formula",
    "analyze_risks",
    "benchmark_corpus",
    "benchmark_workbook",
    "build_application_ir",
    "compare_inspections",
    "compare_workbooks",
    "discover_workbooks",
    "build_repository_lineage",
    "evaluate_corpus",
    "formula_fingerprint",
    "export_virtual_repository",
    "load_schema",
    "load_steering",
    "query_xml_part",
    "schema_names",
    "trace_cell",
]

__version__ = "0.3.4"
