# Excel Application Wiki

Excel Application Wiki is a read-only OOXML static analyzer that treats an Excel workbook as an application rather than only as a grid. It resolves package relationships, normalizes workbook semantics, builds an application-oriented dependency graph, compares workbook versions, and exports an agent-readable virtual repository for OpenWiki, LangChain, Deep Agents, MCP clients, or manual review.

The analyzer never recalculates formulas, refreshes external data, or executes embedded content.

## v0.3 capabilities

### Deterministic OOXML inspection

- Safe OPC ZIP access with entry, size, compression-ratio, encryption, duplicate-name, and path validation
- Relationship-driven discovery of workbook, worksheet, style, theme, shared-string, table, drawing, chart, pivot, connection, external-link, and extension parts
- Streaming worksheet parsing with bounded cell and feature capture
- Shared strings, inline strings, rich-text runs, typed cell values, formula caches, and 1900/1904 date systems
- Effective style resolution across `cellXfs`, `cellStyleXfs`, themes, indexed colors, borders, fills, fonts, number formats, and differential formats
- Formulas kept separate from cached values
- Shared-formula follower expansion with relative and absolute A1 translation
- Static extraction of cell/range, whole-row/column, 3-D, external-workbook, structured-table, and defined-name references
- Formula AST with function calls, operators, arrays, future-function prefixes, LET/LAMBDA scopes, volatility, dynamic-array candidates, and parse fallback diagnostics
- Conservative static resolution for literal `INDIRECT` and constant-offset `OFFSET` references
- Dynamic-array `sheetMetadata`/`futureMetadata` parsing and cell/value metadata linkage
- Table calculated-column and totals-row formula analysis
- Data validation, conditional formatting, hyperlinks, legacy and threaded comments, persons, sparklines, drawings, images, and chart-series metadata
- DrawingML text from text boxes, shapes, connectors, and nested group shapes; SmartArt point text resolved through diagram-data relationships (no OCR or Office layout rendering)
- Complete ordered chart caches for numeric, string, multi-level string, and literal sources across worksheets and ChartSheets, including non-series caches, raw indexes/counts, and empty-value state; the legacy first-20 sample remains available
- Pivot table/cache, cache-record summary, query table, external link, connection, and slicer/timeline inventory
- Static Power Query M extraction with query bindings, dependencies, source calls, and secret redaction; Data Model relationship inventory/partial XML interpretation
- Stable diagnostics, provenance, unsupported/opaque coverage states, and secret redaction

### Application model and documentation projection

- Workbook, sheet, formula cell, range, table, table column, defined name, chart, pivot, query table, connection, and external workbook nodes
- Dependency edges such as `reads_from`, `reads_from_name`, `reads_from_table`, `reads_from_column`, `visualizes`, `uses_cache`, `refreshes_from`, and `depends_on_external`
- Sheet-role and workbook-type inference with evidence and confidence
- `.excelwiki.json` steering for role overrides, exclusions, business terms, notes, language, and Wiki page plans
- Virtual repository export with Markdown, JSON, NDJSON, Mermaid, diagnostics, manifests, and OpenWiki/agent guidance
- Canonical export layout that stores complete facts once, interns resolved styles, and omits redundant JSON graph copies
- Incremental export that updates managed files while preserving user-created and OpenWiki-generated content
- Exported formula semantics, Power Query, Data Model, and risk-analysis units for DeepWiki/OpenWiki-style agents

### Change analysis and integrations

- Semantic workbook diff for sheets, formulas, defined names, tables, charts, styles, connections, external links, and pivot caches
- Formula comparison after shared-formula expansion
- Static downstream impact analysis for modified formulas
- Optional LangChain tools
- Optional MCP server using the official Python SDK
- Declarative corpus evaluator using RFC 6901 JSON Pointer assertions
- Static risk rule packs for constants, copied-formula inconsistencies, hidden logic, cache/calculation signals, broken references, cycles, volatility, dynamic references, external dependencies, and saved-credential signals
- Repository-wide workbook lineage with local target resolution, unresolved dependency inventory, and cycle detection
- Repeatable inspection benchmark output for elapsed time and Python allocator peak memory

## Installation

```bash
python -m venv .venv
. .venv/bin/activate
pip install -e .
```

PowerShell:

```powershell
python -m venv .venv
$Python = (Resolve-Path .\.venv\Scripts\python.exe).Path
& $Python -m pip install -e .
```

Optional integrations:

```bash
python -m pip install -e '.[langchain]'
python -m pip install -e '.[mcp]'
python -m pip install -e '.[integrations]'
```

PowerShell without environment activation:

```powershell
& $Python -m pip install -e '.[integrations]'
```

After installing runtime dependencies, the source-checkout launcher can be used directly:

```powershell
& $Python scripts\excel_app_wiki.py --help
```

## CLI examples

The examples below assume the virtual environment is activated. In PowerShell without activation, invoke `.\.venv\Scripts\excel-app-wiki.exe` explicitly.

Commands are independent routes, not sequential phases. Running `inspect`, `application`, `risk`, and `export` in sequence reparses the workbook and persists redundant artifacts.

### Run the normal complete analysis

```bash
excel-app-wiki export workbook.xlsx ./excel-app --profile canonical
```

This one command performs normalized inspection, Application IR construction, static risk analysis, and managed repository generation. It does not require or create sibling `inspection.json`, `application.json`, or `risk.json` intermediates. Verify completeness through `application.json`, `manifest/export-layout.json` capture options, `manifest/feature-coverage.json`, per-sheet `structure.json` truncation flags, and `diagnostics/`. Formula analysis and non-formula cell projection have separate bounds.

### Request a standalone projection

Use these only when the individual JSON is the requested deliverable:

```bash
excel-app-wiki overview workbook.xlsx
excel-app-wiki inspect workbook.xlsx -o inspection.json
excel-app-wiki application workbook.xlsx -o application.json
```

Full cell capture is opt-in and bounded:

```bash
excel-app-wiki inspect workbook.xlsx \
  --include-cells all \
  --max-cells 500000 \
  -o inspection.json
```

### Trace static dependencies

```bash
excel-app-wiki trace workbook.xlsx "集計!F24" --max-depth 8
```

### Compare workbook versions

```bash
excel-app-wiki diff before.xlsx after.xlsx \
  --impact-depth 10 \
  -o workbook-diff.json
```

### Export an OpenWiki/agent repository

```bash
excel-app-wiki export workbook.xlsx ./excel-app --profile canonical
cd ./excel-app
npm install -g openwiki  # once, only if needed
openwiki code --init
```

Subsequent refreshes can preserve user and OpenWiki files:

```bash
excel-app-wiki export workbook.xlsx ./excel-app --incremental --profile canonical
```

Canonical export is the default and removes obsolete managed projections during incremental refresh while preserving unmanaged user/OpenWiki files. Complete chart-cache values live once in each included sheet's `structure.json`; `application.json` keeps formulas, dependency metadata, cache counts, and the 20-value compatibility sample. If steering excludes a sheet directory, that sheet's complete caches remain inline in `application.json` so no source fact is lost. Use `--profile legacy` only when an older consumer requires the previous redundant JSON graph files. Writer temporary files use isolated per-run directories under `.excel-app-wiki/tmp/` and are cleaned after success or failure; a destination lock rejects concurrent exports to the same repository.

Then refresh OpenWiki documentation while preserving its managed instruction blocks:

```bash
cd ./excel-app
openwiki code --update
```


### Analyze one formula

```bash
excel-app-wiki formula 'LET(rate,TaxRate,FILTER(A1:A10,B1:B10>0)*rate)' \
  --sheet Calc \
  --defined-name TaxRate \
  -o formula-analysis.json
```

### Run static risk rules

```bash
excel-app-wiki risk workbook.xlsx --pack standard -o risk.json
```

The `strict` pack raises the severity of several review signals. No formula, macro, connection, or query is executed.

### Build cross-workbook lineage

```bash
excel-app-wiki lineage ./finance-models ./shared/rates.xlsx \
  --max-workbooks 1000 \
  -o lineage.json
```

Local dependencies are resolved conservatively by workbook basename. Ambiguous and unresolved targets remain explicit.

### Benchmark inspection

```bash
excel-app-wiki benchmark workbook.xlsx --repeats 3 -o benchmark.json
```

The memory metric is Python allocator peak memory from `tracemalloc`, not total process RSS.

### Safely inspect a raw OOXML element

```bash
excel-app-wiki xml-query workbook.xlsx \
  /xl/worksheets/sheet1.xml \
  --local-name sparklineGroup \
  --max-results 20
```

The XML query is intentionally limited to namespace/local-name filtering. It does not accept arbitrary XPath, XSLT, extension functions, or external-resource access.

## Steering with `.excelwiki.json`

Place `.excelwiki.json` next to the workbook or pass `--config` explicitly:

```json
{
  "language": "ja",
  "sheet_roles": {
    "入力": "input",
    "計算": "calculation",
    "ダッシュボード": "dashboard"
  },
  "exclude_sheets": ["一時_*"],
  "business_terms": {
    "粗利": "売上高から売上原価を控除した金額"
  },
  "workbook_notes": [
    {
      "content": "月次締め後に更新する",
      "author": "経理部"
    }
  ],
  "pages": [
    {
      "title": "売上計算",
      "purpose": "入力から帳票までの計算経路を説明する"
    }
  ]
}
```

See [docs/steering.md](docs/steering.md) for the complete contract.

## LangChain tools

```python
from excel_application_wiki.langchain_tools import create_langchain_tools

tools = create_langchain_tools()
```

The adapter exposes inspection, application-model, dependency-trace, formula-AST, risk, repository-lineage, semantic-diff, export, and bounded XML-query tools. LangChain is not required by the core parser.

## MCP server

```bash
pip install -e '.[mcp]'
excel-app-wiki-mcp --transport stdio
```

Available tools include workbook overview, application model, cell trace, normalized feature read, package inventory, bounded XML query, formula semantics, risk analysis, repository lineage, and workbook comparison. See [docs/mcp.md](docs/mcp.md).

## Corpus evaluation

Create a manifest with assertions against normalized inspection or application output:

```json
{
  "schema_version": "1.0",
  "cases": [
    {
      "name": "monthly report",
      "workbook": "monthly-report.xlsx",
      "projection": "inspection",
      "assertions": [
        {"pointer": "/status", "op": "eq", "expected": "ok"},
        {"pointer": "/sheets", "op": "length_gte", "expected": 3}
      ]
    }
  ]
}
```

Run it with:

```bash
excel-app-wiki evaluate corpus.json -o evaluation.json
```

See [docs/evaluation.md](docs/evaluation.md).

## Python API

```python
from excel_application_wiki import (
    InspectionOptions,
    LineageOptions,
    RiskOptions,
    WorkbookInspector,
    analyze_formula,
    analyze_risks,
    benchmark_workbook,
    build_application_ir,
    build_repository_lineage,
    compare_workbooks,
    export_virtual_repository,
    load_steering,
)

inspection = WorkbookInspector(
    "workbook.xlsx",
    options=InspectionOptions(include_cells="none"),
).inspect()

steering = load_steering("workbook.xlsx")
application = build_application_ir(inspection, steering=steering)
export_virtual_repository(
    inspection,
    "excel-app",
    steering=steering,
    incremental=True,
    profile="canonical",
)

difference = compare_workbooks("before.xlsx", "after.xlsx", steering=steering)
formula = analyze_formula("LET(x,A1*2,x+B1)", current_sheet="Calc").as_dict()
risk = analyze_risks(inspection, ir=application, options=RiskOptions(pack="standard"))
lineage = build_repository_lineage(["models/"], options=LineageOptions())
benchmark = benchmark_workbook("workbook.xlsx")
```

## Static-analysis boundary

The following are deliberately not executed:

- formula recalculation or user-defined functions
- Power Query refresh
- external workbook or database refresh
- VBA, ActiveX, OLE, Office Scripts, or add-ins
- pivot-cache refresh
- volatile/runtime event behavior

Power Query M is parsed only when readable static text can be recovered; binary mashup containers and Data Model parts may remain inventory-only. Slicer/timeline, VBA, ActiveX, OLE, and unknown vendor extensions may also remain partial or opaque. Cached formula and pivot values can be stale.

Binary `.xls` and `.xlsb`, encrypted packages, formula execution, VBA semantics, and OLE/ActiveX semantics remain separate parser/runtime concerns.

## Development

```bash
python -m pip install -e '.[dev]'
pytest
python -m build
```

The regression suite contains 81 tests covering the v0.1/v0.2 baseline plus v0.3 formula AST, LET/LAMBDA scope, dynamic-reference resolution, numeric-leading worksheet qualifiers, structured-range resolution, dynamic-array metadata, Power Query M parsing, risk rules, repository lineage, schemas, benchmark output, canonical/legacy export, atomic and path-safe cleanup across supported Python versions, output locking, OpenWiki marker preservation, collision-safe graph rendering, redaction, long dependency graphs, DrawingML/SmartArt text, ChartSheet and full-cache capture, truncation reporting, and agent-facing export safety.
