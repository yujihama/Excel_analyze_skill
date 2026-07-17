---
name: excel-application-wiki
description: >
  Inspect OOXML-based Excel workbooks as static applications. Use this skill
  when spreadsheet libraries omit formulas, relationships, effective styles,
  threaded comments, validations, drawings, pivots, external dependencies,
  hidden metadata, formula ASTs, static risk analysis, cross-workbook lineage,
  extension inventory, semantic change analysis, or when an
  agent-readable OpenWiki-style repository is needed. The skill never
  recalculates formulas or executes embedded/external content.
---

# Excel Application Wiki

## Primary goal

Read an `.xlsx`, `.xlsm`, `.xltx`, or `.xltm` package without modifying it, resolve OOXML parts and relationships deterministically, build an application-oriented intermediate representation, and optionally export or compare agent-readable projections.

## Use this skill when

- The workbook should be understood as an application rather than only a table.
- Exact formula text, expanded shared formulas, and cached values must be distinguished.
- Cell, range, table, table-column, defined-name, chart, pivot, query, connection, and external-workbook dependencies must be traced.
- Effective styles, theme colors, differential formats, validations, threaded comments, DrawingML object text, SmartArt point text, pivots, connections, or hidden metadata are needed.
- Two workbook versions should be compared semantically with downstream impact analysis.
- LET/LAMBDA scopes, dynamic arrays, volatile functions, or static `INDIRECT`/`OFFSET` resolution are required.
- A workbook or repository should be screened for static risk signals.
- Dependencies across multiple workbook files should be inventoried.
- OpenWiki, Deep Agents, LangChain, MCP, or another documentation agent needs a compact codebase-like projection.
- A normalized fact must be traceable to its OOXML part and address.

## Do not use this skill for

- Editing, recalculating, repairing, signing, or encrypting workbooks.
- Executing VBA, ActiveX, OLE, Office Scripts, add-ins, external links, connections, or Power Query.
- Binary `.xls` or `.xlsb` cell parsing.
- Password decryption.
- Claiming formula or pivot caches represent current recalculated results.
- OCR, screenshot interpretation, or exact SmartArt layout/render-order reconstruction.
- Claiming inventory-only extension parsers provide complete business semantics.

## Routing workflow

Treat commands as independent analysis routes, not mandatory sequential phases. Do not run every command against the same workbook.

1. Before first use, create an isolated Python environment, install the local package, and verify the CLI starts.
2. Choose one primary route:
   - Run `export --profile canonical` for the normal complete workbook-to-repository analysis.
   - Run `overview` only for a quick inventory when no repository is needed.
   - Run `inspect`, `application`, or `risk` only when that standalone JSON is an explicit deliverable.
   - Run `diff` only for two-version comparison and `lineage` only for a multi-workbook repository.
3. After `export`, inspect `application.json.analysis_scope`, `manifest/export-layout.json.inspection_options`, `manifest/feature-coverage.json`, each `sheets/*/structure.json.truncated`, and both diagnostics files before making completeness claims. Distinguish parser completeness from bounded non-formula cell projection.
4. Run `trace`, `formula`, or `xml-query` only for focused follow-up questions. Prefer stdout; persist a separate JSON only when requested.
5. Run `export --incremental --profile canonical` for refreshes so obsolete managed projections are removed while user/OpenWiki files are preserved.
6. Apply `.excelwiki.json` steering only as an explicit inferred/curation layer.
7. Keep `source_fact`, `derived_fact`, and `inferred_fact` distinct, state that analysis is static, and respect every output/traversal/truncation limit.

`export` internally performs package validation and normalized inspection, loads steering, builds the Application IR, runs static risk analysis, writes the managed repository, updates state atomically, and removes obsolete managed files. It does not require or create sibling `inspection.json`, `application.json`, or `risk.json` intermediates. Temporary writer files use per-run directories under `.excel-app-wiki/tmp/` and are removed after success or failure. A sibling lock rejects concurrent exports to the same destination.

## Runtime preflight

Run from the skill directory before the first analysis. Use the environment's Python executable for every later command.

```powershell
python -m venv .venv
$Python = (Resolve-Path .\.venv\Scripts\python.exe).Path
& $Python -m pip install .
& $Python scripts\excel_app_wiki.py --help
```

The commands below are PowerShell and reuse `$Python`. On POSIX systems, use `.venv/bin/python` in its place. Stop and report the installation error if dependency setup fails; do not continue with a partial runtime.

## Core commands

```powershell
# Normal complete route: run this without the standalone commands below.
& $Python scripts\excel_app_wiki.py export workbook.xlsx .\excel-app-repository --profile canonical
& $Python scripts\excel_app_wiki.py export workbook.xlsx .\excel-app-repository --incremental --profile canonical

# Alternative or focused routes.
& $Python scripts\excel_app_wiki.py overview workbook.xlsx
& $Python scripts\excel_app_wiki.py inspect workbook.xlsx --include-cells sample -o inspection.json
& $Python scripts\excel_app_wiki.py application workbook.xlsx --config .excelwiki.json -o application.json
& $Python scripts\excel_app_wiki.py trace workbook.xlsx '集計!F24' --max-depth 8
& $Python scripts\excel_app_wiki.py diff before.xlsx after.xlsx --impact-depth 10 -o diff.json
& $Python scripts\excel_app_wiki.py xml-query workbook.xlsx /xl/worksheets/sheet1.xml --local-name ext --max-results 20
& $Python scripts\excel_app_wiki.py evaluate corpus.json -o evaluation.json
& $Python scripts\excel_app_wiki.py formula 'LET(x,A1*2,x+B1)' --sheet Calc -o formula-analysis.json
& $Python scripts\excel_app_wiki.py risk workbook.xlsx --pack standard -o risk.json
& $Python scripts\excel_app_wiki.py lineage .\workbooks --max-workbooks 1000 -o lineage.json
& $Python scripts\excel_app_wiki.py benchmark workbook.xlsx --repeats 3 -o benchmark.json
```

To let OpenWiki produce narrative documentation, export the repository, change into it, then run:

```bash
npm install -g openwiki  # once, only if the command is unavailable
openwiki code --init
```

After an incremental workbook export, refresh existing documentation with:

```bash
openwiki code --update
```

Incremental export preserves one complete `<!-- OPENWIKI:START -->…<!-- OPENWIKI:END -->` block in both root instruction files.

## Inspection output contract

An inspection includes:

- source metadata and package hash
- workbook format, macro state, date system, calculation properties, protection, and defined names
- package parts and relationship graph
- cells, raw and typed values, formulas, shared-formula expansion, caches, effective styles, and provenance
- table formulas, validations, conditional formatting, links, legacy/threaded comments, persons, sparklines, DrawingML shape/group text, SmartArt point text, images, charts, pivots, and query tables
- complete ordered chart caches for numeric, string, multi-level string, and literal sources on worksheets and ChartSheets, including non-series cache containers; compatibility samples remain capped at 20 values
- connection, external-link, pivot-cache, slicer/timeline, Power Query M, and Data Model inventories/partial semantics
- formula AST, function catalog, LET/LAMBDA scope, volatility, dynamic-reference, dynamic-array, and cell metadata records
- feature coverage, stable diagnostics, and explicit static-analysis limitations

## Application IR contract

The IR contains canonical nodes and typed edges. Important edge types include:

```text
contains
reads_from
reads_from_name
reads_from_table
reads_from_column
reads_from_structured_range
reads_from_dynamic
reads_from_external_source
depends_on_query
data_model_relationship
refers_to
visualizes
uses_cache
refreshes_from
integrates_with
depends_on_external
```

Table calculated-column and totals-row formulas are treated as logic and can produce dependency edges.

## Steering contract

A discovered or explicit `.excelwiki.json` may define:

- `language`
- `sheet_roles`
- `semantic_hints`
- `exclude_sheets`
- `business_terms`
- `workbook_notes`
- `pages`
- `options`

Steering never changes source facts. It changes classification and documentation projection only.

## Virtual repository contract

The export contains:

- `README.md`, `AGENTS.md`, and a compact `CLAUDE.md` pointer
- compact `application.json` as the canonical full Application IR
- `manifest/`, including export layout, feature coverage, and a resolved-cell-style catalog
- `sheets/`, with each captured cell stored once across formula, full-cell, and sample NDJSON files
- `graphs/data-lineage.mmd` as a compact sheet-level view; detailed edges remain in `application.json`
- `symbols/`
- `integrations/`
- `diagnostics/` including deterministic risk findings
- `raw-inventory/`
- `wiki/`
- managed-state metadata for incremental refresh

The default `canonical` profile omits JSON graph copies and other exact convenience projections. Use `--profile legacy` only for a consumer that still requires the previous redundant layout. Incremental canonical export safely removes retired managed files listed in prior state and never deletes unmanaged user/OpenWiki files.

## Safety invariants

- Treat every workbook as untrusted input.
- Never extract arbitrary ZIP paths.
- Reject duplicate, encrypted, or escaping part names.
- Enforce ZIP, XML, output, and graph limits.
- DrawingML and SmartArt text projections share per-sheet record/character limits and report truncation without suppressing later SmartArt relationships.
- Serialized chart-cache points are not sample-truncated; completeness is bounded by the configured XML-part limit, and a rejected/unresolved chart part is reported as incomplete rather than silently sampled.
- Reject DTD and entity declarations.
- Never execute or fetch embedded/external content.
- Redact token-like URL values and connection-string secrets by default.
- Do not include unredacted secrets in generated prose.

## Risk contract

Risk output is static and deterministic. A finding is a review signal with `rule_id`, severity, evidence, location, remediation, and confidence. Never describe a signal as proof that a workbook is incorrect.

## Repository-lineage contract

Lineage scans local OOXML workbooks only. It never downloads external targets. Local resolution is conservative and records ambiguous or unresolved dependencies explicitly.

## Formula-AST contract

AST parsing preserves the older lexical reference scan as a fallback. `INDIRECT` and `OFFSET` are resolved only when their reference text/base and offsets are statically constant. Other dynamic references remain unresolved with reasons.
