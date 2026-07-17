# Changelog

## 0.3.4 — 2026-07-12

- Added shared formula-reference syntax for unquoted worksheet qualifiers that begin with digits, including numeric-only, 3-D, external-workbook, translated, and static dynamic-reference forms.
- Prevented an unsupported qualifier suffix from being silently reclassified as a current-sheet A1 reference.
- Restored accurate cross-sheet lineage and removed false hard-coded-constant and circular-dependency signals for numeric-leading sheet names while retaining genuine numeric literals.
- Added formula, translation, dynamic-reference, OOXML lineage, and risk regression coverage for the boundary case.

## 0.3.3 — 2026-07-12

- Added static extraction of visible DrawingML text from text boxes, shapes, connectors, and nested group shapes without OCR.
- Added relationship-driven SmartArt data-model parsing that preserves point text and records layout-dependent display semantics without rendering Office layouts.
- Replaced 20-value-only chart-cache parsing with lossless full-cache records for numeric, string, multi-level string, and literal chart sources while retaining the prior 20-value compatibility sample.
- Kept complete chart caches in per-sheet structure and projected only dependency metadata and compatibility samples into Application IR to avoid redundant large value arrays.
- Covered ChartSheet and non-series chart caches, retained excluded-sheet caches inline, isolated malformed drawing/chart parts, and made completeness states reflect discovery failures or truncation.
- Applied DrawingML/SmartArt text budgets across each sheet, bounded projected metadata as well as visible text, and continued structural SmartArt discovery after text truncation.

## 0.3.2 — 2026-07-12

- Made canonical export the default while retaining a `legacy` compatibility profile.
- Removed redundant JSON graph and convenience projections from canonical repositories without removing analysis facts.
- Interned repeated resolved cell styles and stored each captured cell once across formula, full-cell, and sample NDJSON files.
- Added streaming NDJSON writes, compact canonical IR serialization, atomic managed/state writes, per-run temporary cleanup, destination locking, reserved-path ownership checks, and partial-create cleanup.
- Preserved OpenWiki-managed instruction blocks across incremental export and documented `openwiki code --update`.
- Clarified that CLI commands are independent routes and that `export` performs the normal complete analysis without standalone intermediate JSON files.

## 0.3.1 — 2026-07-12

- Redacted credentials and token-like values from every external pivot-cache relationship by default while preserving explicit unredacted inspection mode.
- Replaced recursive risk and repository-lineage cycle detection with a deterministic iterative SCC implementation for long dependency graphs.
- Made the inspection 1.1 JSON Schema self-contained and offline-validatable.
- Added per-feature truncation flags and a stable `FEATURE_OUTPUT_TRUNCATED` diagnostic for bounded worksheet collections.
- Removed destructive `force` replacement from the agent-facing LangChain export tool while preserving explicit Python API and CLI behavior.
- Added an isolated-runtime preflight to the skill and a concise source-launcher error when the required XML dependency is not installed.
- Expanded regression coverage for redaction, export safety, offline schema validation, long dependency chains, feature truncation, and runtime setup.

## 0.3.0 — 2026-07-12

- Added a fault-tolerant Excel formula AST with function-call, operator, array-constant, reference, structured-reference, postfix spill, and implicit-intersection nodes.
- Added LET/LAMBDA lexical-scope analysis, function inventories, volatile-function signals, dynamic-array signals, and conservative static resolution for literal `INDIRECT` and constant-offset `OFFSET` expressions.
- Added dynamic-array metadata parsing from the workbook metadata part and linked cell/value metadata indexes to worksheet cells.
- Added table structured-reference resolution to concrete A1 ranges, including data, header, totals, and current-row scopes.
- Added static Power Query M extraction, query/binding/source analysis, query dependency edges, and secret redaction; unsupported binary mashups remain explicitly inventory-only.
- Added partial Data Model XML inventory and relationship extraction without executing or refreshing the model.
- Added application-risk analysis with standard, strict, and audit packs for hard-coded assumptions, inconsistent copied formulas, hidden logic, missing caches, manual calculation, broken references, cycles, volatile formulas, dynamic references, external dependencies, and saved-credential signals.
- Added multi-workbook repository lineage with local dependency resolution, unresolved external nodes, cycle detection, and bounded directory discovery.
- Added deterministic performance benchmarking using wall-clock duration and Python allocator peak-memory measurements.
- Extended the Application IR with dynamic, structured-table, Power Query, external-source, and Data Model relationships.
- Added `formula`, `risk`, `lineage`, and `benchmark` CLI commands; equivalent LangChain and MCP tools are available through optional integrations.
- Expanded virtual-repository export with formula semantics, Power Query, Data Model, external integration, dependency graph, and risk artifacts.
- Added four JSON Schemas and expanded the regression suite from 18 to 30 tests.

## 0.2.0 — 2026-07-11

- Added formula analysis for shared formulas, structured references, defined names, 3-D references, external workbooks, whole rows/columns, and spill markers.
- Added shared-formula follower expansion and normalized effective formula text.
- Added effective style/theme/indexed-color/differential-format resolution.
- Added threaded comments/persons, sparklines, richer drawing anchors, pivot metadata and record summaries, query tables, connections, external links, extension inventory, and Power Query candidate inventory.
- Added table calculated-column and totals-row formula dependencies to the application IR.
- Added `.excelwiki.json` steering and business glossary/page-plan export.
- Added incremental virtual-repository regeneration with preservation of unmanaged/OpenWiki files.
- Added semantic workbook diff and bounded downstream impact analysis.
- Added optional MCP server and expanded LangChain tools.
- Added declarative corpus evaluation with RFC 6901 JSON Pointer assertions.
- Expanded the regression suite from 9 to 18 tests, including a synthetic advanced OOXML fixture.

## 0.1.0 — 2026-07-11

- Initial MVP.
- Added safe OOXML package traversal and bounded worksheet streaming.
- Added cell, shared-string, style, date, formula, table, validation, formatting, comment, drawing, chart, and relationship inspection.
- Added application IR, dependency tracing, OpenWiki virtual repository export, optional LangChain tools, and safe raw XML queries.
- Added tests for parsing, dependency identity, date conversion, resource bounds, ZIP duplication, XML entity rejection, export, CLI, redaction, and XML queries.
