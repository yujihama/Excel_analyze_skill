# Roadmap

## v0.1 completed

- Read-only OPC/OOXML package inspection
- Safe ZIP and XML handling with resource limits
- Relationship-driven workbook and sheet discovery
- Shared strings, rich-text runs, cells, formulas, caches, styles, and date systems
- Tables, validations, conditional formatting, hyperlinks, legacy comments, drawings, images, and basic charts
- Formula and sheet dependency graph
- Application-role heuristics with evidence and confidence
- OpenWiki-compatible virtual repository export
- Optional LangChain tools
- Bounded raw XML part query by namespace/local name

## v0.2 completed

1. Shared-formula expansion and richer formula-reference extraction.
2. Effective style/theme/differential-format resolution.
3. Threaded comments, persons, sparklines, richer drawings, and extension inventories.
4. Pivot, query-table, connection, external-link, and Power Query candidate inventories.
5. `.excelwiki.json` steering.
6. Semantic diff and downstream impact analysis.
7. Incremental Wiki regeneration.
8. MCP and LangChain integrations.
9. Declarative corpus evaluation.
10. Table formula dependencies.

## v0.3 completed

1. Formula AST with fallback diagnostics, future-function prefixes, arrays, operators, and function cataloguing.
2. LET/LAMBDA lexical scopes and local-symbol resolution.
3. Dynamic-array candidates plus `sheetMetadata`/`futureMetadata` linkage.
4. Conservative static resolution for literal `INDIRECT` and constant-offset `OFFSET`.
5. Precise table structured-reference resolution for headers, totals, data body, columns, and current-row context when known.
6. Static Power Query M extraction: queries, LET bindings, query dependencies, source calls, and redaction.
7. Data Model candidate inventory and XML relationship extraction where readable.
8. Cross-workbook repository lineage with local resolution, unresolved inventory, and cycle detection.
9. Static risk packs for constants, formula inconsistencies, hidden logic, caches/calculation mode, broken references, cycles, volatility, dynamic references, external dependencies, and credential signals.
10. Formula, risk, lineage, and benchmark JSON Schemas.
11. Enhanced virtual-repository export for formula semantics, integrations, Data Model, and risk findings.
12. New MCP/LangChain tools for formula semantics, risk, and repository lineage.
13. Repeatable benchmark command and expanded regression suite.
14. DrawingML shape/group text, SmartArt diagram point text, and complete lossless chart-cache extraction without OCR or workbook execution.

## v0.4 priorities

1. Build a token-preserving, grammar-versioned Excel formula parser with locale-aware import/export normalization.
2. Expand chart semantics beyond complete cache capture: axis IDs/crossing, secondary axes, combo-chart groups, trendlines, error bars, data labels, formatting, and cache consistency checks.
3. Expand PivotTable/PivotCache semantics: hierarchies, grouping, filters, calculated members/items, OLAP metadata, slicer/timeline relationships, and cache staleness signals.
4. Decode more DataMashup and Data Model binary containers through isolated optional parsers while retaining strict resource limits.
5. Add stronger Power Query M grammar coverage, privacy/firewall metadata, parameter lineage, and query-folding indicators without refresh execution.
6. Add repository-level semantic diff and blast-radius analysis across workbook dependency graphs.
7. Add configurable organization rule packs, suppressions, baselines, and SARIF export.
8. Expand evaluation with Excel-generated fixtures across Office versions, locales, compatibility modes, and repair/corruption cases.
9. Add process-RSS and I/O benchmarks for million-row, high-style-cardinality, high-shared-string-cardinality, and relationship-heavy workbooks.
10. Add optional `.xlsb`, VBA, and OLE analysis adapters through the same Application IR.

## Explicitly separate components

- `.xls` BIFF parser
- `.xlsb` BIFF12 parser
- VBA project semantic parser
- OLE/ActiveX parser
- password decryption layer
- formula calculation engine

These components should connect through the same application IR rather than being embedded in the OOXML inspector.
