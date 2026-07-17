# Release notes: v0.2.0

Release date: 2026-07-11

## Main additions

- Shared-formula expansion and broader static formula reference analysis
- Effective style, theme, indexed-color, and differential-format resolution
- Threaded comments/persons, sparklines, pivot/query/connection/external-link parsers, and extension inventories
- Table calculated-column and totals-row formulas in the dependency graph
- `.excelwiki.json` steering
- Incremental virtual-repository regeneration
- Semantic workbook diff with bounded downstream impact analysis
- Optional MCP server and expanded LangChain tools
- Declarative corpus evaluation
- Bundled JSON Schemas for inspection, application IR, diff, steering, and evaluation documents

## Public contracts

- Package version: `0.2.0`
- Inspection schema version: `1.1`
- Application IR schema version: `1.1`
- Diff schema version: `1.0`
- Evaluation manifest/result schema version: `1.0`

The generic `inspection-v1.schema.json` accepts both inspection `1.0` and `1.1`. New integrations and effective-style fields are additive.

## Verification performed

- 18 automated tests passed
- Ruff static checks passed
- Python compilation passed
- Wheel and source distribution built successfully
- Wheel installed into a clean virtual environment
- CLI version, overview, corpus evaluation, and bundled schemas were exercised from the installed wheel
- MCP optional dependency was installed separately; seven tools were registered and workbook overview/feature calls were exercised
- Demo corpus: two cases and seven assertions passed

## Static-analysis limitations

v0.2 does not recalculate formulas, refresh data, execute VBA/ActiveX/OLE, decrypt workbooks, or parse `.xls`/`.xlsb` cell records. Power Query and slicer/timeline support is inventory-oriented. Formula analysis remains conservative and is not a complete Excel formula AST or calculation engine.
