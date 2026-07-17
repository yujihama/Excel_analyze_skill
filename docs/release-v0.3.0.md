# Excel Application Wiki v0.3.0

v0.3.0 extends the read-only OOXML analyzer from workbook-level documentation into a deeper static application-analysis platform.

## Added

- Formula AST, function catalogue, LET/LAMBDA scopes, dynamic-array/volatile-function signals, and safe fallback diagnostics
- Static literal `INDIRECT` and constant-offset `OFFSET` resolution
- Dynamic-array workbook metadata and cell/value metadata linkage
- Structured table reference resolution to concrete ranges when context is known
- Static Power Query M query/source/dependency extraction with redaction
- Data Model candidate and relationship analysis where XML is readable
- Cross-workbook repository lineage and cycle detection
- Deterministic static risk packs
- Formula, risk, lineage, and benchmark commands and JSON Schemas
- Formula/integration/risk units in the virtual repository
- Formula, risk, and lineage MCP/LangChain tools
- 12 v0.3 regression tests, for 30 total

## Compatibility

- Existing v0.2 CLI commands and Python APIs remain available.
- Inspection and Application IR schema versions remain `1.1` because v0.3 fields are additive.
- New standalone documents use schema version `1.0`.

## Static boundary

No formula, VBA, connection, Power Query, Data Model, external link, or embedded object is executed. Binary mashup/model content may remain inventory-only.
