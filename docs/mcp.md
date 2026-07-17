# MCP server

The MCP integration is optional and delegates workbook parsing to the same deterministic core used by the CLI.

## Install and run

```bash
pip install -e '.[mcp]'
excel-app-wiki-mcp --transport stdio
```

For a host that supports Streamable HTTP:

```bash
excel-app-wiki-mcp --transport streamable-http
```

## Exposed tools

- `workbook_overview`
- `workbook_application`
- `trace_cell_dependencies`
- `read_workbook_feature`
- `list_package_parts`
- `query_workbook_xml`
- `analyze_formula_semantics`
- `analyze_workbook_risks`
- `analyze_workbook_repository`
- `compare_workbook_versions`

`read_workbook_feature` accepts a bounded allow-list, including formulas, tables, charts, drawings, SmartArt, pivots, styles, connections, Power Query, and Data Model output. `query_workbook_xml` accepts only a part URI, namespace URI, local name, and output limits; it does not expose arbitrary XPath or code execution.

## Security boundary

The server does not fetch external relationships, refresh data, execute formulas, or execute VBA/ActiveX/OLE. Formula, risk, and lineage tools are static analyses. File access control and allowed path policy remain the responsibility of the MCP host or process sandbox.
