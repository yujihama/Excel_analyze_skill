# Formula analysis

v0.3 adds a static formula AST while preserving the v0.2 reference scanner as a conservative fallback.

## Output

Formula analysis includes:

- AST parse state and diagnostics
- cell/range, whole-row/column, 3-D, external-workbook, table, and defined-name references
- quoted and unquoted worksheet qualifiers, including OOXML text whose sheet name begins with a digit
- function calls and counts
- LET bindings and LAMBDA parameters/scopes
- volatile function signals
- dynamic-array function/spill candidates
- literal `INDIRECT` and constant-offset `OFFSET` resolution
- unresolved dynamic-reference reasons

```bash
excel-app-wiki formula 'LET(rate,TaxRate,FILTER(A1:A10,B1:B10>0)*rate)' \
  --sheet Calc \
  --defined-name TaxRate
```

The parser does not calculate formulas. Dynamic resolution is deliberately restricted to cases that can be derived without execution.
