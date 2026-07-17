# Corpus evaluation

The evaluator runs normalized inspections or application projections for a set of workbooks and evaluates declarative assertions.

## Manifest

```json
{
  "schema_version": "1.0",
  "cases": [
    {
      "name": "monthly report inspection",
      "workbook": "fixtures/monthly.xlsx",
      "projection": "inspection",
      "assertions": [
        {"pointer": "/status", "op": "eq", "expected": "ok"},
        {"pointer": "/sheets", "op": "length_gte", "expected": 3},
        {"pointer": "/integrations/connections", "op": "length_eq", "expected": 1}
      ]
    },
    {
      "name": "monthly report application",
      "workbook": "fixtures/monthly.xlsx",
      "projection": "application",
      "config": ".excelwiki.json",
      "assertions": [
        {"pointer": "/statistics/connection_count", "op": "eq", "expected": 1}
      ]
    }
  ]
}
```

Workbook and configuration paths are resolved relative to the manifest.

## Operators

```text
eq
ne
exists
not_exists
truthy
falsy
length_eq
length_gte
contains
gte
lte
```

Pointers use RFC 6901 syntax. No expression language or arbitrary Python evaluation is used.

## Run

```bash
excel-app-wiki evaluate corpus.json -o evaluation.json
```

Exit status is `0` when all cases pass, `1` when assertions fail, and `2` for a structured parser/configuration error.

Use `--stop-on-failure` to stop after the first failed case and `--no-diagnostics` to omit workbook diagnostics from the report.
