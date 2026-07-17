# Semantic workbook diff

`excel-app-wiki diff` compares normalized workbook semantics rather than ZIP byte order or XML formatting.

## Compared sections

- workbook properties, calculation settings, protection, format, and style summary
- sheets and likely sheet renames
- formula cells using effective formula text after shared-formula expansion
- defined names
- tables and table columns/formulas
- charts
- connections
- external links
- pivot caches

Each section reports added, removed, modified, counts, and truncation state.

## Static impact analysis

When formulas change, the after-version application IR is traversed downstream through dependency edges. The report includes impacted nodes and affected sheets.

This is a static reachability result. It does not prove that recalculated values or visible output will change. Excel runtime behavior, volatile functions, macros, external refreshes, and add-ins are not executed.

## Usage

```bash
excel-app-wiki diff before.xlsx after.xlsx \
  --max-changes 10000 \
  --max-impact-nodes 5000 \
  --impact-depth 10 \
  -o diff.json
```

Disable impact traversal when only semantic changes are needed:

```bash
excel-app-wiki diff before.xlsx after.xlsx --no-impact
```

Limits are reflected in truncation flags and should be checked before claiming completeness.
