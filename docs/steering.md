# `.excelwiki.json` steering

Steering adds curated business context to application classification and Wiki projection without changing OOXML source facts.

## Discovery order

When no explicit `--config` path is supplied, the loader checks:

1. `.excelwiki.json` in the workbook directory
2. `<workbook-stem>.excelwiki.json` next to the workbook

An explicit path takes precedence.

## Fields

```json
{
  "language": "ja",
  "sheet_roles": {
    "入力": "input",
    "計算*": "calculation"
  },
  "semantic_hints": {
    "dashboard_sheets": ["経営ダッシュボード"]
  },
  "exclude_sheets": ["一時_*", "検証用"],
  "business_terms": {
    "粗利": "売上高から売上原価を控除した金額"
  },
  "workbook_notes": [
    {"content": "月次締め後に更新する", "author": "経理部"}
  ],
  "pages": [
    {
      "title": "売上計算",
      "purpose": "入力から帳票までの計算経路を説明する",
      "scope": {"sheets": ["入力", "計算"]}
    }
  ],
  "options": {}
}
```

### `language`

Free-form language hint for downstream documentation. The core parser does not translate content.

### `sheet_roles`

Maps exact sheet names or glob patterns to one of:

```text
input
calculation
data
report
dashboard
support_hidden
mixed
unknown
```

Overrides are represented as inferred facts with confidence `1.0` and a steering evidence marker.

### `semantic_hints`

Alternative grouped role hints:

```text
input_sheets
calculation_sheets
data_sheets
report_sheets
dashboard_sheets
support_sheets
```

A direct `sheet_roles` entry has precedence.

### `exclude_sheets`

Exact names or glob patterns excluded from generated Wiki pages and per-sheet files. Excluded sheets remain in the application IR with `excluded_from_wiki: true` so dependencies are not silently removed.

### `business_terms`

A map of term to definition, or a list of `{term, definition}` records. Export writes a business glossary and embeds the terms in the workbook node.

### `workbook_notes`

Strings or objects containing `content`. Notes are included in repository guidance and may include author or other descriptive fields.

### `pages`

Curated page-plan entries. Each requires a title; other fields are preserved for downstream agents.

### `options`

Reserved extension object. Unknown options are retained but do not alter parser safety invariants.

## Safety and provenance

The normalized steering record includes its absolute source path and SHA-256. Steering may influence classification and export scope but never rewrites formula, relationship, style, cell, or integration facts.
