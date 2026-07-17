# Static risk analysis

```bash
excel-app-wiki risk workbook.xlsx --pack standard -o risk.json
```

Available packs are `standard`, `strict`, and `audit`. They share deterministic rules but use different severity mappings.

Current rules detect signals for:

- hard-coded numeric constants
- inconsistent formulas in contiguous copied-formula runs
- hidden/very-hidden calculation logic and hidden names
- missing formula caches and manual calculation mode
- broken `#REF!` references
- static circular dependency components
- volatile functions
- unresolved dynamic references
- external links/connections
- saved-password metadata

A finding is not proof of a defect. Each finding includes evidence, location, remediation, confidence, and a stable ID.
