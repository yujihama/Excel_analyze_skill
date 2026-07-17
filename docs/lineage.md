# Cross-workbook lineage

```bash
excel-app-wiki lineage ./models ./shared/rates.xlsx -o lineage.json
```

The lineage command scans `.xlsx`, `.xlsm`, `.xltx`, and `.xltm` files, extracts external formula/link/Power Query dependencies, and resolves local targets conservatively by workbook basename. Ambiguous targets use a nearest-directory heuristic and retain the resolution method. Unresolved targets become explicit external nodes.

No remote target is downloaded or opened. The result includes nodes, typed edges, unresolved dependencies, errors, and workbook dependency cycles.
