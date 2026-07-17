# Benchmarking

```bash
excel-app-wiki benchmark workbook.xlsx --repeats 3 -o benchmark.json
```

The benchmark records elapsed inspection time and Python allocator memory via `tracemalloc`, together with workbook characteristics such as part, sheet, cell, formula, style, and shared-string counts. It does not report total process RSS and should be compared only on similar hardware, storage, Python versions, and capture settings.
