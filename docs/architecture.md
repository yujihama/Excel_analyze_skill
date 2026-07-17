# Architecture

```text
.xlsx / .xlsm / .xltx / .xltm
                |
                v
        OOXMLPackage
        - ZIP/OPC validation
        - content types
        - relationship graph
        - bounded part access
                |
                v
      WorkbookInspector
        - workbook and sheets
        - shared strings
        - style/theme resolution
        - streamed cells
        - formula AST + caches
        - metadata / Power Query / Data Model
                |
                v
  Normalized Inspection (schema 1.1)
        |          |          |             |
        v          v          v             v
 Application IR  Diff      Risk Rules   Corpus Evaluation
        |          |          |
        v          v          v
 Virtual Repo   Impact    Review Report
        |
        +--> OpenWiki / Deep Agents / LangChain
        +--> MCP server

Multiple workbooks
        |
        v
 Repository Lineage
 - local dependency resolution
 - unresolved targets
 - workbook cycles
```

CLI commands select branches of this graph; they are not required sequential phases. The normal repository route invokes `export`, which runs inspection, Application IR construction, risk analysis, and repository writing in one process. Standalone `inspect`, `application`, and `risk` commands are alternative final projections.

## Layer responsibilities

### 1. Package layer

`OOXMLPackage` treats a workbook as an OPC package. It discovers parts through content types and relationships instead of fixed ZIP paths. It enforces path, entry-count, expanded-size, single-part-size, compression-ratio, encryption, duplicate-entry, DTD, and entity limits.

External relationships are represented but never fetched. Embedded executable content is represented but never executed.

### 2. Deterministic inspection layer

`WorkbookInspector` resolves OOXML into normalized records while retaining provenance. Important invariants are:

- formula text and cached value remain separate
- shared-formula followers retain raw text and receive derived `effective_text`
- raw numeric serials remain available after date/time classification
- style indexes remain available after effective-style resolution
- unsupported or unknown content is inventoried rather than treated as absent
- worksheet cell parsing is streamed and output capture is bounded
- dynamic-array cell/value metadata is linked without executing spills
- readable Power Query M and Data Model XML are interpreted statically; binary parts remain explicit inventory
- DrawingML text is read from shape text bodies and nested group children without OCR
- SmartArt text is read from related diagram data parts; actual visibility and display order remain layout-dependent
- chart caches preserve every serialized point and raw index/count/value state across worksheet charts, ChartSheets, and non-series cache containers; the first-20 field is a derived compatibility sample

The inspection document remains schema version `1.1`; v0.3 additions are backward-compatible fields.

### 3. Formula, symbol, and metadata layer

The formula analyzer combines two representations:

1. the established conservative reference scanner
2. a v0.3 AST for functions, operators, arrays, groups, names, references, and structured references

The AST supports LET/LAMBDA lexical scopes, future-function prefixes, volatile/dynamic-array signals, and bounded parse diagnostics. Literal `INDIRECT` and constant-offset `OFFSET` are resolved only when no execution is needed. Unresolved dynamic references remain explicit.

Shared formulas are expanded by translating relative A1 components from master to follower cells. Structured table references are resolved using table geometry and current-row context when available.

### 4. Application IR

The IR maps workbook structures to canonical nodes and edges. Nodes include workbook, sheet, formula cell, range, table, table column, defined name, chart, pivot table/cache, query table, connection, Power Query, external source, Data Model table, and external workbook. Full chart-cache arrays remain in per-sheet structure records; chart nodes retain formulas, cache metadata, and bounded compatibility samples so canonical export does not duplicate large value arrays. When steering excludes a sheet structure from export, its chart node retains the full cache inline so the canonical repository remains lossless.

Additional v0.3 edges include:

- `reads_from_structured_range`
- `reads_from_dynamic`
- `reads_from_external_source`
- `depends_on_query`
- `data_model_relationship`

Facts are labelled as:

- `source_fact`: present directly in OOXML
- `derived_fact`: resolved deterministically from OOXML
- `inferred_fact`: role or business interpretation inferred from signals or steering

### 5. Risk layer

The risk engine consumes the normalized inspection and IR. Rule output is deterministic and contains stable IDs, evidence, location, remediation, confidence, and pack-specific severity. Findings are review signals, not proof of defects. Formula execution, external refresh, and macro behavior are outside the layer.

### 6. Repository-lineage layer

The lineage engine scans local OOXML workbooks, extracts external formula/link/Power Query targets, resolves local targets conservatively, and emits explicit unresolved nodes and workbook cycles. It never downloads targets.

### 7. Semantic diff and impact layer

The diff engine compares normalized semantics rather than ZIP order or XML serialization. Formula comparison uses effective formula text after shared-formula expansion. Impact traverses the after-version dependency graph downstream from changed formula cells.

Impact is static and bounded. It does not simulate execution or prove that a visible output changes.

### 8. Steering and export layer

`.excelwiki.json` augments the projection with business vocabulary, role overrides, exclusions, notes, language, and page plans. It never mutates source facts.

The virtual repository exporter produces deterministic managed files. The canonical profile stores complete Application IR, formula details, resolved styles, integrations, and static risk findings once while omitting JSON graph copies derived from the IR. The legacy profile retains the previous convenience projections. Incremental mode removes only reserved managed files, preserves unmanaged/OpenWiki content, writes state atomically, and cleans per-run temporary files. A destination-scoped lock prevents concurrent writers from interleaving one repository.

### 9. Integration layer

LangChain and MCP integrations are optional adapters over the deterministic core. They do not parse XML independently. This keeps agent behavior grounded in normalized records and avoids duplicating OOXML logic in prompts.

## Extension points

Feature parsers are keyed by namespace URI, relationship type URI, and content type rather than XML prefix. Future binary and runtime components should connect through the same IR:

- `.xls` BIFF parser
- `.xlsb` BIFF12 parser
- formula calculation engine
- VBA project semantic parser
- OLE/ActiveX parser
- password decryption layer
- deeper DataMashup/Data Model parser
