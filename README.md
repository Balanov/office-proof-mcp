# office-proof-mcp

<a href="https://raw.githubusercontent.com/Balanov/office-proof-mcp/main/docs/readme/field-note.svg?inline=1"><img width="100%" src="https://raw.githubusercontent.com/Balanov/office-proof-mcp/main/docs/readme/field-note.svg?inline=1" alt="Perfect layout. Wrong number."></a>

<details>
<summary><strong>Why did the slide fail? Compare the four recorded checks</strong></summary>

| Slide content | Workbook | Slide | `proven` |
|---|---:|---:|:---:|
| Table, matching label | 120 | 999 | false |
| Table, matching label | 120 | 120 | true |
| Body, explicit cell reference | 120 | 999 | false |
| Body, explicit cell reference | 120 | 120 | true |

These are saved benchmark cases. A source workbook was supplied. The body examples use explicit references, not automatic interpretation of arbitrary text.

**[Inspect the recorded checks](https://github.com/Balanov/office-proof-mcp/blob/c8c293703b3cf967ec34527ace870e29c1f4e915/bench/head_to_head.json)**

</details>

A local-first MCP server that creates, reads, edits and **proves** Microsoft Word (`.docx`), Excel (`.xlsx`) and PowerPoint (`.pptx`) files. Read tools return only the slice you ask for (a paragraph, a table, one slide, a cell range, formula cells), write tools return short receipts, and `office_verify` runs deterministic checks — formula recomputation, layout, deck/workbook consistency, package integrity and artifact sha256 — then seals the result with a hash-chained evidence record. **`proven` is fail-closed**: every blocking check must be `passed`; a `skipped` blocking check (for example formulas without the optional backend) makes `proven: false`.

- Python >= 3.10, MIT, no telemetry, no network calls, no Microsoft Office installation required.
- 18 tools over JSON-RPC 2.0: newline-delimited stdio and Streamable HTTP POST (JSON or SSE, no sessions).
- Works with Claude Code, Codex or any MCP client that speaks `tools/list` and `tools/call`.
- English | [Русский](README_RU.md)

## Try it online

[![Balanov/office-proof-mcp MCP server](https://glama.ai/mcp/servers/Balanov/office-proof-mcp/badges/score.svg)](https://glama.ai/mcp/servers/Balanov/office-proof-mcp)

The [Glama listing](https://glama.ai/mcp/servers/Balanov/office-proof-mcp) shows the tools and a quality score, and lets you test the server online with the MCP Inspector before installing.

## Install

```bash
python -m pip install "office-proof-mcp[formulas]"
```

The optional `formulas` extra enables Excel formula recomputation for `office_verify` and cached-value writing. Without it, formula checks on workbooks with formulas return `skipped` and `proven` is `false`; workbooks with no formula cells still pass. From a checkout instead: `python -m pip install -e ".[formulas]"`.

Requires Python 3.10+ (CI runs 3.10 and 3.13 on Ubuntu, Windows and macOS). The benchmark numbers below were measured on Python 3.14.7 on Windows 11.

## MCP client configuration

Claude Code (`.mcp.json` in the project):

```json
{
  "mcpServers": {
    "office-proof": {
      "command": "office-proof-mcp",
      "args": ["stdio"]
    }
  }
}
```

Codex (`~/.codex/config.toml`):

```toml
[mcp_servers.office-proof]
command = "office-proof-mcp"
args = ["stdio"]
```

Without the console script: `python -m office_proof_mcp stdio`.

Optional Streamable HTTP transport (POST only, JSON or SSE answer, no sessions, binds `127.0.0.1` by default):

```bash
office-proof-mcp http --host 127.0.0.1 --port 8765 --path /mcp
```

Environment variables:

| Variable | Purpose |
|---|---|
| `OFFICE_PROOF_HOST`, `OFFICE_PROOF_PORT`, `OFFICE_PROOF_PATH` | Defaults for the HTTP transport (`127.0.0.1`, `8765`, `/mcp`). |
| `OFFICE_PROOF_EVIDENCE_KEY` or `MCP_ATTEST_KEY` | HMAC-signs evidence records. When unset, records are hash-chained but `evidence.signed` is `false`. |
| `OFFICE_PROOF_HTTP_LOG=1` | Write HTTP access logs to stderr (off by default). |

Protocol support: `initialize` for `2025-06-18` and `2025-11-25`, plus stateless `2026-07-28` calls to `tools/list` and `tools/call` without `initialize`. Tool failures are MCP results with `isError: true`; unknown method is JSON-RPC `-32601`; unknown tool is `-32602`. `tools/list` does not import `docx`, `openpyxl`, `pptx` or `formulas`.

## Tools

| Tool | Arguments | What it does |
|---|---|---|
| `docx_outline` | `path` | Paragraph previews (max 120 chars) and table dimensions. |
| `docx_find` | `path`, `term`, `match_case?`, `limit?` | Paragraphs or table cells containing the term; returns only matches with full text. |
| `docx_paragraph` | `path`, `index` | Full text and style of one body paragraph (0-based). |
| `docx_table` | `path`, `index?` | One table as rows of strings (0-based, default 0). |
| `docx_create` | `path`, `content[]`, `title?`, `author?` | Create a `.docx` from `heading`, `paragraph`, `bullets`, `table`, `page_break` blocks. Returns a receipt. |
| `docx_replace` | `path`, `index?`, `find?`, `replace?`, `text?` | Replace a whole paragraph (index + text) or substring (find + replace, optionally scoped to index); fails when nothing matches. Returns a receipt. |
| `xlsx_sheets` | `path` | Sheet names and used row/column counts, no cell contents. |
| `xlsx_range` | `path`, `sheet`, `range?`, `include_formulas?` | One rectangular range as a compact grid of values. |
| `xlsx_find` | `path`, `term`, `sheet?`, `match_case?`, `limit?` | Cells whose value or formula contains the term. |
| `xlsx_formulas` | `path`, `sheet?` | Every formula cell with sheet, cell reference, formula text and cached value. |
| `xlsx_create` | `path`, `sheets[]`, `properties?` | Create a `.xlsx` from sheets and row grids; formulas are recalculated and cached when the `formulas` backend is available. Returns a receipt. |
| `xlsx_set_cells` | `path`, `sheet`, `cells[]` | Set values or formulas in one sheet (recalculates/caches with the backend when available). Returns a receipt. |
| `xlsx_rename_sheet` | `path`, `old_name`, `new_name` | Rename a worksheet, keeping cells and references. Returns a receipt. |
| `pptx_outline` | `path` | Slide titles, shape counts and table dimensions. |
| `pptx_slide` | `path`, `index` (1-based), `include_notes?` | Text and tables of one slide. |
| `pptx_create` | `path`, `slides[]`, `title?`, `author?` | Create a `.pptx` from title/bullets/table/notes specs. Returns a receipt. |
| `pptx_add_slide` | `path`, `title?`, `bullets?`, `table?`, `notes?` | Append one slide. Returns a receipt. |
| `office_verify` | `path`, `source?`, `references?`, `expected_sha256?` | Fail-closed verification with hash-chained evidence. |

## Demo transcript (real stdio run)

The following was captured from a live `office-proof-mcp stdio` session. Paths are shortened to `demo/` and the `evidence.records` array is omitted for brevity; every value shown is verbatim.

```text
→ initialize {"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{...}}
← {"protocolVersion":"2025-06-18","capabilities":{"tools":{"listChanged":false}},
   "serverInfo":{"name":"office-proof-mcp","version":"0.1.2","title":"office-proof-mcp"}, ...}
→ tools/list
← 18 tools: docx_outline, docx_find, docx_paragraph, docx_table, docx_create, docx_replace,
  xlsx_sheets, xlsx_range, xlsx_find, xlsx_formulas, xlsx_create, xlsx_set_cells,
  xlsx_rename_sheet, pptx_outline, pptx_slide, pptx_create, pptx_add_slide, office_verify

→ tools/call xlsx_create {"path":"demo/source.xlsx","sheets":[{"name":"Summary",
   "rows":[["Metric","Value"],["Revenue",120],["Profit",{"formula":"=B2-40"}]]}]}
← {"ok":true,"path":"demo/source.xlsx","sheets":["Summary"],"rows":3,"formula_cells":1,
   "cached_values_written":1,"uncached":[],
   "sha256":"73f1051345bcb3ac942fa1572c9055d222dd24dd1a557c50b212a350527e9a23"}

→ tools/call pptx_create {"path":"demo/deck.pptx","title":"Demo deck","slides":[
   {"title":"Numbers","bullets":["Revenue 120"],
    "table":{"rows":[["Metric","Value"],["Revenue","120"]],"header":true}}]}
← {"ok":true,"path":"demo/deck.pptx","format":"pptx","slides":1,
   "sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96"}

→ tools/call office_verify {"path":"demo/deck.pptx","source":"demo/source.xlsx"}
← {"proven":true,"format":"pptx",
   "artifact":{"path":"demo/deck.pptx",
               "sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96", ...},
   "checks":[
     {"id":"formulas","status":"skipped","blocking":false,
      "reason":"formula recomputation applies only to .xlsx workbooks"},
     {"id":"layout","status":"passed","blocking":true,
      "reason":"no layout findings in 1 slide(s)"},
     {"id":"consistency","status":"passed","blocking":true,
      "reason":"1 value(s) matched the source workbook across 1 comparison(s)",
      "evidence":{"comparisons":[{"slide":1,"shape":"Table","row":2,"column":2,
        "cell":"Summary!B2","deck_text":"120","deck_value":120.0,
        "workbook_value":120,"match":true}], ...}},
     {"id":"integrity","status":"passed","blocking":true,
      "reason":"package opens; 36 XML part(s) parsed; no external links, macros or embedded secrets"},
     {"id":"artifact","status":"passed","blocking":true,
      "reason":"sha256 recorded; artifact matches the verified bytes"}],
   "evidence":{"genesis":"0000000000000000000000000000000000000000000000000000000000000000",
     "head":"30d9f5a646bd64ca5dd7be7c02e93921e341a4db49cf86a471fd0e95880923f5",
     "signed":false, "report_digest":"...", "records":[ ... 5 chained records ... ]}}

→ tools/call pptx_add_slide {"path":"demo/deck.pptx","title":"Added after proof","bullets":["changed"]}
← {"ok":true,"path":"demo/deck.pptx","slides":2,"index":2,
   "sha256":"9a3ddbbf59ab128df10f8dcc853c53a83dbb9fdaab9fc185fcb62f8ed4d057d7"}

→ tools/call office_verify {"path":"demo/deck.pptx","source":"demo/source.xlsx",
   "expected_sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96"}
← {"proven":false,"format":"pptx",
   "artifact":{"path":"demo/deck.pptx",
               "sha256":"9a3ddbbf59ab128df10f8dcc853c53a83dbb9fdaab9fc185fcb62f8ed4d057d7", ...},
   "checks":[
     {"id":"formulas","status":"skipped","blocking":false, ...},
     {"id":"layout","status":"passed","blocking":true,"reason":"no layout findings in 2 slide(s)"},
     {"id":"consistency","status":"passed","blocking":true, ...},
     {"id":"integrity","status":"passed","blocking":true,
      "reason":"package opens; 38 XML part(s) parsed; no external links, macros or embedded secrets"},
     {"id":"artifact","status":"failed","blocking":true,
      "reason":"sha256 does not match expected_sha256",
      "evidence":{"matches_expected":false, ...}}],
   "evidence":{"head":"7e9ed3d42e92fb17d3e3ede05fc55b688adec7c24f6574e7782c297450154b11", ...}}
```

The second verification still passes layout, consistency and integrity — the only change was an appended slide — but the artifact digest no longer matches, so `proven` is `false`.

## Verification model

`office_verify` returns `{proven, format, path, artifact:{path, sha256, size_bytes}, checks:[...], evidence:{genesis, head, signed, report_digest, records}}`.

| Check | Applies to | Blocking | What it checks |
|---|---|---|---|
| `formulas` | `.xlsx` | yes | Recomputes every formula cell with the `formulas` backend and compares to the cached value. Missing cache fails; cached/value mismatches fail. Backend unavailable → `skipped`, never `passed`. Workbooks with zero formula cells pass without the backend. |
| `layout` | `.docx`, `.pptx` | yes for docx/pptx; `skipped` for xlsx | PPTX: shapes outside the slide, empty content placeholders (date/footer/slide-number excluded), estimated text overflow in shapes and table cells, fonts used but not declared in theme/presentation. DOCX: drawings outside the page, estimated text-box overflow, fonts used but not declared in fontTable/theme. |
| `consistency` | `.pptx` when `source` is given | yes | With `references`: compares each referenced shape/table cell against a workbook cell (`Sheet!B2`). Without `references`: compares label/value table rows against a source row whose label cell (to the left) matches; ambiguous or missing labels fail closed; tables with nothing to compare fail closed. Supplying `source` for non-pptx files fails. |
| `integrity` | all | yes | ZIP/package opens, all XML parts parse, CRC errors reported, required parts present, reports external links, macros and secret-like strings. |
| `artifact` | all | yes | sha256 before and after verification, stable during verification, and equal to `expected_sha256` when supplied. |

`proven` is `all(check.status == "passed" for check in checks if check.blocking)`. Evidence is one record per check chained from `GENESIS` with `mcp_attest.receipts` (`canonical`, `chain_hash`, `sign`): each record carries `prev`, `body`, `hash`, and an optional `sig` when `OFFICE_PROOF_EVIDENCE_KEY` or `MCP_ATTEST_KEY` is set. `report_digest` binds the checks and artifact report to the chain. For label/value table rows, the reported `cell` is the value cell (the cell to the right of the label).

## Head-to-head benchmark

Recorded numbers live in [`bench/head_to_head.json`](bench/head_to_head.json); regenerate them with `python bench/head_to_head.py --out bench/head_to_head.json`. Incumbents tested in isolated virtualenvs:

| Incumbent | Version | Tools listed |
|---|---|---|
| `office-word-mcp-server` | 1.1.11 | 54 |
| `office-powerpoint-mcp-server` | 2.0.7 (mcp 1.30.0; requires `mcp<2`) | 37 |
| `excel-mcp-server` | 2.6.2 | 46 |

Environment: Python 3.14.7, Windows-11-10.0.28020-SP0. Every call below was made over real MCP stdio against the same generated corpus files.

### Axis A — tokens for equivalent reads

Metric: `tiktoken` `o200k_base` tokens over every tool result text block needed to finish the task, including discovery/open calls the incumbent requires. Corpus: small = 40-paragraph DOCX with 4 `zephyr` paragraphs and a 5x4 table, 3-slide PPTX (target slide 2), 40-row XLSX (11 formula cells); large = 700-paragraph DOCX with 6 `zephyr` paragraphs, 40-slide PPTX (target slide 25), 2000-row XLSX (251 formula cells across `Data` and `Summary`).

| Task | Size | office-proof-mcp | Incumbent path | Incumbent tokens | Incumbent ÷ ours |
|---|---|---|---|---|---|
| Find `zephyr` paragraphs (`docx_find`) | small | 130 | Word `find_text_in_document` | 220 | 1.69× |
| | large | 188 | Word `find_text_in_document` | 310 | 1.65× |
| First table (`docx_table`) | small | 159 | Word `get_document_text` | 835 | 5.25× |
| | large | 159 | Word `get_document_text` | 12,065 | 75.88× |
| Target slide (`pptx_slide`) | small | 32 | PowerPoint `open_presentation` → `extract_slide_text` | 164 (63 + 101) | 5.125× |
| | large | 32 | PowerPoint `open_presentation` → `extract_slide_text` | 164 (63 + 101) | 5.125× |
| All formula cells (`xlsx_formulas`) | small | 298 | Excel `describe_workbook` → `read_range(mode="formulas")` | 978 (54 + 894 + 30) | 3.28× |
| | large | 7,259 | Excel `describe_workbook` → `read_range(mode="formulas")` | 46,265 (55 + 38,084 + 8,095 + 31) | 6.37× |

| Incumbent | Small aggregate | Large aggregate | Target on large | Meets target |
|---|---|---|---|---|
| `office-word-mcp-server` 1.1.11 | 3.65× | **35.66×** | ≥ 5× | yes |
| `office-powerpoint-mcp-server` 2.0.7 | 5.125× | **5.125×** | ≥ 5× | yes |
| `excel-mcp-server` 2.6.2 | 3.28× | **6.37×** | ≥ 5× | yes |

How equivalence and counting work:

- Word find/table and PowerPoint slide: every unique ground-truth marker must appear in the output (and `docx_find` must report the expected number of occurrences). Excel: the raw output must reconstruct the exact `(sheet, cell, formula)` set — ours from the JSON `formulas` list, the incumbent from each `range` + `values` grid using `openpyxl.utils.cell.range_boundaries` (the grid does not print coordinates, but cell positions are determined by the range).
- A task counts only when both sides pass equivalence. All four tasks counted on both sizes; no task was excluded.
- Word has no dedicated table reader, so `get_document_text` is the closest tool (it returns the whole document including table cells and requires no discovery call). PowerPoint `open_presentation` is required to obtain the `presentation_id`, and Excel `describe_workbook` is required to discover sheet names; both outputs are included in incumbent token totals. `read_range` was paginated with `next_range` until the sheet was exhausted.
- Honest caveats: not every individual task reaches 5× (Word find is 1.65×; Excel on the small workbook is 3.28×) and the small-document aggregate for Word and Excel is below 5×. PowerPoint clears the 5× target only narrowly (5.125×). Word's large aggregate is dominated by the table task, where the only incumbent table path dumps the whole document.

### Axis B — defect detection

13 defective fixtures across seven groups and 8 clean fixtures, each verified through MCP `office_verify` on a freshly built corpus (`bench/corpus.py`). A defective fixture counts as detected only when `proven` is `false` **and** the expected check is `failed`. A clean fixture is a false alarm when `proven` is not `true`.

| Fixture group | Defects | Detected | Expected check | Clean fixtures | False alarms |
|---|---|---|---|---|---|
| Wrong cached formula (single and two sheets) | 2 | 2 | `formulas` | — | — |
| PPTX text overflow (wrapped and unbreakable) | 2 | 2 | `layout` | — | — |
| Shape outside slide (negative left, past bottom) | 2 | 2 | `layout` | — | — |
| Empty content placeholder | 1 | 1 | `layout` | — | — |
| Undeclared font (PPTX and DOCX) | 2 | 2 | `layout` | — | — |
| Deck/source mismatch (label table and explicit reference) | 2 | 2 | `consistency` | — | — |
| Tampered after verification (XLSX and PPTX) | 2 | 2 | `artifact` | — | — |
| Clean DOCX / XLSX / PPTX fixtures | — | — | — | 8 | 0 |
| **Total** | **13** | **13 (100%)** | | **8** | **0 (0%)** |

Every report contained 5 hash-chained evidence records (`evidence.records`). Gate values: detection ≥ 90% (observed 100%), false alarms ≤ 10% (observed 0%).

Incumbent scan: `tools/list` names and descriptions were searched for `verify|validat|proof|audit|checksum|sha256|overflow|integrity`. No incumbent offers fail-closed whole-file verification, so none is added to the detection-rate denominator:

| Incumbent | Matching tools | Classification |
|---|---|---|
| Word | `validate_document_footnotes`, `add_footnote_robust` | footnote-only validator; footnote insertion helper with input validation |
| PowerPoint | `manage_text` | text run formatting/validation helper |
| Excel | `trace_formula`, `describe_sheet`, `add_data_validation` | formula audit helper (no file proof or hash); sheet metadata reader; adds data-validation rules |

### Axis C — writes on fresh copies

Each task ran on its own fresh copy of a fixture built with `python-docx`, `openpyxl` and `python-pptx`; success is checked by reading the saved file back with those libraries, never with our own readers.

| Task | office-proof-mcp | Result | Closest incumbent path | Result |
|---|---|---|---|---|
| Excel set `D2` to `=B2*C2` | `xlsx_set_cells` (1 call) | pass | Excel `write_range` at `D2` with `[["=B2*C2"]]` (1 call) | pass |
| Word replace paragraph index 3 with `Replaced paragraph text.` | `docx_replace` (1 call) | pass | Word `get_paragraph_text_from_document` → `search_and_replace` (2 calls) | pass |
| PowerPoint append slide with 2x2 table | `pptx_add_slide` (1 call) | pass | PowerPoint `open_presentation` → `add_slide` → `add_table` → `save_presentation` (4 calls) | pass |
| Excel rename sheet `Data` → `Renamed` keeping `A1` | `xlsx_rename_sheet` (1 call) | pass | Excel `rename_sheet` (1 call) | pass |

Scores: office-proof-mcp **4/4**; `office-word-mcp-server` 1/1; `office-powerpoint-mcp-server` 1/1; `excel-mcp-server` 2/2. Excel writes tie on call count; Word and PowerPoint need fewer calls on our side. Axis C measures whether the edit lands; only `office_verify` (Axis B) adds the post-write proof.

## What this server does not do

- Does not create, run or sign VBA macros; macros in existing files are only reported by the integrity check.
- Does not render or export PDF/images and never launches Microsoft Office.
- Is not a DLP, classification or redaction product; the integrity secret scan is a best-effort package check.
- No DOCX pagination and no page-accurate layout: DOCX layout covers drawings outside the page, estimated text-box overflow and undeclared fonts only.
- No chart layout or visual-overlap detection; text overflow is estimated from font size and character widths, not real font metrics.
- Consistency only handles explicit `references` or label/value tables whose row labels can be found in the source workbook (label on the left, value in the right-hand cell); ambiguous or missing labels fail closed.
- Without the `formulas` backend there is no recalculation: formula checks return `skipped` and `proven` is `false` for workbooks containing formulas.

## Security notes

- Local paths only: `resolve_local_path` rejects empty values, URLs (`://`) and NUL bytes; it expands `~` and resolves relative paths against the server process's working directory.
- No network calls, no telemetry, no Office automation or macro execution.
- Writes use a sibling temporary file and `os.replace` (`atomic_save`); the temp file is removed on failure, so a failed write does not leave a half-written target.
- Evidence is hash-chained from `GENESIS` with SHA-256 over canonical JSON via `mcp-attest`. Set `OFFICE_PROOF_EVIDENCE_KEY` or `MCP_ATTEST_KEY` to add HMAC signatures (`evidence.signed: true`). Without a key the chain is tamper-evident only against accidental edits; anyone can recompute a new chain, so use a key when evidence leaves the machine.
- The HTTP transport binds `127.0.0.1` by default, accepts POST only, caps bodies at 4 MiB and has no sessions or authentication. Do not expose it to untrusted networks.
- Input files are parsed in-process with `python-docx`, `openpyxl`, `python-pptx` and optionally `formulas`; treat untrusted Office files with the same caution as any untrusted input to these libraries.

## Tests, CI and reproduction

- `python -m unittest discover -s tests -v` — 45 tests: OOXML cache injection, docx/xlsx/pptx read and edit tools, layout/consistency/integrity checks, formula checks, fail-closed verification and evidence receipts, protocol revisions/errors/lazy imports, stdio and HTTP transports, benchmark helpers.
- `python bench/head_to_head.py --out bench/head_to_head.json` — full three-axis benchmark. Needs `tiktoken` (`python -m pip install -e ".[bench]"`); the three incumbents are installed into isolated `.venv-incumbents/<slug>` virtualenvs on first run (the benchmark pins `mcp<2` for PowerPoint if a fresh install fails to start).
- `python bench/head_to_head.py --defects-only --check` — Axis B only, no incumbents or `tiktoken` required; exits non-zero if detection or false-alarm gates fail. CI runs this and the unit tests on Ubuntu, Windows and macOS with Python 3.10 and 3.13 (see `.github/workflows/ci.yml`).

## License

MIT — see [LICENSE](LICENSE).

<!-- mcp-name: io.github.Balanov/office-proof-mcp -->
