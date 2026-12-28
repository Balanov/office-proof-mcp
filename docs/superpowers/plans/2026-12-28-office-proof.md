# office-proof-mcp Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a local-first MCP server that reads, edits and deterministically proves Microsoft Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files, and prove with measured numbers that it beats the incumbents on tokens, defect detection and write reliability.

**Architecture:** A dependency-free JSON-RPC/MCP layer (`server.py`, `transport_stdio.py`, `transport_http.py`) dispatches schema-defined tools. Handlers lazily import focused document modules (`docx_ops.py`, `xlsx_ops.py`, `pptx_ops.py`). Compact read tools return only the requested slice. Writes return short receipts. Verification assembles independent checks (`formula_check.py`, `layout.py`, `consistency.py`, `integrity.py`) into a fail-closed report sealed by a hash chain from `mcp_attest.receipts` (`GENESIS`, `canonical`, `chain_hash`, `sign`).

**Tech Stack:** Python >= 3.10, stdlib `unittest`, `python-docx`, `openpyxl`, `python-pptx`, optional `formulas`, `mcp-attest`, stdlib `zipfile`/`xml.etree.ElementTree`/`http.server`; `tiktoken` for the benchmark only.

## Global Constraints

- Python >= 3.10; Windows, macOS and Linux; use `pathlib`, never a shell.
- MIT license; local-first; no telemetry; no network at test time.
- Runtime dependencies: `python-docx`, `openpyxl`, `python-pptx`, optional `formulas`, `mcp-attest`. Benchmark-only: `tiktoken`.
- Distribution name `office-proof-mcp`; Python package `office_proof_mcp`.
- MCP JSON-RPC 2.0 over newline-delimited stdio and Streamable HTTP POST (JSON or SSE answer, no sessions).
- Support `initialize` 2025-06-18 and 2025-11-25, and stateless 2026-07-28 calls without `initialize`.
- Tool errors are results with `isError: true`; unknown method is JSON-RPC `-32601`; unknown tool is `-32602`.
- `tools/list` must not import `docx`, `openpyxl`, `pptx` or `formulas`.
- `office_verify` is fail-closed: every blocking check must be `passed`; an unavailable formula backend is `skipped`, never `passed`.
- Work only inside `F:/mcp-pipeline/products/02-office`; local commits only; never call GitHub, publish packages or push.

## File Structure

- `pyproject.toml`, `LICENSE`, `.gitignore` — packaging and hygiene.
- `src/office_proof_mcp/__init__.py`, `__main__.py`, `cli.py` — version, CLI entry.
- `src/office_proof_mcp/errors.py`, `fsutil.py` — `ToolError`, path validation and atomic replacement.
- `src/office_proof_mcp/ooxml.py` — UTF-8/XML/ZIP helpers, cached-value injection, sha256.
- `src/office_proof_mcp/formula_check.py` — formula extraction and optional `formulas` recomputation.
- `src/office_proof_mcp/xlsx_ops.py`, `docx_ops.py`, `pptx_ops.py` — document operations behind the tools.
- `src/office_proof_mcp/layout.py`, `consistency.py`, `integrity.py` — deterministic checks.
- `src/office_proof_mcp/evidence.py`, `verify.py` — hash chain and fail-closed report.
- `src/office_proof_mcp/tools.py`, `server.py`, `transport_stdio.py`, `transport_http.py` — MCP surface and transports.
- `tests/` — unittest suites for every module, protocol revisions and transports.
- `bench/head_to_head.py`, `bench/head_to_head.json` — three-axis benchmark and recorded numbers.
- `README.md`, `README_RU.md`, `.github/workflows/ci.yml` — docs and CI.

---

### Task 1: Rename the package, scaffold helpers and cached-value injection

**Files:**
- Move: `src/office_proof/` -> `src/office_proof_mcp/` (and rewrite imports).
- Create/update: `pyproject.toml`, `src/office_proof_mcp/__init__.py`, `errors.py`, `fsutil.py`, `ooxml.py`.
- Test: `tests/_support.py`, `tests/test_ooxml.py`.

**Interfaces:**
- Produces: `ToolError`; `resolve_local_path(raw) -> Path`; `atomic_save(path, writer)`; `sha256_file(path) -> str`; `detect_kind(path) -> str`; `inject_cached_values(path, caches_by_sheet) -> int`; `sheet_part_map(zf) -> dict[str, str]`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_ooxml.py
import _support
import unittest
from openpyxl import Workbook, load_workbook
from office_proof_mcp.errors import ToolError
from office_proof_mcp.fsutil import resolve_local_path
from office_proof_mcp.ooxml import inject_cached_values, sha256_file


class CacheInjectionTests(unittest.TestCase):
    def test_injects_numeric_string_boolean_and_error_caches(self):
        with _support.workdir("cache") as tmp:
            path = tmp / "book.xlsx"
            wb = Workbook(); ws = wb.active; ws.title = "Data"
            ws["A1"] = 2; ws["A2"] = 3; ws["A3"] = "=SUM(A1:A2)"
            ws["A4"] = '=A3&" units"'; ws["A5"] = "=A3>4"; ws["A6"] = "=1/0"
            wb.save(path)
            written = inject_cached_values(path, {"Data": {"A3": 5, "A4": "5 units", "A5": True, "A6": "#DIV/0!"}})
            self.assertEqual(written, 4)
            vals = load_workbook(path, data_only=True)["Data"]
            self.assertEqual(vals["A3"].value, 5)
            self.assertEqual(vals["A4"].value, "5 units")
            self.assertIs(vals["A5"].value, True)
            self.assertEqual(vals["A6"].value, "#DIV/0!")

    def test_sha256_and_path_validation(self):
        with _support.workdir("paths") as tmp:
            path = tmp / "blob.bin"; path.write_bytes(b"abc")
            self.assertEqual(sha256_file(path), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad")
            self.assertEqual(resolve_local_path(str(path)), path.resolve())
            with self.assertRaises(ToolError):
                resolve_local_path("https://example.com/file.docx")
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_ooxml -v`
Expected: `ModuleNotFoundError: No module named 'office_proof_mcp'`.

- [ ] **Step 3: Implement**

```python
# src/office_proof_mcp/errors.py
class ToolError(Exception):
    """Expected user-facing tool failure; MCP result has isError=true."""
```

```python
# src/office_proof_mcp/fsutil.py
from __future__ import annotations
import os, tempfile
from pathlib import Path
from typing import Any, Callable
from .errors import ToolError


def resolve_local_path(raw: Any) -> Path:
    if not isinstance(raw, str) or not raw.strip():
        raise ToolError("path must be a non-empty string")
    if "://" in raw or "\x00" in raw:
        raise ToolError("path must be a local filesystem path, not a URL")
    return Path(raw).expanduser().resolve()


def atomic_save(path: Path, writer: Callable[[Path], None]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=path.suffix or ".tmp", dir=str(path.parent))
    os.close(fd); tmp = Path(name)
    try:
        writer(tmp); os.replace(tmp, path)
    except Exception:
        try: tmp.unlink()
        except OSError: pass
        raise
```

`ooxml.py` keeps the existing `sha256_file`, `detect_kind`, `sheet_part_map`, content-types helpers and `inject_cached_values` logic, with imports changed to `office_proof_mcp`. The cache injector rewrites the worksheet XML, replaces `<v>` on each addressed formula cell, and atomically replaces the ZIP. `pyproject.toml` uses `name = "office-proof-mcp"`, `office-proof-mcp = "office_proof_mcp.cli:main"`, `[project.optional-dependencies] formulas = ["formulas>=1.3"]`, `bench = ["tiktoken>=0.7"]`; `[tool.setuptools.packages.find] where = ["src"]`.

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_ooxml -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add pyproject.toml src/office_proof_mcp tests/test_ooxml.py
```

---

### Task 2: Compact spreadsheet tools

**Files:**
- Modify: `src/office_proof_mcp/xlsx_ops.py`, `formula_check.py`.
- Test: `tests/test_xlsx_tools.py`.

**Interfaces:**
- Produces: `write_workbook`, `edit_workbook`, `list_sheets(path) -> dict`, `read_range(path, sheet, cell_range=None, include_formulas=False) -> dict`, `find_cells(path, term, sheet=None, match_case=False) -> dict`, `list_formulas(path, sheet=None) -> dict`, `set_cells(path, sheet, cells) -> dict`, `rename_sheet(path, old_name, new_name) -> dict`.
- Tool args: `xlsx_sheets {path}`, `xlsx_range {path, sheet, range?, include_formulas?}`, `xlsx_find {path, term, sheet?, match_case?}`, `xlsx_formulas {path, sheet?}`, `xlsx_create {path, sheets}`, `xlsx_set_cells {path, sheet, cells}`, `xlsx_rename_sheet {path, old_name, new_name}`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_xlsx_tools.py
import _support, unittest
from office_proof_mcp.xlsx_ops import (write_workbook, list_sheets, read_range, find_cells,
                                        list_formulas, set_cells, rename_sheet)


class XlsxToolTests(unittest.TestCase):
    def test_compact_views_and_formula_listing(self):
        with _support.workdir("xlsx_tools") as tmp:
            path = tmp / "model.xlsx"
            write_workbook(path, [{"name": "Summary", "rows": [
                ["Item", "Amount"], ["Revenue", 100], ["Costs", 40],
                ["Profit", {"formula": "=B2-B3"}],
            ]}])
            self.assertEqual(list_sheets(path)["sheets"][0]["name"], "Summary")
            rng = read_range(path, "Summary", "A1:B4")
            self.assertEqual(rng["rows"], [["Item", "Amount"], ["Revenue", 100], ["Costs", 40], ["Profit", 60]])
            hit = find_cells(path, "revenue")
            self.assertEqual(hit["matches"][0]["cell"], "A2")
            formulas = list_formulas(path)
            self.assertEqual(formulas["formulas"], [{"sheet": "Summary", "cell": "B4", "formula": "=B2-B3", "cached": 60}])

    def test_set_formula_recomputes_cache_and_rename_preserves_data(self):
        with _support.workdir("xlsx_edit") as tmp:
            path = tmp / "edit.xlsx"
            write_workbook(path, [{"name": "S", "rows": [[2, 3], ["total", None]]}])
            receipt = set_cells(path, "S", [{"cell": "A2", "formula": "=A1+B1"}])
            self.assertEqual(receipt["updated"], 1)
            cells = {c["ref"]: c for c in read_range(path, "S", "A1:B2")["cells"]}
            self.assertEqual(cells["A2"]["value"], 5)
            rename_sheet(path, "S", "Data")
            self.assertEqual(list_sheets(path)["sheets"][0]["name"], "Data")
            self.assertEqual(read_range(path, "Data", "A1")["rows"], [[2]])
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_xlsx_tools -v`
Expected: `ImportError` for the new functions.

- [ ] **Step 3: Implement**

Keep `write_workbook`/`edit_workbook`/`read_workbook` from the existing module and add compact wrappers. `set_cells` builds `set_cell` operations (`value` or `formula` plus optional `cached`, `format`) and delegates to `edit_workbook`, so dependent formula caches are recomputed when `formulas` is available. `rename_sheet` loads the workbook, validates the target name is absent and the old name exists, sets `wb[old].title = new`, saves atomically.

```python
# src/office_proof_mcp/xlsx_ops.py (compact read core)
def read_range(path, sheet, cell_range=None, include_formulas=False):
    data = read_workbook(path, sheet=sheet, cell_range=cell_range)
    ws = data["sheets"][0]
    if cell_range is None:
        cell_range = f"A1:{get_column_letter(max(1, ws['max_column']))}{max(1, ws['max_row'])}"
    min_col, min_row, max_col, max_row = _parse_range(cell_range)
    grid = [[None for _ in range(max_col - min_col + 1)] for _ in range(max_row - min_row + 1)]
    cells = []
    for c in ws["cells"]:
        r, col = c["row"] - min_row, c["column"] - min_col
        if 0 <= r < len(grid) and 0 <= col < len(grid[0]):
            grid[r][col] = c["value"]
            if include_formulas:
                cells.append(c)
    out = {"path": data["path"], "sheet": ws["name"], "range": cell_range, "rows": grid}
    if include_formulas:
        out["cells"] = cells
    return out


def list_formulas(path, sheet=None):
    from .formula_check import formula_cells_from_workbook
    target = _as_xlsx(resolve_local_path(str(path)), True)
    cells = formula_cells_from_workbook(target)
    if sheet is not None:
        if sheet not in list_sheets(target)["names"]:
            raise ToolError(f"unknown sheet {sheet!r}")
        cells = [c for c in cells if c["sheet"] == sheet]
    return {"count": len(cells), "formulas": cells}


def set_cells(path, sheet, cells):
    if not isinstance(cells, list) or not cells:
        raise ToolError("cells must be a non-empty list")
    ops = []
    for item in cells:
        if not isinstance(item, dict) or not isinstance(item.get("cell"), str):
            raise ToolError("each cell needs a string cell reference")
        op = {"op": "set_cell", "sheet": sheet, **item}
        ops.append(op)
    result = edit_workbook(path, ops)
    return {"ok": True, "path": result["path"], "sheet": sheet, "updated": len(cells),
            "formula_cells": result["formula_cells"], "uncached": result["uncached_formula_cells"]}
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_xlsx_tools tests.test_xlsx_ops tests.test_formula_check -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/xlsx_ops.py src/office_proof_mcp/formula_check.py tests/test_xlsx_tools.py
```

---

### Task 3: Compact Word tools

**Files:**
- Create: `src/office_proof_mcp/docx_ops.py`.
- Test: `tests/test_docx_tools.py`.

**Interfaces:**
- Produces: `write_docx(path, content, title=None, author=None) -> dict`; `docx_outline(path) -> dict`; `docx_find(path, term, match_case=False, limit=50) -> dict`; `docx_paragraph(path, index) -> dict`; `docx_table(path, index) -> dict`; `docx_replace(path, index=None, find=None, replace=None, text=None) -> dict`.
- Tool args: `docx_create {path, content, title?, author?}`, `docx_outline {path}`, `docx_find {path, term, match_case?, limit?}`, `docx_paragraph {path, index}`, `docx_table {path, index?}`, `docx_replace {path, index?, find?, replace?, text?}`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_docx_tools.py
import _support, unittest
from docx import Document
from office_proof_mcp.docx_ops import write_docx, docx_outline, docx_find, docx_paragraph, docx_table, docx_replace
from office_proof_mcp.errors import ToolError


class DocxToolTests(unittest.TestCase):
    def setUp(self):
        self.tmp = _support.workdir("docx_tools"); self.path = self.tmp.__enter__() / "brief.docx"
        self.addCleanup(self.tmp.__exit__, None, None, None)
        write_docx(self.path, [
            {"type": "heading", "text": "Quarterly brief", "level": 1},
            {"type": "paragraph", "text": "Revenue grew by 20 percent."},
            {"type": "paragraph", "text": "Pipeline mentions zephyr once."},
            {"type": "table", "header": True, "rows": [["Metric", "Value"], ["Revenue", "120"]]},
        ])

    def test_compact_reads(self):
        outline = docx_outline(self.path)
        self.assertEqual(outline["paragraphs"][1]["text"], "Revenue grew by 20 percent.")
        self.assertEqual(outline["tables"], [{"index": 0, "rows": 2, "cols": 2}])
        self.assertEqual(docx_find(self.path, "zephyr")["matches"][0]["index"], 2)
        self.assertEqual(docx_paragraph(self.path, 2)["text"], "Pipeline mentions zephyr once.")
        self.assertEqual(docx_table(self.path, 0)["rows"][1], ["Revenue", "120"])

    def test_replace_paragraph_and_receipt(self):
        receipt = docx_replace(self.path, index=1, text="Revenue grew by 25 percent.")
        self.assertEqual(receipt["replaced"], 1)
        self.assertEqual(Document(str(self.path)).paragraphs[1].text, "Revenue grew by 25 percent.")
        with self.assertRaises(ToolError):
            docx_replace(self.path, index=99, text="nope")
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_docx_tools -v`
Expected: `ModuleNotFoundError`.

- [ ] **Step 3: Implement**

`write_docx` supports heading, paragraph, bullets, table and page_break blocks. `docx_find` walks `doc.paragraphs` and table-cell paragraphs, returns only matches (`{"index", "style", "text"}` or `{"table", "cell", "text"}`). `docx_replace` with `index` replaces that whole paragraph when `text` is given, otherwise replaces `find`→`replace`; without `index`, it replaces all exact substring occurrences and fails if zero.

```python
# src/office_proof_mcp/docx_ops.py (compact core)
def docx_replace(path, index=None, find=None, replace=None, text=None):
    target = _as_docx(resolve_local_path(str(path)), True)
    doc = Document(str(target))
    replaced = 0
    if index is not None:
        if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(doc.paragraphs):
            raise ToolError(f"paragraph index out of range: {index!r}")
        paragraph = doc.paragraphs[index]
        if text is not None:
            if not isinstance(text, str):
                raise ToolError("text must be a string")
            _set_paragraph_text(paragraph, text); replaced = 1
        else:
            if not isinstance(find, str) or not find or not isinstance(replace, str):
                raise ToolError("need text, or find and replace strings")
            replaced = _replace_in_paragraph(paragraph, find, replace)
            if not replaced:
                raise ToolError(f"text not found in paragraph {index}: {find[:80]!r}")
    else:
        if find is None or replace is None or not isinstance(find, str) or not find or not isinstance(replace, str):
            raise ToolError("without index, find and replace strings are required")
        for paragraph in _iter_editable_paragraphs(doc):
            replaced += _replace_in_paragraph(paragraph, find, replace)
        if not replaced:
            raise ToolError(f"text not found: {find[:80]!r}")
    atomic_save(target, lambda tmp: doc.save(str(tmp)))
    return {"ok": True, "path": str(target), "replaced": replaced, "sha256": sha256_file(target)}
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_docx_tools -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/docx_ops.py tests/test_docx_tools.py
```

---

### Task 4: Compact PowerPoint tools

**Files:**
- Create: `src/office_proof_mcp/pptx_ops.py`.
- Test: `tests/test_pptx_tools.py`.

**Interfaces:**
- Produces: `write_presentation(path, slides, title=None, author=None) -> dict`; `pptx_outline(path) -> dict`; `pptx_slide(path, index, include_notes=False) -> dict`; `pptx_add_slide(path, spec) -> dict`; `edit_presentation(path, operations) -> dict`.
- Tool args: `pptx_create {path, slides, title?, author?}`, `pptx_outline {path}`, `pptx_slide {path, index, include_notes?}`, `pptx_add_slide {path, title?, bullets?, table?, notes?}`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_pptx_tools.py
import _support, unittest
from pptx import Presentation
from office_proof_mcp.pptx_ops import write_presentation, pptx_outline, pptx_slide, pptx_add_slide


class PptxToolTests(unittest.TestCase):
    def test_slide_read_and_add_slide_with_table(self):
        with _support.workdir("pptx_tools") as tmp:
            path = tmp / "deck.pptx"
            write_presentation(path, [{"title": "Results", "bullets": ["Revenue up"]}])
            outline = pptx_outline(path)
            self.assertEqual(outline["slides"][0]["title"], "Results")
            slide = pptx_slide(path, 1)
            self.assertIn("Revenue up", slide["text"])
            receipt = pptx_add_slide(path, {"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"]], "header": True}})
            self.assertEqual(receipt["slides"], 2)
            prs = Presentation(str(path))
            self.assertEqual(len(prs.slides), 2)
            table = next(s for s in prs.slides[1].shapes if s.has_table).table
            self.assertEqual(table.cell(1, 1).text, "120")
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_pptx_tools -v`
Expected: `ModuleNotFoundError`.

- [ ] **Step 3: Implement**

Port the geometry constants and builders (`TITLE_BOX`, `BODY_BOX`, `_add_table`, `_build_slide`) from the prior plan. `pptx_slide` returns only the requested slide: `{"index", "text", "tables", "notes"}`. `pptx_add_slide` validates title/bullets/table/notes, builds one slide, saves atomically, and returns `{"ok": True, "path", "slides", "index", "sha256"}`.

```python
# src/office_proof_mcp/pptx_ops.py (compact read core)
def pptx_slide(path, index, include_notes=False):
    target = _as_pptx(resolve_local_path(str(path)), True)
    prs = Presentation(str(target))
    if not isinstance(index, int) or isinstance(index, bool) or not 1 <= index <= len(prs.slides):
        raise ToolError(f"slide index out of range: {index!r} (1-based, deck has {len(prs.slides)})")
    slide = prs.slides[index - 1]
    lines, tables = [], []
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
            lines.append(shape.text_frame.text)
        if getattr(shape, "has_table", False):
            tables.append([[cell.text for cell in row.cells] for row in shape.table.rows])
    out = {"index": index, "text": "\n".join(lines), "tables": tables}
    if include_notes:
        out["notes"] = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    return out
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_pptx_tools -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/pptx_ops.py tests/test_pptx_tools.py
```

---

### Task 5: Deterministic verification checks

**Files:**
- Create: `src/office_proof_mcp/layout.py`, `src/office_proof_mcp/consistency.py`, `src/office_proof_mcp/integrity.py`.
- Test: `tests/test_layout.py`, `tests/test_consistency.py`, `tests/test_integrity.py`.

**Interfaces:**
- Produces: `check_layout(path, kind) -> (status, reason, evidence)`; `check_consistency(deck_path, source_path, references=None) -> (status, reason, evidence)`; `check_integrity(path, kind) -> (status, reason, evidence)`.
- Every check returns `"passed" | "failed" | "skipped"` plus JSON-safe evidence.

- [ ] **Step 1: Write the failing tests**

```python
# tests/test_layout.py
import _support, unittest
from pptx import Presentation
from pptx.util import Inches
from office_proof_mcp.layout import check_layout, estimate_text_overflow
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.docx_ops import write_docx


class LayoutTests(unittest.TestCase):
    def test_overflow_estimator(self):
        short = estimate_text_overflow([{"text": "Short line", "font_pt": 18}], Inches(4), Inches(1), (91440, 91440, 45720, 45720), 18)
        self.assertFalse(short["overflow"])
        long = estimate_text_overflow([{"text": "word " * 400, "font_pt": 18}], Inches(3), Inches(1), (91440, 91440, 45720, 45720), 18)
        self.assertTrue(long["overflow"])
        self.assertIn("vertical", long["kinds"])

    def test_clean_pptx_passes_and_layout_defects_fail(self):
        with _support.workdir("layout") as tmp:
            clean = tmp / "clean.pptx"
            write_presentation(clean, [{"title": "Clean", "bullets": ["Short point"]}])
            self.assertEqual(check_layout(clean, "pptx")[0], "passed", check_layout(clean, "pptx")[2])
            overflow = tmp / "overflow.pptx"
            write_presentation(overflow, [{"title": "Overflow", "bullets": ["word " * 500]}])
            status, _, ev = check_layout(overflow, "pptx")
            self.assertEqual(status, "failed")
            self.assertTrue(any(f["type"] == "text_overflow" for f in ev["findings"]))
            off = tmp / "off.pptx"
            write_presentation(off, [{"title": "Off slide", "bullets": ["Point"]}])
            prs = Presentation(str(off)); prs.slides[0].shapes[0].left = -Inches(1); prs.save(str(off))
            status, _, ev = check_layout(off, "pptx")
            self.assertTrue(any(f["type"] == "shape_outside_slide" for f in ev["findings"]))

    def test_undeclared_font_in_pptx_and_docx(self):
        with _support.workdir("fonts") as tmp:
            deck = tmp / "font.pptx"
            write_presentation(deck, [{"title": "Fonts", "bullets": ["Point"]}])
            prs = Presentation(str(deck)); prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.name = "Comic Sans MS"; prs.save(str(deck))
            status, _, ev = check_layout(deck, "pptx")
            self.assertTrue(any(f["type"] == "undeclared_font" for f in ev["findings"]))
            doc = tmp / "font.docx"
            write_docx(doc, [{"type": "paragraph", "text": "Font check"}])
            doc_obj = __import__("docx").Document(str(doc)); doc_obj.paragraphs[0].runs[0].font.name = "Comic Sans MS"; doc_obj.save(str(doc))
            status, _, ev = check_layout(doc, "docx")
            self.assertTrue(any(f["type"] == "undeclared_font" for f in ev["findings"]))
```

```python
# tests/test_consistency.py
import _support, unittest
from office_proof_mcp.consistency import check_consistency
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.xlsx_ops import write_workbook


class ConsistencyTests(unittest.TestCase):
    def test_table_matches_and_mismatch_has_evidence(self):
        with _support.workdir("consistency") as tmp:
            wb = tmp / "source.xlsx"
            write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120], ["Costs", 80]]}])
            good = tmp / "good.pptx"
            write_presentation(good, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"], ["Costs", "80"]], "header": True}}])
            status, _, ev = check_consistency(good, wb)
            self.assertEqual(status, "passed", ev); self.assertEqual(ev["matched"], 2)
            bad = tmp / "bad.pptx"
            write_presentation(bad, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "999"]], "header": True}}])
            status, _, ev = check_consistency(bad, wb)
            self.assertEqual(status, "failed"); self.assertEqual(ev["comparisons"][0]["workbook_value"], 120)

    def test_explicit_reference(self):
        with _support.workdir("consistency_ref") as tmp:
            wb = tmp / "source.xlsx"; write_workbook(wb, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", 120]]}])
            deck = tmp / "deck.pptx"; write_presentation(deck, [{"title": "Numbers", "bullets": ["120"]}])
            status, _, ev = check_consistency(deck, wb, [{"slide": 1, "shape": "Body", "cell": "Summary!B2"}])
            self.assertEqual(status, "passed", ev)
```

```python
# tests/test_integrity.py
import _support, unittest, zipfile
from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.integrity import check_integrity


class IntegrityTests(unittest.TestCase):
    def test_clean_secret_and_macro(self):
        with _support.workdir("integrity") as tmp:
            clean = tmp / "clean.docx"; write_docx(clean, [{"type": "paragraph", "text": "Nothing sensitive."}])
            self.assertEqual(check_integrity(clean, "docx")[0], "passed", check_integrity(clean, "docx")[2])
            secret = tmp / "secret.docx"; write_docx(secret, [{"type": "paragraph", "text": "key sk-abcdefghijklmnopqrstuvwxyz123456"}])
            status, _, ev = check_integrity(secret, "docx")
            self.assertEqual(status, "failed"); self.assertTrue(ev["secrets"])
            macro = tmp / "macro.docx"; write_docx(macro, [{"type": "paragraph", "text": "macro"}])
            with zipfile.ZipFile(macro, "a") as zf: zf.writestr("word/vbaProject.bin", b"not really a macro")
            status, _, ev = check_integrity(macro, "docx")
            self.assertEqual(status, "failed"); self.assertTrue(ev["macros"])
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m unittest tests.test_layout tests.test_consistency tests.test_integrity -v`
Expected: `ModuleNotFoundError` for each new module.

- [ ] **Step 3: Implement**

`layout.py`: a character-width estimator (`_measure_emu`) wraps words, sums paragraph heights (`font_pt * 1.2` plus spacing), flags vertical/horizontal overflow. `check_layout` for PPTX flags (a) shapes outside slide bounds with 9144 EMU tolerance, (b) empty placeholders that are not date/footer/slide-number, (c) text-frame and table-cell overflow, (d) explicit typefaces not declared by theme or embedded fonts. For DOCX it flags anchors outside page bounds, textboxes whose content overflows, and `w:rFonts` names absent from `fontTable.xml`/theme. XLSX returns `skipped` with `applicable: false`. All findings are `{"type", ...}` and any finding makes status `failed`.

```python
# src/office_proof_mcp/layout.py (estimator core)
_EMU_PER_PT = 12700
_NARROW, _WIDE = set("ilI.,:;'|![]()"), set("mwMW@%&")


def _measure_emu(text, font_pt, bold):
    total = 0.0
    for ch in text:
        if ch == " " or ch in _NARROW: factor = 0.28
        elif ch in _WIDE: factor = 0.85
        elif ch.isupper(): factor = 0.62
        elif ch.isdigit(): factor = 0.55
        else: factor = 0.52
        total += factor * (1.08 if bold else 1.0)
    return total * font_pt * _EMU_PER_PT


def estimate_text_overflow(paragraphs, width_emu, height_emu, margins, default_font_pt=18.0, word_wrap=True):
    left, right, top, bottom = margins
    avail_w = max(0, int(width_emu) - left - right); avail_h = max(0, int(height_emu) - top - bottom)
    total_h = 0.0; horizontal = False; total_lines = 0
    for p in paragraphs:
        text = p.get("text", ""); font_pt = float(p.get("font_pt") or default_font_pt); bold = bool(p.get("bold"))
        space = float(p.get("space_before_pt") or 0) + float(p.get("space_after_pt") or 0)
        para_lines = 0
        for chunk in re.split(r"[\n\v]", text):
            if not chunk:
                para_lines += 1; continue
            if not word_wrap:
                w = _measure_emu(chunk, font_pt, bold); horizontal = horizontal or w > avail_w + _EMU_PER_PT; para_lines += 1; continue
            lines_here, current = 1, 0.0; space_w = _measure_emu(" ", font_pt, bold)
            for word in chunk.split(" "):
                if not word: continue
                w = _measure_emu(word, font_pt, bold)
                if w > avail_w + _EMU_PER_PT: horizontal = True
                if current == 0.0: current = w
                elif current + space_w + w <= avail_w: current += space_w + w
                else: lines_here += 1; current = w
            para_lines += lines_here
        total_lines += para_lines; total_h += para_lines * font_pt * 1.2 * _EMU_PER_PT + space * _EMU_PER_PT
    kinds = []
    if total_h > avail_h + _EMU_PER_PT: kinds.append("vertical")
    if horizontal: kinds.append("horizontal")
    return {"overflow": bool(kinds), "kinds": kinds, "estimated_height_emu": int(total_h),
            "available_height_emu": avail_h, "lines": total_lines}
```

`consistency.py`: `parse_numeric_text` normalizes currency, thousands separators, parentheses negatives and percent; `values_match` compares numbers with 1e-6 relative tolerance and booleans/text exactly. `check_consistency` loads workbook values and label→right-neighbour map. Explicit references (`slide`, optional `shape`, optional 1-based `row`/`column` for table cells, `cell: "Sheet!B2"`) compare the referenced text/number to the workbook cell. Without references each table's data rows pair column 1 label with column 2 value. Zero matches fails closed; mismatches/errors are listed in evidence.

```python
# src/office_proof_mcp/consistency.py (matching core)
def parse_numeric_text(text):
    cleaned = text.strip()
    for sym in ("$", "€", "£", "₽", " ", "\u00a0"):
        cleaned = cleaned.replace(sym, "")
    if cleaned.startswith("(") and cleaned.endswith(")"):
        cleaned = "-" + cleaned[1:-1]
    percent = cleaned.endswith("%")
    if percent: cleaned = cleaned[:-1]
    cleaned = cleaned.replace(",", "")
    try: value = float(cleaned)
    except ValueError: return None
    if not math.isfinite(value): return None
    return value / 100.0 if percent else value


def values_match(deck_text, workbook_value):
    if workbook_value is None: return False
    if isinstance(workbook_value, bool):
        return deck_text.strip().lower() == ("true" if workbook_value else "false")
    if isinstance(workbook_value, (int, float)):
        parsed = parse_numeric_text(deck_text)
        return parsed is not None and math.isclose(parsed, float(workbook_value), rel_tol=1e-6, abs_tol=1e-9)
    expected = str(workbook_value).strip()
    if deck_text.strip() == expected: return True
    left, right = parse_numeric_text(deck_text), parse_numeric_text(expected)
    return left is not None and right is not None and math.isclose(left, right, rel_tol=1e-6, abs_tol=1e-9)
```

`integrity.py`: `check_integrity` records `opens`, `zip_entries`, `xml_parts_parsed`, `required_parts`, `parse_errors`, `external_links`, `macros`, `secrets`. It calls `zipfile.ZipFile.testzip()`, parses every `.xml`/`.rels` part with ElementTree, opens with `Document`/`load_workbook(read_only=True)`/`Presentation`, checks the main part exists, flags relationships with `TargetMode="External"`, `xl/externalLinks/` parts, workbook `externalReferences`, any part/content type/relationship containing `vba` or `macroenabled`, and scans XML/RELS/text parts for high-confidence secret patterns (private keys, AWS keys, GitHub tokens, `sk-...` API keys, Slack tokens, Google API keys, sensitive custom property names). Secret values are never echoed.

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_layout tests.test_consistency tests.test_integrity tests.test_formula_check -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/layout.py src/office_proof_mcp/consistency.py src/office_proof_mcp/integrity.py tests/test_layout.py tests/test_consistency.py tests/test_integrity.py
```

---

### Task 6: Fail-closed verification and hash-chained evidence

**Files:**
- Create: `src/office_proof_mcp/evidence.py`, `src/office_proof_mcp/verify.py`.
- Test: `tests/test_verify.py`.

**Interfaces:**
- Produces: `build_evidence(checks, report_core, key=None) -> dict`; `verify_office(path, source=None, references=None, expected_sha256=None) -> dict`.
- `office_verify {path, source?, references?, expected_sha256?}` returns `proven`, `format`, `artifact{path,sha256,size_bytes}`, `checks`, `evidence`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_verify.py
import _support, unittest
from unittest import mock
from mcp_attest.receipts import verify_receipts
from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.ooxml import sha256_file
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.verify import verify_office
from office_proof_mcp.xlsx_ops import write_workbook


class VerifyTests(unittest.TestCase):
    def test_clean_files_are_proven_and_chain_verifies(self):
        with _support.workdir("verify") as tmp:
            docx = tmp / "ok.docx"; write_docx(docx, [{"type": "heading", "text": "Hi"}, {"type": "paragraph", "text": "Clean."}])
            report = verify_office(docx)
            self.assertTrue(report["proven"], report)
            self.assertEqual(report["artifact"]["sha256"], sha256_file(docx))
            self.assertEqual([c["id"] for c in report["checks"]], ["formulas", "layout", "consistency", "integrity", "artifact"])
            ok, problems = verify_receipts(report["evidence"]["records"])
            self.assertTrue(ok, problems)
            xlsx = tmp / "ok.xlsx"; write_workbook(xlsx, [{"name": "S", "rows": [["A", 2], ["B", {"formula": "=A1*3"}]]}])
            self.assertTrue(verify_office(xlsx)["proven"])
            pptx = tmp / "ok.pptx"; write_presentation(pptx, [{"title": "Clean", "bullets": ["Short"]}])
            self.assertTrue(verify_office(pptx)["proven"])

    def test_tamper_after_verification_fails_artifact(self):
        with _support.workdir("verify_tamper") as tmp:
            path = tmp / "ok.docx"; write_docx(path, [{"type": "paragraph", "text": "Original."}])
            before = verify_office(path)["artifact"]["sha256"]
            write_docx(path, [{"type": "paragraph", "text": "Changed."}])
            after = verify_office(path, expected_sha256=before)
            self.assertFalse(after["proven"])
            self.assertEqual(next(c for c in after["checks"] if c["id"] == "artifact")["status"], "failed")

    def test_formula_backend_unavailable_is_skipped_and_not_proven(self):
        with _support.workdir("verify_skip") as tmp:
            path = tmp / "book.xlsx"; write_workbook(path, [{"name": "S", "rows": [[2, {"formula": "=A1*2"}]]}])
            with mock.patch("office_proof_mcp.formula_check._load_compute", return_value=None):
                report = verify_office(path)
            formulas = next(c for c in report["checks"] if c["id"] == "formulas")
            self.assertEqual(formulas["status"], "skipped"); self.assertTrue(formulas["blocking"]); self.assertFalse(report["proven"])
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_verify -v`
Expected: `ModuleNotFoundError`.

- [ ] **Step 3: Implement**

`evidence.py` builds one record per check, chaining `GENESIS` -> `chain_hash(prev, body)` -> `sign(hash, key)` from `mcp_attest.receipts`; it records `report_digest = sha256_hex(canonical(report_core))`. Key comes from `OFFICE_PROOF_EVIDENCE_KEY` or `MCP_ATTEST_KEY`. `verify.py` runs formulas (blocking, xlsx only), layout (blocking for docx/pptx), consistency (blocking when pptx+source; skipped otherwise), integrity (blocking) and artifact (blocking; expected sha + stable sha before/after). `proven = all(c["status"] == "passed" for c in checks if c["blocking"])`.

```python
# src/office_proof_mcp/evidence.py
from mcp_attest.receipts import GENESIS, canonical, chain_hash, sha256_hex, sign


def build_evidence(checks, report_core, key=None):
    records, prev = [], GENESIS
    for index, check in enumerate(checks, start=1):
        body = {"seq": index, "check": check["id"], "status": check["status"], "blocking": check["blocking"],
                "reason": check["reason"], "evidence": check["evidence"]}
        digest = chain_hash(prev, body)
        record = {"type": "evidence", "id": f"e{index:06d}", "prev": prev, "body": body, "hash": digest}
        signature = sign(digest, key)
        if signature: record["sig"] = signature
        records.append(record); prev = digest
    return {"genesis": GENESIS, "head": prev, "signed": bool(key),
            "report_digest": sha256_hex(canonical(report_core)), "records": records}
```

```python
# src/office_proof_mcp/verify.py (fail-closed core)
checks = []
if kind == "xlsx":
    status, reason, ev = formula_check.check_formulas(target)
    checks.append(_check("formulas", status, True, reason, ev))
else:
    checks.append(_check("formulas", "skipped", False, "applies only to .xlsx", {"applicable": False}))
status, reason, ev = layout.check_layout(target, kind)
checks.append(_check("layout", status, kind in ("docx", "pptx"), reason, ev))
if kind == "pptx" and source_path is not None:
    status, reason, ev = consistency.check_consistency(target, source_path, references)
    checks.append(_check("consistency", status, True, reason, ev))
elif source_path is not None:
    checks.append(_check("consistency", "failed", True, "source workbooks apply only to .pptx", {"applicable": False}))
else:
    checks.append(_check("consistency", "skipped", False, "no source workbook supplied", {"applicable": False}))
status, reason, ev = integrity.check_integrity(target, kind)
checks.append(_check("integrity", status, True, reason, ev))
# artifact: sha_before vs sha_after and optional expected_sha256 (validated as 64 hex)
checks.append(_check("artifact", "passed" if artifact_ok else "failed", True, artifact_reason, artifact_ev))
proven = all(c["status"] == "passed" for c in checks if c["blocking"])
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_verify -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/evidence.py src/office_proof_mcp/verify.py tests/test_verify.py
```

---

### Task 7: MCP tool registry and JSON-RPC server

**Files:**
- Create: `src/office_proof_mcp/tools.py`, `src/office_proof_mcp/server.py`.
- Test: `tests/test_protocol.py`.

**Interfaces:**
- Produces: `list_tools() -> list[dict]`; `has_tool(name) -> bool`; `call_tool(name, args) -> dict`; `handle_message(message) -> dict | None`; `handle_raw(text) -> dict | None`; `encode_message(message) -> str`.
- Tool result: `{"content": [{"type": "text", "text": <compact JSON>}], "structuredContent": payload, "isError": bool}`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_protocol.py
import _support, json, os, subprocess, sys, unittest
from office_proof_mcp.server import handle_message, handle_raw

EXPECTED = {"docx_create", "docx_outline", "docx_find", "docx_paragraph", "docx_table", "docx_replace",
            "xlsx_create", "xlsx_sheets", "xlsx_range", "xlsx_find", "xlsx_formulas", "xlsx_set_cells", "xlsx_rename_sheet",
            "pptx_create", "pptx_outline", "pptx_slide", "pptx_add_slide", "office_verify"}


def rpc(method, params=None, request_id=1):
    msg = {"jsonrpc": "2.0", "id": request_id, "method": method}
    if params is not None: msg["params"] = params
    return msg


class ProtocolTests(unittest.TestCase):
    def test_tools_list_is_complete_and_lazy(self):
        response = handle_message(rpc("tools/list"))
        names = {t["name"] for t in response["result"]["tools"]}
        self.assertEqual(names, EXPECTED)
        code = ("import sys; from office_proof_mcp.server import handle_message; "
                "handle_message({'jsonrpc':'2.0','id':1,'method':'tools/list'}); "
                "print([m for m in ('docx','openpyxl','pptx','formulas') if m in sys.modules])")
        env = dict(os.environ, PYTHONPATH=_support.SRC)
        out = subprocess.check_output([sys.executable, "-c", code], env=env, text=True, encoding="utf-8")
        self.assertEqual(out.strip(), "[]")

    def test_revisions_errors_and_tool_errors(self):
        for version in ("2025-06-18", "2025-11-25", "2026-07-28"):
            r = handle_message(rpc("initialize", {"protocolVersion": version, "capabilities": {}, "clientInfo": {"name": "t", "version": "0"}}))
            self.assertEqual(r["result"]["protocolVersion"], version)
        stateless = handle_message(rpc("tools/call", {"name": "docx_outline", "arguments": {"path": ""}}))
        self.assertTrue(stateless["result"]["isError"])
        self.assertEqual(handle_message(rpc("nope"))["error"]["code"], -32601)
        self.assertEqual(handle_message(rpc("tools/call", {"name": "nope", "arguments": {}}))["error"]["code"], -32602)
        self.assertEqual(handle_raw("{bad")["error"]["code"], -32700)
        self.assertIsNone(handle_message({"jsonrpc": "2.0", "method": "notifications/initialized"}))
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_protocol -v`
Expected: `ModuleNotFoundError`.

- [ ] **Step 3: Implement**

`tools.py` contains only data (`TOOL_SPECS`: name, title, description, inputSchema, annotations) and handler functions that import document/verify modules inside the function. `call_tool` validates the top-level object, redirects stdout while the handler runs so library chatter cannot corrupt stdio, serializes with `json.dumps(payload, ensure_ascii=False, separators=(",", ":"))`, sets `isError: true` for any `ToolError` or unexpected exception, and never raises for tool failures.

```python
# src/office_proof_mcp/tools.py (dispatch shape)
def call_tool(name, args):
    if name not in _HANDLERS:
        raise KeyError(name)
    if not isinstance(args, dict):
        return _error_result("arguments must be an object")
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            payload = _jsonable(_HANDLERS[name](args))
        text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
        return {"content": [{"type": "text", "text": text}], "structuredContent": payload, "isError": False}
    except ToolError as exc:
        return _error_result(str(exc))
    except Exception as exc:
        return _error_result(f"{type(exc).__name__}: {exc}")
```

```python
# src/office_proof_mcp/server.py (protocol core)
PROTOCOL_VERSIONS = ("2026-07-28", "2025-11-25", "2025-06-18")


def handle_message(message):
    if not isinstance(message, dict) or message.get("jsonrpc") != "2.0" or not isinstance(message.get("method"), str):
        return _error(message.get("id") if isinstance(message, dict) else None, -32600, "Invalid Request")
    request_id, method = message.get("id"), message["method"]
    is_notification = "id" not in message
    params = message.get("params")
    if params is not None and not isinstance(params, dict):
        return None if is_notification else _error(request_id, -32602, "params must be an object")
    if method in ("notifications/initialized", "notifications/cancelled"):
        return None if is_notification else _result(request_id, {})
    if is_notification: return None
    if method == "initialize":
        requested = (params or {}).get("protocolVersion")
        version = requested if requested in PROTOCOL_VERSIONS else PROTOCOL_VERSIONS[0]
        return _result(request_id, {"protocolVersion": version, "capabilities": {"tools": {"listChanged": False}},
                                   "serverInfo": {"name": "office-proof-mcp", "version": __version__}, "instructions": INSTRUCTIONS})
    if method == "ping": return _result(request_id, {})
    if method == "tools/list": return _result(request_id, {"tools": list_tools()})
    if method == "tools/call":
        if not isinstance(params, dict) or not isinstance(params.get("name"), str) or not params["name"]:
            return _error(request_id, -32602, "tools/call requires params.name")
        arguments = params.get("arguments") or {}
        if not isinstance(arguments, dict): return _error(request_id, -32602, "arguments must be an object")
        if not has_tool(params["name"]): return _error(request_id, -32602, f"Unknown tool: {params['name']}")
        return _result(request_id, call_tool(params["name"], arguments))
    return _error(request_id, -32601, f"Method not found: {method}")
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_protocol -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/tools.py src/office_proof_mcp/server.py tests/test_protocol.py
```

---

### Task 8: Stdio, Streamable HTTP and CLI

**Files:**
- Create: `src/office_proof_mcp/transport_stdio.py`, `transport_http.py`, `cli.py`, `__main__.py`.
- Test: `tests/test_transports.py`.

**Interfaces:**
- Produces: `serve_stdio(stdin=None, stdout=None) -> int`; `create_http_server(host="127.0.0.1", port=8765, path="/mcp") -> ThreadingHTTPServer`; `serve_http(host, port, path) -> int`; console script `office-proof-mcp`.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_transports.py
import _support, json, os, subprocess, sys, threading, unittest, urllib.error, urllib.request
from office_proof_mcp.transport_http import create_http_server


def post(url, payload, accept="application/json"):
    req = urllib.request.Request(url, data=json.dumps(payload).encode(), method="POST",
                                 headers={"Content-Type": "application/json", "Accept": accept})
    with urllib.request.urlopen(req, timeout=10) as resp:
        return resp.status, resp.headers, resp.read().decode()


class TransportTests(unittest.TestCase):
    def test_stdio_handshake_and_stateless(self):
        with _support.workdir("stdio") as tmp:
            env = dict(os.environ, PYTHONPATH=_support.SRC)
            proc = subprocess.Popen([sys.executable, "-m", "office_proof_mcp", "stdio"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, encoding="utf-8", env=env)
            def ask(msg):
                proc.stdin.write(json.dumps(msg) + "\n"); proc.stdin.flush(); return json.loads(proc.stdout.readline())
            try:
                init = ask({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "t", "version": "1"}}})
                self.assertEqual(init["result"]["protocolVersion"], "2025-06-18")
                proc.stdin.write(json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n"); proc.stdin.flush()
                listing = ask({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
                self.assertGreaterEqual(len(listing["result"]["tools"]), 18)
                call = ask({"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "docx_create", "arguments": {"path": str(tmp / "s.docx"), "content": [{"type": "paragraph", "text": "Hi"}]}}})
                self.assertFalse(call["result"]["isError"])
            finally:
                proc.stdin.close(); proc.wait(timeout=10)

    def test_http_json_sse_stateless_no_sessions(self):
        server = create_http_server("127.0.0.1", 0, "/mcp")
        threading.Thread(target=server.serve_forever, daemon=True).start()
        url = f"http://127.0.0.1:{server.server_address[1]}/mcp"
        try:
            status, headers, body = post(url, {"jsonrpc": "2.0", "id": 1, "method": "tools/list"})
            self.assertEqual(status, 200); self.assertIsNone(headers.get("Mcp-Session-Id")); self.assertGreaterEqual(len(json.loads(body)["result"]["tools"]), 18)
            status, headers, body = post(url, {"jsonrpc": "2.0", "id": 2, "method": "ping"}, accept="text/event-stream")
            self.assertIn("text/event-stream", headers.get("Content-Type")); self.assertTrue(body.startswith("event: message\ndata: "))
            status, _, body = post(url, {"jsonrpc": "2.0", "method": "notifications/initialized"})
            self.assertEqual(status, 202)
            with self.assertRaises(urllib.error.HTTPError) as ctx:
                urllib.request.urlopen(urllib.request.Request(url, method="GET"), timeout=10)
            self.assertEqual(ctx.exception.code, 405)
        finally:
            server.shutdown(); server.server_close()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m unittest tests.test_transports -v`
Expected: `ModuleNotFoundError`.

- [ ] **Step 3: Implement**

Port the reference transport pattern: newline-delimited JSON on stdio (nothing else on stdout; UTF-8); HTTP `POST /mcp` only, `application/json` body, 202 for notifications, JSON response normally, SSE (`event: message\ndata: <json>\n\n`) when `Accept` asks for `text/event-stream` and not `application/json`; no `Mcp-Session-Id`; GET/DELETE/PUT/PATCH/HEAD return 405; wrong path 404; invalid JSON 400 with `-32700`; body > 4 MiB 413. `cli.py` parses optional `transport` (`stdio` default, `http` with `--host`, `--port`, `--path`, `--version`).

```python
# src/office_proof_mcp/transport_stdio.py
def serve_stdio(stdin=None, stdout=None):
    source = stdin if stdin is not None else sys.stdin
    sink = stdout if stdout is not None else sys.stdout
    for stream in (source, sink):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try: reconfigure(encoding="utf-8")
            except Exception: pass
    for line in source:
        text = line.strip()
        if not text: continue
        response = handle_raw(text)
        if response is None: continue
        try:
            sink.write(encode_message(response) + "\n"); sink.flush()
        except (BrokenPipeError, OSError):
            return 0
    return 0
```

- [ ] **Step 4: Run tests**

Run: `python -m unittest tests.test_transports -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/office_proof_mcp/transport_stdio.py src/office_proof_mcp/transport_http.py src/office_proof_mcp/cli.py src/office_proof_mcp/__main__.py tests/test_transports.py
```

---

### Task 9: Three-axis head-to-head benchmark

**Files:**
- Create: `bench/head_to_head.py`, `bench/mcp_stdio.py` (small client helper), `bench/corpus.py` (generators), `bench/head_to_head.json`.
- Test: `tests/test_bench_helpers.py` (token counting, equivalence, corpus ground truth).

**Interfaces:**
- `bench/head_to_head.py` installs `office-word-mcp-server`, `office-powerpoint-mcp-server` and `excel-mcp-server` into separate `.venv-incumbents/<slug>` virtualenvs (reusing an existing environment only when its package is present), launches each server over stdio, calls its tools on the same corpus files as `office-proof-mcp`, and writes `bench/head_to_head.json`.
- JSON shape: `{generated_at, corpus, axis_a:{small,large,per_incumbent}, axis_b:{ours, incumbents}, axis_c:{ours, per_incumbent}, installs}`.

- [ ] **Step 1: Write generator and helper tests**

```python
# tests/test_bench_helpers.py
import sys, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "bench"))
import corpus


class BenchHelperTests(unittest.TestCase):
    def test_large_corpus_ground_truth(self):
        spec = corpus.SPECS["large"]
        self.assertGreaterEqual(spec["docx_paragraphs"], 600)
        self.assertGreaterEqual(spec["pptx_slides"], 30)
        self.assertGreaterEqual(spec["xlsx_rows"], 2000)
        self.assertGreaterEqual(len(spec["docx_term_paragraphs"]), 3)
        self.assertTrue(all(marker.startswith("zephyr-") for marker in spec["docx_term_markers"]))

    def test_small_corpus_is_two_page_scale(self):
        spec = corpus.SPECS["small"]
        self.assertLessEqual(spec["docx_paragraphs"], 80)
        self.assertLessEqual(spec["pptx_slides"], 4)
        self.assertLessEqual(spec["xlsx_rows"], 120)
```

- [ ] **Step 2: Write the corpus generator**

`bench/corpus.py` creates, under a given directory, paired small/large DOCX, XLSX and PPTX files using `office_proof_mcp` writers. Ground truth is deterministic:

- DOCX: paragraphs are `"Section {n}: routine operating note {n} for the quarter."`; the search term `zephyr` appears in `docx_term_paragraphs` positions, each carrying a unique marker `zephyr-{small|large}-01`, etc. It also contains one table with unique cell strings `TableCell-{size}-r{r}-c{c}`.
- XLSX: sheet `Data` has numeric inputs and formula cells in column `F` (`=A{r}+B{r}*2`) plus a `Summary` sheet with `=SUM(Data!F2:F{n})`; ground truth lists every formula cell and formula text.
- PPTX: each slide has title `Slide {n}` and bullets; the target slide (2 for small, 25 for large) contains unique markers `SlideTarget-{size}-line1/line2`; all slide text is a fixed deterministic string. A source workbook is also written for the consistency clean fixture.

- [ ] **Step 3: Implement the token axis (Axis A)**

Tasks are identical for both servers on the same files: (1) find every paragraph that mentions `zephyr`; (2) extract the first table; (3) read the text of target slide 2 (small) or 25 (large); (4) list the cells that contain formulas. For each tool call, take the returned text content (`content[*].text`, concatenated), count tokens with `tiktoken.get_encoding("o200k_base").encode(text)`, and verify equivalence against ground-truth unique markers (every expected paragraph marker, table cell marker, slide line marker, and every formula coordinate + formula string must appear). A task only counts when both servers' answers pass equivalence; otherwise it is recorded as failed/unsupported with the reason and excluded from the ratio with an explicit note.

```python
# bench/head_to_head.py (token accounting core)
def result_text(result):
    return "\n".join(block.get("text", "") for block in result.get("content", []) if isinstance(block, dict))


def count_tokens(text, encoding):
    return len(encoding.encode(text))


def verdict(our_result, inc_result, expected_markers, formula_items=None):
    ours, inc = result_text(our_result), result_text(inc_result)
    def present(text):
        if any(marker not in text for marker in expected_markers):
            return False
        if formula_items:
            return all(f"{sheet}!{cell}" in text or (sheet in text and cell in text and formula in text)
                       for sheet, cell, formula in formula_items)
        return True
    return present(ours), present(inc), ours, inc
```

`bench/mcp_stdio.py` implements `StdioClient(command, env=None, cwd=None)` with `initialize()`, `call_tool(name, arguments)` (JSON-RPC newline protocol, skips notifications, raises on RPC error), and `close()`. Incumbent command lines: Word venv `word_mcp_server.exe`; PowerPoint venv `ppt_mcp_server.exe` (after installing `mcp<2` if the import fails); Excel venv `excel-mcp-server.exe stdio`. Our server command: `[sys.executable, "-m", "office_proof_mcp", "stdio"]` with `PYTHONPATH=src`.

Incumbent mappings: Word `find_text_in_document {filename, text_to_find:"zephyr", match_case:false}` for find; `get_document_text {filename}` for table extraction; PowerPoint `open_presentation {file_path}` then `extract_slide_text {slide_index: target-1}`; Excel `read_range {path, sheet:"Data", mode:"formulas", max_cells: large_limit}` for formula listing (repeat with `next_range` if present). Our calls: `docx_find`, `docx_table {index:0}`, `pptx_slide {index:target}`, `xlsx_formulas`.

Target check: aggregate tokens on large documents satisfy `sum(incumbent) / sum(ours) >= 5.0` for each incumbent; report per-task and per-size ratios honestly even when below target. Record the aggregate ratio and pass flag in JSON.

- [ ] **Step 4: Implement the defect axis (Axis B)**

Build 13 defective fixtures and 8 clean fixtures under `bench/.work/defects/` (removed at the end): wrong cached formula (single-sheet and two-sheet), PPTX text overflow (long bullets, unbreakable word), PPTX shape off-slide (negative left, past bottom), PPTX empty content placeholder (default layout with title only), undeclared font (PPTX `Comic Sans MS`, DOCX `Comic Sans MS`), deck/source mismatch (label table, explicit Body reference), tampered after verification (XLSX cell edit after hash capture, PPTX bytes appended after hash capture). Clean fixtures: basic DOCX, heading+table DOCX, computed-formula XLSX, static XLSX, edited XLSX, basic PPTX, PPTX with consistent source, PPTX with explicit references. For each fixture, call `office_verify` through MCP and record `{proven, failed_checks}`. A defective fixture counts as detected only when `proven is False` and the expected check status is `failed`; a clean fixture raises a false alarm when `proven is not True`. Require `detected / 13 >= 0.90` and `false_alarms / 8 <= 0.10`.

For incumbents, scan `tools/list` names and descriptions for verification-related tools (`verify`, `validate`, `proof`, `audit`, `checksum`, `sha256`, `overflow`, `integrity`). Record the exact matching tool names and mark `verification_available: false` when the only match is a narrow helper such as `validate_document_footnotes`; no incumbent is added to the detection-rate denominator.

- [ ] **Step 5: Implement the write axis (Axis C)**

Four tasks, on fresh copies of valid files: (1) Excel set formula `D2 = =B2*C2`; success means `openpyxl` loads the file with `data_only=False` and `D2` is that formula; (2) Word replace paragraph 3 with `Replaced paragraph text.`; success means `python-docx` opens it and paragraph 3 equals the replacement; (3) PowerPoint append a slide with a 2x2 table `[["Metric","Value"],["Revenue","120"]]`; success means `python-pptx` opens it, slide count grew by one, last slide has that table; (4) Excel rename sheet `Data` to `Renamed`; success means workbook opens, `Renamed` exists, `Data` does not, and `Renamed!A1` keeps its value. Drive our server with `xlsx_set_cells`, `docx_replace`, `pptx_add_slide`, `xlsx_rename_sheet`. Drive incumbents with their closest tools: Word `search_and_replace` for paragraph replacement; Excel `write_range` and `rename_sheet`; PowerPoint `open_presentation` -> `add_slide` -> `add_table` -> `save_presentation`. Record per-task success and per-incumbent rate; unsupported tools count as failure with `reason: "no tool"`.

```python
# bench/head_to_head.py (write checker core)
def check_xlsx_formula(path, sheet, cell, formula):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=False); ws = wb[sheet]; ok = ws[cell].value == formula; wb.close(); return ok


def check_docx_paragraph(path, index, text):
    from docx import Document
    return Document(str(path)).paragraphs[index].text == text


def check_pptx_table(path, before_count, expected_rows):
    from pptx import Presentation
    prs = Presentation(str(path))
    if len(prs.slides) != before_count + 1: return False
    tables = [s.table for s in prs.slides[-1].shapes if getattr(s, "has_table", False)]
    return bool(tables) and [[c.text for c in r.cells] for r in tables[0].rows] == expected_rows
```

- [ ] **Step 6: Run benchmark end to end**

Run: `python bench/head_to_head.py --out bench/head_to_head.json`
Expected: exit 0; JSON contains Axis A token tables (small/large, ours vs each incumbent and ratio), Axis B `13/13` detection and `0/8` false alarms, Axis C success for all four tasks. If any incumbent cannot install or be driven, the JSON records the exact error and the table says so; do not fabricate a number.

- [ ] **Step 7: Commit**

```bash
git add bench tests/test_bench_helpers.py
```

---

### Task 10: Documentation, CI and final validation

**Files:**
- Create: `README.md`, `README_RU.md`, `.github/workflows/ci.yml`.
- Update: `pyproject.toml` optional `bench` dependency.

**Interfaces:** None; documentation must quote only numbers and transcripts actually produced.

- [ ] **Step 1: Write CI workflow**

```yaml
name: ci
on: [push, pull_request]
jobs:
  test:
    strategy:
      fail-fast: false
      matrix:
        os: [ubuntu-latest, windows-latest, macos-latest]
        python-version: ["3.10", "3.13"]
    runs-on: ${{ matrix.os }}
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: ${{ matrix.python-version }}
      - name: Install
        run: python -m pip install --upgrade pip && python -m pip install -e ".[formulas]"
      - name: Unit tests
        run: python -m unittest discover -s tests -v
      - name: Defect benchmark
        run: python bench/benchmark.py --out bench/results.json --check
```

- [ ] **Step 2: Write README.md and README_RU.md**

Both contain: one-paragraph pitch; install (`python -m pip install "office-proof-mcp[formulas]"`); MCP config for Claude Code `.mcp.json` and Codex `~/.codex/config.toml`; tool table with arguments; a demo transcript from a real stdio run (create workbook/deck, verify with source, show `proven: true`, tamper and re-verify with `expected_sha256`, show `proven: false`); the head-to-head table quoting `bench/head_to_head.json`; what the tool does not do (no macro creation, no PDF rendering/export, no full DLP, no DOCX pagination, no chart layout, consistency only explicit refs or label/value tables, no recalculation when `formulas` is unavailable); security notes; MIT license. Russian README mirrors the English one.

- [ ] **Step 3: Run the final checks and paste real output**

Run: `python -m unittest discover -s tests -v`
Run: `python bench/head_to_head.py --out bench/head_to_head.json`
Run: `python bench/benchmark.py --out bench/results.json --check` if retained; otherwise the defect axis lives in `head_to_head.py` and CI runs `python bench/head_to_head.py --defects-only --check`.
Expected: all unit tests PASS; benchmark exits 0 with Axis A ratio >= 5 on large documents per incumbent, Axis B >= 90% detection and <= 10% false alarms, Axis C recorded.

- [ ] **Step 4: Commit**

```bash
git add README.md README_RU.md .github/workflows/ci.yml pyproject.toml
```

---

## Self-Review

- **Spec coverage:** granular read tools and compact writes are Tasks 2-4; deterministic checks and fail-closed `office_verify` are Tasks 5-6; mcp_attest receipt chain is Task 6; protocol revisions, errors and lazy imports are Task 7; stdio + Streamable HTTP JSON/SSE without sessions are Task 8; all three benchmark axes are Task 9; bilingual README, CI, MIT and test/benchmark validation are Task 10.
- **No placeholders:** every step names files, commands and expected outcomes; snippets show real interfaces and core logic; the implementer may add helper functions but must not weaken the stated checks.
- **Type consistency:** every check returns `(status, reason, evidence)`; `verify_office` consumes them uniformly; tools dispatch to the exact function names above; benchmark helpers use the same public functions as the tools.
- **Known environment fact:** PowerPoint incumbent 2.0.7 needs `mcp<2` pinned in its isolated venv to start; the benchmark attempts installation and records the pin and versions it actually used.
