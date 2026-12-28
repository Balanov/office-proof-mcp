"""Deterministic benchmark corpora and defect fixtures for OfficeProof."""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches

from office_proof_mcp.docx_ops import write_docx
from office_proof_mcp.ooxml import inject_cached_values, sha256_file
from office_proof_mcp.pptx_ops import write_presentation
from office_proof_mcp.xlsx_ops import edit_workbook, set_cells, write_workbook

SPECS: dict[str, dict[str, Any]] = {
    "small": {
        "docx_paragraphs": 40,
        "docx_term_paragraphs": [3, 12, 27, 35],
        "docx_table_rows": 5,
        "docx_table_cols": 4,
        "pptx_slides": 3,
        "pptx_target_slide": 2,
        "xlsx_rows": 40,
        "xlsx_formula_every": 4,
    },
    "large": {
        "docx_paragraphs": 700,
        "docx_term_paragraphs": [12, 155, 301, 444, 560, 689],
        "docx_table_rows": 5,
        "docx_table_cols": 4,
        "pptx_slides": 40,
        "pptx_target_slide": 25,
        "xlsx_rows": 2000,
        "xlsx_formula_every": 8,
    },
}


def _build_docx(size: str, spec: dict[str, Any], outdir: Path) -> dict[str, Any]:
    path = outdir / f"report_{size}.docx"
    term_map = {index: number + 1 for number, index in enumerate(spec["docx_term_paragraphs"])}
    content: list[dict[str, Any]] = []
    term_markers: list[str] = []
    for index in range(spec["docx_paragraphs"]):
        if index in term_map:
            marker = f"zephyr-{size}-{term_map[index]:02d}"
            term_markers.append(marker)
            text = f"Operating note {index:04d}: {marker} routine quarterly commentary with stable wording and no unusual items."
        else:
            text = f"Operating note {index:04d}: routine quarterly commentary with stable wording and no unusual items."
        content.append({"type": "paragraph", "text": text})
    rows: list[list[Any]] = [["Code", "Region", "Units", "Amount"]]
    table_markers: list[str] = []
    for r_index in range(1, spec["docx_table_rows"]):
        row = []
        for c_index in range(1, spec["docx_table_cols"] + 1):
            marker = f"TableCell-{size}-r{r_index}-c{c_index}"
            table_markers.append(marker)
            row.append(marker)
        rows.append(row)
    content.append({"type": "table", "header": True, "rows": rows})
    write_docx(path, content, title=f"OfficeProof {size} report", author="office-proof-mcp bench")
    return {
        "path": str(path), "paragraphs": spec["docx_paragraphs"],
        "term": "zephyr", "term_markers": term_markers,
        "table_index": 0, "table_markers": table_markers,
    }


def _build_xlsx(size: str, spec: dict[str, Any], outdir: Path) -> dict[str, Any]:
    path = outdir / f"model_{size}.xlsx"
    rows = int(spec["xlsx_rows"])
    every = int(spec["xlsx_formula_every"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Item", "Qty", "Price", "Region", "Extra", "Total"])
    data_caches: dict[str, Any] = {}
    formula_items: list[dict[str, Any]] = []
    total = 0.0
    for i in range(1, rows + 1):
        row_num = i + 1
        qty = i
        price = round(i * 0.5, 2)
        extra = i * 2
        value = round(qty + price + extra, 6)
        region = f"Region-{i % 7}"
        if i % every == 0:
            formula = f"=B{row_num}+C{row_num}+E{row_num}"
            ws.append([f"Row-{i:04d}", qty, price, region, extra, formula])
            data_caches[f"F{row_num}"] = value
            formula_items.append({"sheet": "Data", "cell": f"F{row_num}", "formula": formula, "cached": value})
        else:
            ws.append([f"Row-{i:04d}", qty, price, region, extra, value])
        total += value
    ws2 = wb.create_sheet("Summary")
    ws2.append(["Metric", "Value"])
    summary_formula = f"=SUM(Data!F2:F{rows + 1})"
    ws2.append(["GrandTotal", summary_formula])
    total = round(total, 6)
    formula_items.append({"sheet": "Summary", "cell": "B2", "formula": summary_formula, "cached": total})
    wb.save(path)
    inject_cached_values(path, {"Data": data_caches, "Summary": {"B2": total}})
    return {
        "path": str(path), "sheets": ["Data", "Summary"], "rows": rows,
        "formula_items": formula_items, "formula_count": len(formula_items),
        "formula_strings": [item["formula"] for item in formula_items],
    }


def _build_pptx(size: str, spec: dict[str, Any], outdir: Path) -> dict[str, Any]:
    path = outdir / f"deck_{size}.pptx"
    target = int(spec["pptx_target_slide"])
    slides: list[dict[str, Any]] = []
    for n in range(1, int(spec["pptx_slides"]) + 1):
        bullets = [f"Slide {n:02d} bullet {j}: routine commentary for the quarterly review." for j in (1, 2, 3)]
        if n == target:
            bullets = [f"SlideTarget-{size}-line1", f"SlideTarget-{size}-line2", f"Slide {n:02d} target commentary."]
        slides.append({"title": f"Slide {n:02d}", "bullets": bullets})
    write_presentation(path, slides, title=f"OfficeProof {size} deck", author="office-proof-mcp bench")
    return {
        "path": str(path), "slides": len(slides), "target_slide": target,
        "target_markers": [f"SlideTarget-{size}-line1", f"SlideTarget-{size}-line2"],
    }


def build_size_corpus(size: str, outdir: str | Path) -> dict[str, Any]:
    spec = SPECS[size]
    base = Path(outdir) / size
    base.mkdir(parents=True, exist_ok=True)
    return {
        "size": size,
        "docx": _build_docx(size, spec, base),
        "xlsx": _build_xlsx(size, spec, base),
        "pptx": _build_pptx(size, spec, base),
    }


def _write_source(path: Path, revenue: int = 120) -> None:
    write_workbook(path, [{"name": "Summary", "rows": [["Metric", "Value"], ["Revenue", revenue]]}])


def build_defect_corpus(outdir: str | Path) -> dict[str, Any]:
    root = Path(outdir) / "defects"
    root.mkdir(parents=True, exist_ok=True)
    defective: list[dict[str, Any]] = []
    clean: list[dict[str, Any]] = []

    def add_defective(name: str, group: str, fmt: str, expected_check: str, builder) -> None:
        path = root / f"{name}.{fmt}"
        extra = builder(path) or {}
        item = {
            "name": name, "group": group, "format": fmt, "path": str(path),
            "expected": "defect", "expected_check": expected_check,
        }
        item.update(extra)
        defective.append(item)

    def add_clean(name: str, fmt: str, builder) -> None:
        path = root / f"{name}.{fmt}"
        extra = builder(path) or {}
        item = {"name": name, "group": "clean", "format": fmt, "path": str(path), "expected": "clean"}
        item.update(extra)
        clean.append(item)

    def clean_deck(path: Path) -> None:
        write_presentation(path, [{"title": "Clean", "bullets": ["Short point"]}])

    # --- defective: formulas -------------------------------------------------
    add_defective("formula_wrong_cached_single", "wrong cached formula", "xlsx", "formulas", lambda p: write_workbook(
        p, [{"name": "Data", "rows": [["Value", 2], ["Double", {"formula": "=B1*2", "cached": 999}]]}]
    ))
    add_defective("formula_wrong_cached_two_sheets", "wrong cached formula", "xlsx", "formulas", lambda p: write_workbook(p, [
        {"name": "Data", "rows": [["Value", 2], ["Double", {"formula": "=B1*2", "cached": 4}]]},
        {"name": "Summary", "rows": [["Metric", "Value"], ["Total", {"formula": "=Data!B2+10", "cached": 999}]]},
    ]))

    # --- defective: layout ---------------------------------------------------
    add_defective("pptx_overflow_bullets", "text overflow", "pptx", "layout", lambda p: write_presentation(
        p, [{"title": "Overflow", "bullets": ["word " * 500]}]
    ))
    add_defective("pptx_overflow_unbreakable", "text overflow", "pptx", "layout", lambda p: write_presentation(
        p, [{"title": "Unbreakable", "bullets": ["x" * 600]}]
    ))

    def off_left(p: Path) -> None:
        clean_deck(p)
        prs = Presentation(str(p))
        prs.slides[0].shapes[0].left = -Inches(1)
        prs.save(str(p))

    add_defective("pptx_shape_off_left", "shape outside slide", "pptx", "layout", off_left)

    def off_bottom(p: Path) -> None:
        clean_deck(p)
        prs = Presentation(str(p))
        body = next(shape for shape in prs.slides[0].shapes if shape.name == "Body")
        body.top = prs.slide_height - Inches(1)
        prs.save(str(p))

    add_defective("pptx_shape_off_bottom", "shape outside slide", "pptx", "layout", off_bottom)

    def empty_placeholder(p: Path) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "Only a title"
        prs.save(str(p))

    add_defective("pptx_empty_placeholder", "empty placeholder", "pptx", "layout", empty_placeholder)

    def bad_pptx_font(p: Path) -> None:
        clean_deck(p)
        prs = Presentation(str(p))
        prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.name = "Comic Sans MS"
        prs.save(str(p))

    add_defective("pptx_undeclared_font", "undeclared font", "pptx", "layout", bad_pptx_font)

    def bad_docx_font(p: Path) -> None:
        write_docx(p, [{"type": "paragraph", "text": "Font check paragraph."}])
        from docx import Document
        doc = Document(str(p))
        doc.paragraphs[0].runs[0].font.name = "Comic Sans MS"
        doc.save(str(p))

    add_defective("docx_undeclared_font", "undeclared font", "docx", "layout", bad_docx_font)

    # --- defective: deck/source consistency ---------------------------------
    def mismatch_table(p: Path) -> dict[str, Any]:
        source = root / "source_mismatch_table.xlsx"
        _write_source(source, 120)
        write_presentation(p, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "999"]], "header": True}}])
        return {"source": str(source)}

    add_defective("deck_source_mismatch_table", "deck/source mismatch", "pptx", "consistency", mismatch_table)

    def mismatch_explicit(p: Path) -> dict[str, Any]:
        source = root / "source_mismatch_explicit.xlsx"
        _write_source(source, 120)
        write_presentation(p, [{"title": "Numbers", "bullets": ["999"]}])
        return {"source": str(source), "references": [{"slide": 1, "shape": "Body", "cell": "Summary!B2"}]}

    add_defective("deck_source_mismatch_explicit", "deck/source mismatch", "pptx", "consistency", mismatch_explicit)

    # --- defective: tampered after verification ------------------------------
    def tamper_xlsx(p: Path) -> dict[str, Any]:
        write_workbook(p, [{"name": "Data", "rows": [["Label", "Value"], ["Base", 2], ["Derived", {"formula": "=B2*3"}]]}])
        original = sha256_file(p)
        set_cells(p, "Data", [{"cell": "A1", "value": "Changed after verification"}])
        return {"expected_sha256": original}

    add_defective("tamper_xlsx_after_verify", "tampered after verification", "xlsx", "artifact", tamper_xlsx)

    def tamper_pptx(p: Path) -> dict[str, Any]:
        clean_deck(p)
        original = sha256_file(p)
        prs = Presentation(str(p))
        prs.core_properties.title = "Changed after verification"
        prs.save(str(p))
        return {"expected_sha256": original}

    add_defective("tamper_pptx_after_verify", "tampered after verification", "pptx", "artifact", tamper_pptx)

    # --- clean ---------------------------------------------------------------
    add_clean("clean_docx_basic", "docx", lambda p: write_docx(p, [
        {"type": "heading", "text": "Clean brief", "level": 1},
        {"type": "paragraph", "text": "Clean paragraph with no defects."},
        {"type": "paragraph", "text": "Second clean paragraph."},
    ]))
    add_clean("clean_docx_heading_table", "docx", lambda p: write_docx(p, [
        {"type": "heading", "text": "Report", "level": 1},
        {"type": "table", "header": True, "rows": [["Metric", "Value"], ["Revenue", "120"], ["Costs", "80"]]},
    ]))
    add_clean("clean_xlsx_computed_formulas", "xlsx", lambda p: write_workbook(p, [
        {"name": "Data", "rows": [["Value", 2], ["Double", {"formula": "=B1*2"}], ["Triple", {"formula": "=B1*3"}]]},
    ]))
    add_clean("clean_xlsx_static", "xlsx", lambda p: write_workbook(p, [
        {"name": "Data", "rows": [["Label", "Value"], ["Alpha", 1], ["Beta", 2]]},
    ]))

    def edited_xlsx(p: Path) -> None:
        write_workbook(p, [{"name": "Data", "rows": [
            ["Label", "Value"], ["Base", 2], ["Derived", {"formula": "=B2*3"}],
        ]}])
        edit_workbook(p, [{"op": "set_cell", "sheet": "Data", "cell": "B2", "value": 5}])

    add_clean("clean_xlsx_edited", "xlsx", edited_xlsx)
    add_clean("clean_pptx_basic", "pptx", lambda p: write_presentation(p, [{"title": "Clean", "bullets": ["Short point"]}]))

    def consistent_deck(p: Path) -> dict[str, Any]:
        source = root / "clean_source_consistent.xlsx"
        _write_source(source, 120)
        write_presentation(p, [{"title": "Numbers", "table": {"rows": [["Metric", "Value"], ["Revenue", "120"]], "header": True}}])
        return {"source": str(source)}

    add_clean("clean_pptx_consistent_source", "pptx", consistent_deck)

    def explicit_deck(p: Path) -> dict[str, Any]:
        source = root / "clean_source_explicit.xlsx"
        _write_source(source, 120)
        write_presentation(p, [{"title": "Numbers", "bullets": ["120"]}])
        return {"source": str(source), "references": [{"slide": 1, "shape": "Body", "cell": "Summary!B2"}]}

    add_clean("clean_pptx_explicit_refs", "pptx", explicit_deck)

    return {"root": str(root), "defective": defective, "clean": clean}
