"""PowerPoint read/write/edit operations with compact read tools."""
from __future__ import annotations

from pathlib import Path
from typing import Any, Iterator

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .errors import ToolError
from .fsutil import atomic_save, resolve_local_path
from .ooxml import sha256_file

SLIDE_W, SLIDE_H = 12192000, 6858000
TITLE_BOX = (Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.9))
BODY_BOX = (Inches(0.8), Inches(1.45), Inches(11.7), Inches(5.5))
TABLE_LEFT, TABLE_TOP, TABLE_W = Inches(0.8), Inches(1.45), Inches(11.7)


def _as_pptx(path: Path, must_exist: bool) -> Path:
    if path.suffix.lower() != ".pptx":
        raise ToolError("expected a .pptx file")
    if must_exist and not path.is_file():
        raise ToolError(f"file not found: {path}")
    return path


def _open(path: Path) -> Any:
    try:
        return Presentation(str(path))
    except Exception as exc:
        raise ToolError(f"cannot open PPTX: {type(exc).__name__}: {exc}") from exc


def iter_shapes(shapes: Any) -> Iterator[Any]:
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from iter_shapes(shape.shapes)


def _shape_type_name(shape: Any) -> str:
    value = getattr(shape, "shape_type", None)
    return getattr(value, "name", str(value))


def _set_bullet(paragraph: Any) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    for old in pPr.findall(qn("a:buNone")):
        pPr.remove(old)
    if pPr.find(qn("a:buChar")) is None:
        pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "\u2022"}))


def _add_textbox(slide: Any, name: str, box: tuple[Any, Any, Any, Any]) -> Any:
    left, top, width, height = box
    shape = slide.shapes.add_textbox(left, top, width, height)
    shape.name = name
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return shape


def _fill_text_shape(shape: Any, texts: list[str], font_pt: float, bold: bool, bullets: bool) -> None:
    tf = shape.text_frame
    tf.clear()
    for index, text in enumerate(texts):
        paragraph = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        run = paragraph.add_run()
        run.text = text
        run.font.size = Pt(font_pt)
        run.font.bold = bold
        if bullets:
            _set_bullet(paragraph)
            paragraph.space_after = Pt(6)


def _normalize_table(table: Any) -> tuple[list[list[Any]], bool]:
    if isinstance(table, list):
        rows, header = table, True
    elif isinstance(table, dict):
        unknown = set(table) - {"rows", "header"}
        if unknown:
            raise ToolError(f"table has unknown keys {sorted(unknown)}")
        rows, header = table.get("rows"), bool(table.get("header", True))
    else:
        raise ToolError("table must be an object with rows (or a list of rows)")
    if not isinstance(rows, list) or not rows or not all(isinstance(r, list) and r for r in rows):
        raise ToolError("table rows must be a non-empty list of non-empty lists")
    cols = len(rows[0])
    if any(len(r) != cols for r in rows):
        raise ToolError("table rows must all have the same number of columns")
    return rows, header


def _add_table(slide: Any, rows: list[list[Any]], header: bool, top: int, max_height: int) -> Any:
    cols = len(rows[0])
    height = min(int(len(rows) * Inches(0.45)), max_height)
    if height <= 0:
        height = min(int(len(rows) * Inches(0.45)), SLIDE_H - top)
    shape = slide.shapes.add_table(len(rows), cols, TABLE_LEFT, top, TABLE_W, Emu(height))
    shape.name = "Table"
    table = shape.table
    table.first_row = bool(header)
    row_h = max(1, int(height / len(rows)))
    for r_index, row in enumerate(rows):
        table.rows[r_index].height = Emu(row_h)
        for c_index, value in enumerate(row):
            if isinstance(value, (dict, list)):
                raise ToolError("table cell values must be scalars")
            cell = table.cell(r_index, c_index)
            cell.text = "" if value is None else str(value)
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(14)
                    run.font.bold = bool(header and r_index == 0)
    col_w = max(1, int(TABLE_W / cols))
    for column in table.columns:
        column.width = Emu(col_w)
    return shape


def _build_slide(prs: Any, spec: Any) -> Any:
    if not isinstance(spec, dict):
        raise ToolError("each slide spec must be an object")
    unknown = set(spec) - {"title", "bullets", "table", "notes"}
    if unknown:
        raise ToolError(f"unknown slide keys: {sorted(unknown)}")
    title = spec.get("title")
    bullets = spec.get("bullets") or []
    table = spec.get("table")
    notes = spec.get("notes")
    if title is not None and not isinstance(title, str):
        raise ToolError("slide title must be a string")
    if not isinstance(bullets, list) or not all(isinstance(item, str) for item in bullets):
        raise ToolError("slide bullets must be a list of strings")
    if notes is not None and not isinstance(notes, str):
        raise ToolError("slide notes must be a string")
    has_table = table is not None
    rows = None
    header = True
    if has_table:
        rows, header = _normalize_table(table)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if title:
        title_shape = _add_textbox(slide, "Title", TITLE_BOX)
        _fill_text_shape(title_shape, [title], 30, True, False)
    if bullets:
        body_top, body_h = (Inches(1.4), Inches(2.2)) if has_table else (Inches(1.45), Inches(5.5))
        body = _add_textbox(slide, "Body", (Inches(0.8), body_top, Inches(11.7), body_h))
        _fill_text_shape(body, bullets, 20, False, True)
    if has_table and rows is not None:
        top = Inches(3.8) if bullets else Inches(1.45)
        _add_table(slide, rows, header, top, SLIDE_H - top - Inches(0.35))
    if notes:
        slide.notes_slide.notes_text_frame.text = notes
    return slide


def write_presentation(
    path: str | Path,
    slides: Any,
    title: str | None = None,
    author: str | None = None,
) -> dict[str, Any]:
    target = _as_pptx(resolve_local_path(str(path)), False)
    if not isinstance(slides, list) or not slides:
        raise ToolError("slides must be a non-empty list")
    if title is not None and not isinstance(title, str):
        raise ToolError("title must be a string")
    if author is not None and not isinstance(author, str):
        raise ToolError("author must be a string")
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W)
    prs.slide_height = Emu(SLIDE_H)
    if title is not None:
        prs.core_properties.title = title
    if author is not None:
        prs.core_properties.author = author
    for spec in slides:
        _build_slide(prs, spec)
    atomic_save(target, lambda tmp: prs.save(str(tmp)))
    return {
        "ok": True, "path": str(target), "format": "pptx", "slides": len(slides),
        "sha256": sha256_file(target),
    }


def _slide_title(slide: Any) -> str:
    for shape in iter_shapes(slide.shapes):
        if not getattr(shape, "has_text_frame", False):
            continue
        is_title = shape.name == "Title"
        if getattr(shape, "is_placeholder", False):
            try:
                is_title = is_title or shape.placeholder_format.type in (
                    PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE,
                )
            except Exception:
                pass
        if is_title:
            lines = [line for line in shape.text_frame.text.splitlines() if line.strip()]
            if lines:
                return lines[0]
    return ""


def pptx_outline(path: str | Path) -> dict[str, Any]:
    """Return compact slide metadata: title, shape count and table shapes."""
    target = _as_pptx(resolve_local_path(str(path)), True)
    prs = _open(target)
    slides = []
    for index, slide in enumerate(prs.slides, start=1):
        shapes = list(iter_shapes(slide.shapes))
        tables = [
            {"rows": len(shape.table.rows), "cols": len(shape.table.columns)}
            for shape in shapes if getattr(shape, "has_table", False)
        ]
        slides.append({"index": index, "title": _slide_title(slide), "shapes": len(shapes), "tables": tables})
    return {
        "path": str(target), "title": prs.core_properties.title or "",
        "slide_count": len(slides), "slides": slides,
    }


def pptx_slide(path: str | Path, index: Any, include_notes: bool = False) -> dict[str, Any]:
    """Return the text and tables of one slide (1-based index)."""
    target = _as_pptx(resolve_local_path(str(path)), True)
    prs = _open(target)
    if not isinstance(index, int) or isinstance(index, bool) or not 1 <= index <= len(prs.slides):
        raise ToolError(f"slide index out of range: {index!r} (1-based; deck has {len(prs.slides)} slides)")
    slide = prs.slides[index - 1]
    lines: list[str] = []
    tables: list[list[list[str]]] = []
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False):
            text = shape.text_frame.text
            if text.strip():
                lines.append(text)
        if getattr(shape, "has_table", False):
            tables.append([[cell.text for cell in row.cells] for row in shape.table.rows])
    result: dict[str, Any] = {"index": index, "text": "\n".join(lines), "tables": tables}
    if include_notes:
        result["notes"] = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    return result


def pptx_add_slide(path: str | Path, spec: Any) -> dict[str, Any]:
    """Append one slide built from title, bullets, table and notes."""
    target = _as_pptx(resolve_local_path(str(path)), True)
    if not isinstance(spec, dict):
        raise ToolError("slide spec must be an object")
    prs = _open(target)
    _build_slide(prs, spec)
    slide_count = len(prs.slides)
    atomic_save(target, lambda tmp: prs.save(str(tmp)))
    return {
        "ok": True, "path": str(target), "slides": slide_count, "index": slide_count,
        "sha256": sha256_file(target),
    }
