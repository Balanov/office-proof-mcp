"""Word read/write/edit operations with compact read tools."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from docx import Document

from .errors import ToolError
from .fsutil import atomic_save, resolve_local_path
from .ooxml import sha256_file

_OUTLINE_CHARS = 120


def _as_docx(path: Path, must_exist: bool) -> Path:
    if path.suffix.lower() != ".docx":
        raise ToolError("expected a .docx file")
    if must_exist and not path.is_file():
        raise ToolError(f"file not found: {path}")
    return path


def _open(path: Path) -> Any:
    try:
        return Document(str(path))
    except Exception as exc:
        raise ToolError(f"cannot open DOCX: {type(exc).__name__}: {exc}") from exc


def _add_table(doc: Any, rows: Any, header: bool = True) -> None:
    if not isinstance(rows, list) or not rows or not all(isinstance(r, list) and r for r in rows):
        raise ToolError("table rows must be a non-empty list of non-empty lists")
    cols = len(rows[0])
    if any(len(r) != cols for r in rows):
        raise ToolError("table rows must all have the same number of columns")
    table = doc.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    for r_index, row in enumerate(rows):
        for c_index, value in enumerate(row):
            if isinstance(value, (dict, list)):
                raise ToolError("table cell values must be strings, numbers, booleans or null")
            cell = table.cell(r_index, c_index)
            cell.text = "" if value is None else str(value)
            if header and r_index == 0:
                for run in cell.paragraphs[0].runs:
                    run.bold = True


def _add_block(doc: Any, block: Any) -> None:
    if not isinstance(block, dict) or not isinstance(block.get("type"), str):
        raise ToolError("each content block needs a string type")
    kind = block["type"]
    if kind == "heading":
        text = block.get("text")
        level = block.get("level", 1)
        if not isinstance(text, str) or not text.strip():
            raise ToolError("heading needs non-empty text")
        if not isinstance(level, int) or isinstance(level, bool) or not 1 <= level <= 9:
            raise ToolError("heading level must be an integer from 1 to 9")
        doc.add_heading(text, level=level)
    elif kind == "paragraph":
        text = block.get("text")
        if not isinstance(text, str):
            raise ToolError("paragraph needs string text")
        style = block.get("style")
        if style is not None and not isinstance(style, str):
            raise ToolError("paragraph style must be a string")
        try:
            doc.add_paragraph(text, style=style) if style else doc.add_paragraph(text)
        except Exception as exc:
            raise ToolError(f"invalid paragraph style {style!r}: {exc}") from exc
    elif kind == "bullets":
        items = block.get("items")
        if not isinstance(items, list) or not items or not all(isinstance(item, str) for item in items):
            raise ToolError("bullets needs a non-empty list of strings")
        for item in items:
            doc.add_paragraph(item, style="List Bullet")
    elif kind == "table":
        _add_table(doc, block.get("rows"), bool(block.get("header", True)))
    elif kind == "page_break":
        doc.add_page_break()
    else:
        raise ToolError(f"unknown content block type: {kind}")


def write_docx(
    path: str | Path,
    content: Any,
    title: str | None = None,
    author: str | None = None,
) -> dict[str, Any]:
    target = _as_docx(resolve_local_path(str(path)), False)
    if not isinstance(content, list):
        raise ToolError("content must be a list of blocks")
    doc = Document()
    if title is not None:
        if not isinstance(title, str):
            raise ToolError("title must be a string")
        doc.core_properties.title = title
    if author is not None:
        if not isinstance(author, str):
            raise ToolError("author must be a string")
        doc.core_properties.author = author
    for block in content:
        _add_block(doc, block)
    atomic_save(target, lambda tmp: doc.save(str(tmp)))
    return {
        "ok": True, "path": str(target), "format": "docx", "blocks": len(content),
        "paragraphs": len(doc.paragraphs), "tables": len(doc.tables), "sha256": sha256_file(target),
    }


def _preview(text: str, limit: int = _OUTLINE_CHARS) -> str:
    return text if len(text) <= limit else text[: limit - 3].rstrip() + "..."


def docx_outline(path: str | Path) -> dict[str, Any]:
    """Return compact paragraph previews and table dimensions."""
    target = _as_docx(resolve_local_path(str(path)), True)
    doc = _open(target)
    paragraphs = [
        {
            "index": index,
            "style": paragraph.style.name if paragraph.style is not None else "",
            "text": _preview(paragraph.text),
        }
        for index, paragraph in enumerate(doc.paragraphs)
    ]
    tables = [
        {"index": index, "rows": len(table.rows), "cols": len(table.columns)}
        for index, table in enumerate(doc.tables)
    ]
    return {
        "path": str(target), "title": doc.core_properties.title or "",
        "paragraphs": paragraphs, "tables": tables,
    }


def docx_paragraph(path: str | Path, index: Any) -> dict[str, Any]:
    """Return the full text and style of one body paragraph (0-based)."""
    target = _as_docx(resolve_local_path(str(path)), True)
    doc = _open(target)
    if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(doc.paragraphs):
        raise ToolError(f"paragraph index out of range: {index!r} (document has {len(doc.paragraphs)})")
    paragraph = doc.paragraphs[index]
    return {
        "index": index,
        "style": paragraph.style.name if paragraph.style is not None else "",
        "text": paragraph.text,
    }


def docx_find(
    path: str | Path,
    term: Any,
    match_case: bool = False,
    limit: int = 50,
) -> dict[str, Any]:
    """Find paragraphs containing term in the body and table cells."""
    target = _as_docx(resolve_local_path(str(path)), True)
    if not isinstance(term, str) or not term:
        raise ToolError("term must be a non-empty string")
    if not isinstance(limit, int) or isinstance(limit, bool) or not 1 <= limit <= 1000:
        raise ToolError("limit must be an integer from 1 to 1000")
    doc = _open(target)
    needle = term if match_case else term.casefold()
    matches: list[dict[str, Any]] = []
    truncated = False

    def hit(text: str) -> bool:
        return (term if match_case else needle) in (text if match_case else text.casefold())

    for index, paragraph in enumerate(doc.paragraphs):
        if not hit(paragraph.text):
            continue
        if len(matches) >= limit:
            truncated = True
            break
        matches.append({"index": index, "text": paragraph.text})
    if not truncated:
        for t_index, table in enumerate(doc.tables):
            for r_index, row in enumerate(table.rows):
                for c_index, cell in enumerate(row.cells):
                    text = cell.text
                    if not hit(text):
                        continue
                    if len(matches) >= limit:
                        truncated = True
                        break
                    matches.append({"table": t_index, "row": r_index, "col": c_index, "text": text})
                if truncated:
                    break
            if truncated:
                break
    return {"count": len(matches), "matches": matches, "truncated": truncated}


def docx_table(path: str | Path, index: Any = 0) -> dict[str, Any]:
    """Extract one table as rows of strings."""
    target = _as_docx(resolve_local_path(str(path)), True)
    doc = _open(target)
    if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(doc.tables):
        raise ToolError(f"table index out of range: {index!r} (document has {len(doc.tables)} tables)")
    table = doc.tables[index]
    rows = [[cell.text for cell in row.cells] for row in table.rows]
    return {
        "index": index, "rows": rows,
        "row_count": len(rows), "col_count": len(rows[0]) if rows else 0,
    }


def _iter_editable_paragraphs(doc: Any) -> list[Any]:
    found: list[Any] = []
    seen: set[int] = set()

    def add(paragraphs: Any) -> None:
        for paragraph in paragraphs:
            key = id(paragraph._element)
            if key not in seen:
                seen.add(key)
                found.append(paragraph)

    add(doc.paragraphs)
    pending = list(doc.tables)
    while pending:
        table = pending.pop(0)
        for row in table.rows:
            for cell in row.cells:
                add(cell.paragraphs)
                pending.extend(cell.tables)
    for section in doc.sections:
        for container in (section.header, section.footer):
            add(container.paragraphs)
            pending.extend(container.tables)
        while pending:
            table = pending.pop(0)
            for row in table.rows:
                for cell in row.cells:
                    add(cell.paragraphs)
                    pending.extend(cell.tables)
    return found


def _set_paragraph_text(paragraph: Any, text: str) -> None:
    runs = list(paragraph.runs)
    if runs:
        runs[0].text = text
        for run in runs[1:]:
            run._element.getparent().remove(run._element)
    else:
        paragraph.add_run(text)


def _replace_in_paragraph(paragraph: Any, old: str, new: str) -> int:
    runs = list(paragraph.runs)
    joined = "".join(run.text for run in runs)
    count = joined.count(old)
    if not count or not runs:
        return 0
    runs[0].text = joined.replace(old, new)
    for run in runs[1:]:
        run._element.getparent().remove(run._element)
    return count


def docx_replace(
    path: str | Path,
    index: int | None = None,
    find: str | None = None,
    replace: str | None = None,
    text: str | None = None,
) -> dict[str, Any]:
    """Replace a whole paragraph (by index) or substring occurrences."""
    target = _as_docx(resolve_local_path(str(path)), True)
    doc = _open(target)
    replaced = 0
    if index is not None:
        if not isinstance(index, int) or isinstance(index, bool) or not 0 <= index < len(doc.paragraphs):
            raise ToolError(f"paragraph index out of range: {index!r} (document has {len(doc.paragraphs)})")
        paragraph = doc.paragraphs[index]
        if text is not None:
            if find is not None or replace is not None:
                raise ToolError("use either text or find/replace, not both")
            if not isinstance(text, str):
                raise ToolError("text must be a string")
            _set_paragraph_text(paragraph, text)
            replaced = 1
        else:
            if not isinstance(find, str) or not find or not isinstance(replace, str):
                raise ToolError("need text, or find and replace strings")
            replaced = _replace_in_paragraph(paragraph, find, replace)
            if not replaced:
                raise ToolError(f"text not found in paragraph {index}: {find[:80]!r}")
    else:
        if text is not None:
            raise ToolError("text replacement needs a paragraph index")
        if not isinstance(find, str) or not find or not isinstance(replace, str):
            raise ToolError("without index, find and replace strings are required")
        for paragraph in _iter_editable_paragraphs(doc):
            replaced += _replace_in_paragraph(paragraph, find, replace)
        if not replaced:
            raise ToolError(f"text not found: {find[:80]!r}")
    atomic_save(target, lambda tmp: doc.save(str(tmp)))
    return {"ok": True, "path": str(target), "replaced": replaced, "sha256": sha256_file(target)}
