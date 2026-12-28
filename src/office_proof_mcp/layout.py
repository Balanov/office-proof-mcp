"""Deterministic layout checks for PPTX and DOCX, using estimated text metrics."""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

_EMU_PER_PT = 12700
TOL_EMU = 9144
_NARROW = set("ilI.,:;'|![]()")
_WIDE = set("mwMW@%&")


def _local(tag: Any) -> str:
    return str(tag).rsplit("}", 1)[-1]


def _char_factor(ch: str, bold: bool) -> float:
    if ch == " " or ch in _NARROW:
        factor = 0.28
    elif ch in _WIDE:
        factor = 0.85
    elif ch.isupper():
        factor = 0.62
    elif ch.isdigit():
        factor = 0.55
    else:
        factor = 0.52
    return factor * (1.08 if bold else 1.0)


def _measure_emu(text: str, font_pt: float, bold: bool) -> float:
    return sum(_char_factor(ch, bold) for ch in text) * font_pt * _EMU_PER_PT


def estimate_text_overflow(
    paragraphs: list[dict[str, Any]],
    width_emu: int,
    height_emu: int,
    margins: tuple[int, int, int, int],
    default_font_pt: float = 18.0,
    word_wrap: bool = True,
) -> dict[str, Any]:
    """Estimate wrapped line count and height; flags vertical and horizontal overflow."""
    left, right, top, bottom = margins
    avail_w = max(0, int(width_emu) - int(left) - int(right))
    avail_h = max(0, int(height_emu) - int(top) - int(bottom))
    total_h = 0.0
    horizontal = False
    total_lines = 0
    longest_line = 0.0
    for paragraph in paragraphs:
        text = paragraph.get("text", "") or ""
        font_pt = float(paragraph.get("font_pt") or default_font_pt)
        bold = bool(paragraph.get("bold"))
        space = float(paragraph.get("space_before_pt") or 0) + float(paragraph.get("space_after_pt") or 0)
        chunks = re.split(r"[\n\v\r]", text)
        para_lines = 0
        for chunk in chunks:
            if not chunk:
                para_lines += 1
                continue
            if not word_wrap:
                line_w = _measure_emu(chunk, font_pt, bold)
                longest_line = max(longest_line, line_w)
                horizontal = horizontal or line_w > avail_w + _EMU_PER_PT
                para_lines += 1
                continue
            current = 0.0
            lines_here = 1
            space_w = _measure_emu(" ", font_pt, bold)
            for word in chunk.split(" "):
                if not word:
                    continue
                word_w = _measure_emu(word, font_pt, bold)
                longest_line = max(longest_line, word_w)
                if word_w > avail_w + _EMU_PER_PT:
                    horizontal = True
                if current == 0.0:
                    current = word_w
                elif current + space_w + word_w <= avail_w:
                    current += space_w + word_w
                else:
                    lines_here += 1
                    current = word_w
            para_lines += lines_here
        total_lines += para_lines
        total_h += para_lines * font_pt * 1.2 * _EMU_PER_PT + space * _EMU_PER_PT
    kinds: list[str] = []
    if total_h > avail_h + _EMU_PER_PT:
        kinds.append("vertical")
    if horizontal:
        kinds.append("horizontal")
    return {
        "overflow": bool(kinds), "kinds": kinds,
        "estimated_height_emu": int(total_h), "available_height_emu": avail_h,
        "longest_line_emu": int(longest_line), "available_width_emu": avail_w, "lines": total_lines,
    }


def _counts(findings: list[dict[str, Any]]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for finding in findings:
        kind = finding.get("type", "unknown")
        counts[kind] = counts.get(kind, 0) + 1
    return counts


def _result(findings: list[dict[str, Any]], scope: str, extra: dict[str, Any] | None = None) -> tuple[str, str, dict[str, Any]]:
    evidence: dict[str, Any] = {"applicable": True, "findings": findings, "counts": _counts(findings)}
    if extra:
        evidence.update(extra)
    if findings:
        summary = ", ".join(f"{key}({value})" for key, value in sorted(evidence["counts"].items()))
        return "failed", f"{len(findings)} layout finding(s) in {scope}: {summary}", evidence
    return "passed", f"no layout findings in {scope}", evidence


def _paragraph_info(paragraph: Any, default_pt: float) -> dict[str, Any]:
    sizes: list[float] = []
    bold = False
    for run in paragraph.runs:
        if run.font.size is not None:
            try:
                sizes.append(float(run.font.size.pt))
            except Exception:
                pass
        if run.font.bold:
            bold = True
    try:
        if paragraph.font.size is not None:
            sizes.append(float(paragraph.font.size.pt))
        if paragraph.font.bold:
            bold = True
    except Exception:
        pass
    font_pt = max(sizes) if sizes else default_pt
    space_before = 0.0
    space_after = 0.0
    try:
        if paragraph.space_before is not None:
            space_before = float(paragraph.space_before.pt)
        if paragraph.space_after is not None:
            space_after = float(paragraph.space_after.pt)
    except Exception:
        pass
    return {
        "text": paragraph.text, "font_pt": font_pt, "bold": bold,
        "space_before_pt": space_before, "space_after_pt": space_after,
    }


def _emu(value: Any, fallback: int) -> int:
    return int(value) if value is not None else fallback


def _check_text_frame(
    frame: Any,
    width: int,
    height: int,
    label: str,
    findings: list[dict[str, Any]],
    container: dict[str, Any],
    default_pt: float = 18.0,
) -> None:
    if width <= 0 or height <= 0:
        return
    paragraphs = [_paragraph_info(paragraph, default_pt) for paragraph in frame.paragraphs]
    if not any(item["text"].strip() for item in paragraphs):
        return
    margins = (
        _emu(getattr(frame, "margin_left", None), 91440),
        _emu(getattr(frame, "margin_right", None), 91440),
        _emu(getattr(frame, "margin_top", None), 45720),
        _emu(getattr(frame, "margin_bottom", None), 45720),
    )
    word_wrap = getattr(frame, "word_wrap", None) is not False
    fit = estimate_text_overflow(paragraphs, width, height, margins, default_pt, word_wrap)
    if fit["overflow"]:
        finding = {"type": "text_overflow", **container, "shape": label, **fit}
        findings.append(finding)


def _shape_has_content(shape: Any) -> bool:
    if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
        return True
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    return True
    if getattr(shape, "has_chart", False):
        return True
    shape_type = str(getattr(getattr(shape, "shape_type", None), "name", "")).upper()
    return any(token in shape_type for token in ("PICTURE", "CHART", "MEDIA", "OLE", "TABLE"))


def _pptx_declared_fonts(zf: zipfile.ZipFile) -> set[str]:
    declared: set[str] = set()

    def collect(root: ET.Element) -> None:
        for element in root.iter():
            typeface = element.get("typeface")
            if typeface:
                value = typeface.strip()
                if value and not value.startswith("+"):
                    declared.add(value.casefold())

    for name in zf.namelist():
        lower = name.lower()
        if (lower.startswith("ppt/theme/") and lower.endswith(".xml")) or lower == "ppt/presentation.xml":
            try:
                collect(ET.fromstring(zf.read(name)))
            except ET.ParseError:
                continue
    return declared


def _pptx_font_findings(zf: zipfile.ZipFile, declared: set[str]) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()
    for name in zf.namelist():
        lower = name.lower()
        if not (lower.endswith(".xml") and (
            lower.startswith("ppt/slides/slide") or lower.startswith("ppt/notesslides/")
            or lower.startswith("ppt/charts/")
        )):
            continue
        try:
            root = ET.fromstring(zf.read(name))
        except ET.ParseError:
            continue
        for element in root.iter():
            if _local(element.tag) not in ("latin", "ea", "cs", "sym", "buFont"):
                continue
            typeface = (element.get("typeface") or "").strip()
            if not typeface or typeface.startswith("+"):
                continue
            key = (name, typeface.casefold())
            if key in seen or typeface.casefold() in declared:
                continue
            seen.add(key)
            findings.append({"type": "undeclared_font", "part": name, "typeface": typeface})
    return findings


def _check_pptx(target: Path) -> tuple[str, str, dict[str, Any]]:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER

    from .pptx_ops import iter_shapes

    try:
        prs = Presentation(str(target))
    except Exception as exc:
        return "failed", f"cannot open PPTX: {type(exc).__name__}: {exc}", {
            "applicable": True, "findings": [{"type": "open_error", "error": f"{type(exc).__name__}: {exc}"}],
            "counts": {"open_error": 1},
        }
    slide_w = int(prs.slide_width or 12192000)
    slide_h = int(prs.slide_height or 6858000)
    exempt = {
        getattr(PP_PLACEHOLDER, name) for name in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
        if hasattr(PP_PLACEHOLDER, name)
    }
    findings: list[dict[str, Any]] = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            left, top = shape.left, shape.top
            width, height = shape.width, shape.height
            if None not in (left, top, width, height):
                left_i, top_i, width_i, height_i = int(left), int(top), int(width), int(height)
                if (left_i < -TOL_EMU or top_i < -TOL_EMU
                        or left_i + width_i > slide_w + TOL_EMU or top_i + height_i > slide_h + TOL_EMU):
                    findings.append({
                        "type": "shape_outside_slide", "slide": slide_no, "shape": shape.name,
                        "left": left_i, "top": top_i, "right": left_i + width_i, "bottom": top_i + height_i,
                        "slide_width": slide_w, "slide_height": slide_h,
                    })
            if getattr(shape, "is_placeholder", False):
                try:
                    ptype = shape.placeholder_format.type
                except Exception:
                    ptype = None
                if ptype not in exempt and not _shape_has_content(shape):
                    findings.append({
                        "type": "empty_placeholder", "slide": slide_no, "shape": shape.name,
                        "placeholder_type": getattr(ptype, "name", str(ptype)),
                    })
        for shape in iter_shapes(slide.shapes):
            if getattr(shape, "has_text_frame", False) and shape.width is not None and shape.height is not None:
                _check_text_frame(shape.text_frame, int(shape.width), int(shape.height), shape.name,
                                  findings, {"slide": slide_no}, default_pt=18.0)
            if getattr(shape, "has_table", False):
                table = shape.table
                for r_index, row in enumerate(table.rows):
                    row_height = row.height
                    if row_height is None:
                        row_height = int(int(shape.height) / max(1, len(table.rows))) if shape.height is not None else 0
                    for c_index, cell in enumerate(row.cells):
                        try:
                            cell_width = int(cell.width)
                        except Exception:
                            cell_width = int(table.columns[c_index].width)
                        _check_text_frame(cell.text_frame, cell_width, int(row_height or 0),
                                          f"{shape.name}[{r_index + 1},{c_index + 1}]", findings,
                                          {"slide": slide_no}, default_pt=14.0)
    try:
        with zipfile.ZipFile(target, "r") as zf:
            declared = _pptx_declared_fonts(zf)
            findings.extend(_pptx_font_findings(zf, declared))
    except (zipfile.BadZipFile, OSError) as exc:
        return "failed", f"cannot read PPTX package: {exc}", {
            "applicable": True, "findings": [{"type": "open_error", "error": str(exc)}],
            "counts": {"open_error": 1},
        }
    return _result(findings, f"{len(prs.slides)} slide(s)", {"slides": len(prs.slides)})


def _docx_declared_fonts(zf: zipfile.ZipFile) -> set[str]:
    declared: set[str] = set()
    for name in zf.namelist():
        lower = name.lower()
        if lower == "word/fonttable.xml":
            try:
                root = ET.fromstring(zf.read(name))
            except ET.ParseError:
                continue
            for element in root.iter():
                if _local(element.tag) != "font":
                    continue
                for key, value in element.attrib.items():
                    if _local(key) == "name" and value.strip():
                        declared.add(value.strip().casefold())
        elif lower.startswith("word/theme/") and lower.endswith(".xml"):
            try:
                root = ET.fromstring(zf.read(name))
            except ET.ParseError:
                continue
            for element in root.iter():
                typeface = (element.get("typeface") or "").strip()
                if typeface and not typeface.startswith("+"):
                    declared.add(typeface.casefold())
    return declared


def _docx_font_findings(zf: zipfile.ZipFile, declared: set[str]) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()
    for name in zf.namelist():
        lower = name.lower()
        if not (lower.endswith(".xml") and (
            lower == "word/document.xml" or lower.startswith("word/header")
            or lower.startswith("word/footer") or lower in ("word/footnotes.xml", "word/endnotes.xml")
        )):
            continue
        try:
            root = ET.fromstring(zf.read(name))
        except ET.ParseError:
            continue
        for element in root.iter():
            if _local(element.tag) != "rFonts":
                continue
            for key, value in element.attrib.items():
                if _local(key) not in ("ascii", "hAnsi", "eastAsia", "cs"):
                    continue
                typeface = (value or "").strip()
                if not typeface or typeface.startswith("+"):
                    continue
                dedupe = (name, typeface.casefold())
                if dedupe in seen or typeface.casefold() in declared:
                    continue
                seen.add(dedupe)
                findings.append({"type": "undeclared_font", "part": name, "typeface": typeface})
    return findings


def _first_descendant(element: ET.Element, local_name: str) -> ET.Element | None:
    for child in element.iter():
        if _local(child.tag) == local_name:
            return child
    return None


def _check_docx(target: Path) -> tuple[str, str, dict[str, Any]]:
    from docx import Document

    try:
        doc = Document(str(target))
        page_w = int(doc.sections[0].page_width or 7772400) if doc.sections else 7772400
        page_h = int(doc.sections[0].page_height or 10058400) if doc.sections else 10058400
        left_margin = int(doc.sections[0].left_margin or 914400) if doc.sections else 914400
        top_margin = int(doc.sections[0].top_margin or 914400) if doc.sections else 914400
    except Exception as exc:
        return "failed", f"cannot open DOCX: {type(exc).__name__}: {exc}", {
            "applicable": True, "findings": [{"type": "open_error", "error": f"{type(exc).__name__}: {exc}"}],
            "counts": {"open_error": 1},
        }
    findings: list[dict[str, Any]] = []
    try:
        with zipfile.ZipFile(target, "r") as zf:
            try:
                root = ET.fromstring(zf.read("word/document.xml"))
            except (KeyError, ET.ParseError) as exc:
                return "failed", f"cannot parse word/document.xml: {exc}", {
                    "applicable": True, "findings": [{"type": "open_error", "error": str(exc)}],
                    "counts": {"open_error": 1},
                }
            for drawing in root.iter():
                if _local(drawing.tag) not in ("anchor", "inline"):
                    continue
                extent = _first_descendant(drawing, "extent")
                try:
                    cx = int(extent.get("cx", "0")) if extent is not None else 0
                    cy = int(extent.get("cy", "0")) if extent is not None else 0
                except ValueError:
                    cx = cy = 0
                if _local(drawing.tag) == "inline":
                    if cx > page_w + TOL_EMU or cy > page_h - top_margin + TOL_EMU:
                        findings.append({"type": "shape_outside_page", "part": "word/document.xml",
                                         "width": cx, "height": cy, "page_width": page_w, "page_height": page_h})
                else:
                    pos_h = _first_descendant(drawing, "positionH")
                    pos_v = _first_descendant(drawing, "positionV")
                    off_h = _first_descendant(pos_h, "posOffset") if pos_h is not None else None
                    off_v = _first_descendant(pos_v, "posOffset") if pos_v is not None else None
                    x = y = None
                    if off_h is not None and (off_h.text or "").strip().lstrip("-").isdigit():
                        rel = (pos_h.get("relativeFrom") or "").lower() if pos_h is not None else ""
                        origin = 0 if rel == "page" else left_margin if rel in ("margin", "leftmargin", "column") else None
                        if origin is not None:
                            x = origin + int((off_h.text or "0").strip())
                    if off_v is not None and (off_v.text or "").strip().lstrip("-").isdigit():
                        rel = (pos_v.get("relativeFrom") or "").lower() if pos_v is not None else ""
                        origin = 0 if rel == "page" else top_margin if rel in ("margin", "topmargin") else None
                        if origin is not None:
                            y = origin + int((off_v.text or "0").strip())
                    if x is not None and y is not None and (
                        x < -TOL_EMU or y < -TOL_EMU or x + cx > page_w + TOL_EMU or y + cy > page_h + TOL_EMU
                    ):
                        findings.append({"type": "shape_outside_page", "part": "word/document.xml",
                                         "left": x, "top": y, "width": cx, "height": cy,
                                         "page_width": page_w, "page_height": page_h})
                if cx > 0 and cy > 0:
                    content = _first_descendant(drawing, "txbxContent")
                    if content is not None:
                        paragraphs: list[dict[str, Any]] = []
                        for para in content.iter():
                            if _local(para.tag) != "p":
                                continue
                            text = "".join((node.text or "") for node in para.iter() if _local(node.tag) == "t")
                            sizes: list[float] = []
                            for node in para.iter():
                                if _local(node.tag) == "sz":
                                    for key, value in node.attrib.items():
                                        if _local(key) == "val":
                                            try:
                                                sizes.append(float(value) / 2.0)
                                            except ValueError:
                                                pass
                            paragraphs.append({"text": text, "font_pt": max(sizes) if sizes else 11.0})
                        fit = estimate_text_overflow(paragraphs, cx, cy, (91440, 91440, 45720, 45720), 11.0)
                        if fit["overflow"]:
                            findings.append({"type": "text_overflow", "part": "word/document.xml", "shape": "textbox", **fit})
            declared = _docx_declared_fonts(zf)
            findings.extend(_docx_font_findings(zf, declared))
    except (zipfile.BadZipFile, OSError) as exc:
        return "failed", f"cannot read DOCX package: {exc}", {
            "applicable": True, "findings": [{"type": "open_error", "error": str(exc)}],
            "counts": {"open_error": 1},
        }
    return _result(findings, "document", {"paragraphs": len(doc.paragraphs), "tables": len(doc.tables)})


def check_layout(path: str | Path, kind: str | None = None) -> tuple[str, str, dict[str, Any]]:
    """Run deterministic layout checks. Returns (status, reason, evidence)."""
    from .errors import ToolError
    from .fsutil import resolve_local_path
    from .ooxml import detect_kind

    target = resolve_local_path(str(path))
    if not target.is_file():
        raise ToolError(f"file not found: {target}")
    actual_kind = detect_kind(target)
    if kind is not None and kind != actual_kind:
        raise ToolError(f"layout kind {kind!r} does not match file kind {actual_kind!r}")
    if actual_kind == "xlsx":
        return "skipped", "layout checks apply to .docx and .pptx files", {"applicable": False}
    if actual_kind == "pptx":
        return _check_pptx(target)
    return _check_docx(target)
