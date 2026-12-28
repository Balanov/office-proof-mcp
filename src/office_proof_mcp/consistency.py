"""Deck-to-workbook consistency checks with explicit or label-table references."""
from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .errors import ToolError
from .fsutil import resolve_local_path
from .pptx_ops import iter_shapes

_CELL_REF = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*$")


def parse_numeric_text(text: str) -> float | None:
    cleaned = str(text).strip()
    for symbol in ("$", "€", "£", "₽", " ", "\u00a0"):
        cleaned = cleaned.replace(symbol, "")
    if cleaned.startswith("(") and cleaned.endswith(")"):
        cleaned = "-" + cleaned[1:-1]
    percent = cleaned.endswith("%")
    if percent:
        cleaned = cleaned[:-1]
    cleaned = cleaned.replace(",", "")
    try:
        value = float(cleaned)
    except ValueError:
        return None
    if not math.isfinite(value):
        return None
    return value / 100.0 if percent else value


def values_match(deck_text: str, workbook_value: Any) -> bool:
    if workbook_value is None:
        return False
    text = str(deck_text).strip()
    if isinstance(workbook_value, bool):
        return text.lower() == ("true" if workbook_value else "false")
    if isinstance(workbook_value, (int, float)):
        parsed = parse_numeric_text(text)
        return parsed is not None and math.isclose(parsed, float(workbook_value), rel_tol=1e-6, abs_tol=1e-9)
    expected = str(workbook_value).strip()
    if text == expected:
        return True
    left, right = parse_numeric_text(text), parse_numeric_text(expected)
    return left is not None and right is not None and math.isclose(left, right, rel_tol=1e-6, abs_tol=1e-9)


def _match_text(deck_text: str, workbook_value: Any) -> str:
    if values_match(deck_text, workbook_value):
        return deck_text.strip()
    for line in deck_text.splitlines():
        stripped = line.strip()
        if stripped and values_match(stripped, workbook_value):
            return stripped
    return deck_text.strip()


def _parse_reference(ref: Any) -> tuple[str, str]:
    if not isinstance(ref, str) or "!" not in ref:
        raise ToolError(f"reference must look like Sheet!B2, got {ref!r}")
    sheet, coord = ref.rsplit("!", 1)
    sheet = sheet.strip()
    if len(sheet) >= 2 and sheet[0] == sheet[-1] == "'":
        sheet = sheet[1:-1].replace("''", "'")
    coord = coord.replace("$", "").strip().upper()
    if not sheet or not _CELL_REF.match(coord):
        raise ToolError(f"invalid cell reference: {ref!r}")
    return sheet, coord


def _load_source(path: Path) -> tuple[dict[tuple[str, str], Any], dict[str, list[tuple[str, Any]]]]:
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as exc:
        raise ToolError(f"cannot open source workbook: {type(exc).__name__}: {exc}") from exc
    cells: dict[tuple[str, str], Any] = {}
    labels: dict[str, list[tuple[str, Any]]] = {}
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    value = cell.value
                    if value is not None:
                        cells[(ws.title, cell.coordinate.upper())] = value
                    if isinstance(value, str) and value.strip():
                        right_cell = ws.cell(row=cell.row, column=cell.column + 1)
                        right = right_cell.value
                        if right is not None:
                            key = " ".join(value.split()).casefold()
                            labels.setdefault(key, []).append((f"{ws.title}!{right_cell.coordinate}", right))
    finally:
        wb.close()
    return cells, labels


def _comparison(slide: int, shape: str, row: int | None, column: int | None,
                deck_text: str, cell_ref: str, workbook_value: Any, matched_text: str) -> dict[str, Any]:
    parsed = parse_numeric_text(matched_text)
    return {
        "slide": slide, "shape": shape, "row": row, "column": column, "cell": cell_ref,
        "deck_text": deck_text, "deck_value": parsed if parsed is not None else deck_text,
        "workbook_value": workbook_value, "match": values_match(matched_text, workbook_value),
    }


def _find_shape(slide: Any, name: str) -> Any:
    for shape in iter_shapes(slide.shapes):
        if shape.name == name:
            return shape
    return None


def _explicit_comparisons(prs: Any, cells: dict[tuple[str, str], Any], references: list[Any]):
    comparisons: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    for index, ref in enumerate(references):
        if not isinstance(ref, dict):
            errors.append({"reference": index, "error": "reference must be an object"})
            continue
        unknown = set(ref) - {"slide", "shape", "row", "column", "cell"}
        if unknown:
            errors.append({"reference": index, "error": f"unknown keys {sorted(unknown)}"})
            continue
        slide_no = ref.get("slide")
        if not isinstance(slide_no, int) or isinstance(slide_no, bool) or not 1 <= slide_no <= len(prs.slides):
            errors.append({"reference": index, "slide": slide_no, "error": "slide index out of range"})
            continue
        try:
            sheet, coord = _parse_reference(ref.get("cell"))
        except ToolError as exc:
            errors.append({"reference": index, "error": str(exc)})
            continue
        key = (sheet, coord)
        if key not in cells:
            errors.append({"reference": index, "cell": ref.get("cell"), "error": "cell not found in source workbook"})
            continue
        workbook_value = cells[key]
        slide = prs.slides[slide_no - 1]
        shape_name = ref.get("shape")
        row = ref.get("row")
        column = ref.get("column")
        if shape_name is not None and not isinstance(shape_name, str):
            errors.append({"reference": index, "error": "shape must be a string"})
            continue
        if row is not None or column is not None:
            if not (isinstance(row, int) and not isinstance(row, bool) and isinstance(column, int) and not isinstance(column, bool)):
                errors.append({"reference": index, "error": "row and column must both be 1-based integers"})
                continue
            if shape_name is not None:
                shape = _find_shape(slide, shape_name)
                if shape is None:
                    errors.append({"reference": index, "shape": shape_name, "error": "shape not found"})
                    continue
            else:
                shape = next((item for item in iter_shapes(slide.shapes) if getattr(item, "has_table", False)), None)
                if shape is None:
                    errors.append({"reference": index, "error": "slide has no table"})
                    continue
            if not getattr(shape, "has_table", False):
                errors.append({"reference": index, "shape": shape.name, "error": "shape is not a table"})
                continue
            try:
                cell = shape.table.cell(row - 1, column - 1)
            except Exception:
                errors.append({"reference": index, "shape": shape.name, "error": "table row/column out of range"})
                continue
            text = cell.text
            shape_label = shape.name
        else:
            if shape_name is None:
                errors.append({"reference": index, "error": "shape is required for a text reference"})
                continue
            shape = _find_shape(slide, shape_name)
            if shape is None:
                errors.append({"reference": index, "shape": shape_name, "error": "shape not found"})
                continue
            if not getattr(shape, "has_text_frame", False):
                errors.append({"reference": index, "shape": shape_name, "error": "shape has no text frame"})
                continue
            text = shape.text_frame.text
            shape_label = shape.name
        matched_text = _match_text(text, workbook_value)
        comparisons.append(_comparison(slide_no, shape_label, row, column, text,
                                       ref.get("cell"), workbook_value, matched_text))
    return comparisons, errors


def _table_comparisons(prs: Any, labels: dict[str, list[tuple[str, Any]]]):
    comparisons: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        for shape in iter_shapes(slide.shapes):
            if not getattr(shape, "has_table", False):
                continue
            rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
            for r_index, row in enumerate(rows[1:], start=2):
                if len(row) < 2:
                    continue
                label = " ".join(row[0].split()).casefold()
                if not label:
                    continue
                candidates = labels.get(label, [])
                if not candidates:
                    unmatched.append({"slide": slide_no, "shape": shape.name, "row": r_index, "label": row[0]})
                    continue
                if len(candidates) > 1:
                    errors.append({
                        "slide": slide_no, "shape": shape.name, "row": r_index, "label": row[0],
                        "error": "ambiguous workbook label", "cells": [item[0] for item in candidates],
                    })
                    continue
                cell_ref, workbook_value = candidates[0]
                text = row[1]
                matched_text = _match_text(text, workbook_value)
                comparisons.append(_comparison(slide_no, shape.name, r_index, 2, text,
                                               cell_ref, workbook_value, matched_text))
    return comparisons, errors, unmatched


def check_consistency(
    deck_path: str | Path,
    source_path: str | Path,
    references: Any = None,
) -> tuple[str, str, dict[str, Any]]:
    """Compare deck numbers with a source workbook; returns (status, reason, evidence)."""
    from pptx import Presentation

    deck = resolve_local_path(str(deck_path))
    source = resolve_local_path(str(source_path))
    if not deck.is_file():
        raise ToolError(f"file not found: {deck}")
    if deck.suffix.lower() != ".pptx":
        raise ToolError("consistency is defined for .pptx decks only")
    if source.suffix.lower() != ".xlsx":
        raise ToolError("source must be an .xlsx workbook")
    if not source.is_file():
        raise ToolError(f"source workbook not found: {source}")
    if references is not None and not isinstance(references, list):
        raise ToolError("references must be a list")
    try:
        prs = Presentation(str(deck))
    except Exception as exc:
        return "failed", f"cannot open deck: {type(exc).__name__}: {exc}", {
            "comparisons": [], "mismatches": [], "errors": [{"error": f"cannot open deck: {exc}"}],
            "unmatched": [], "matched": 0,
        }
    try:
        cells, labels = _load_source(source)
    except ToolError as exc:
        return "failed", str(exc), {
            "comparisons": [], "mismatches": [], "errors": [{"error": str(exc)}],
            "unmatched": [], "matched": 0,
        }
    errors: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    if references is not None:
        if not references:
            errors.append({"error": "references is empty"})
        comparisons, ref_errors = _explicit_comparisons(prs, cells, references)
        errors.extend(ref_errors)
    else:
        comparisons, table_errors, unmatched = _table_comparisons(prs, labels)
        errors.extend(table_errors)
    mismatches = [item for item in comparisons if not item["match"]]
    matched = sum(1 for item in comparisons if item["match"])
    if not comparisons and not errors:
        errors.append({"error": "no deck values matched workbook labels or references"})
    evidence = {
        "comparisons": comparisons, "mismatches": mismatches, "errors": errors,
        "unmatched": unmatched, "matched": matched, "compared": len(comparisons),
    }
    if errors or mismatches:
        reason = (f"{len(mismatches)} mismatch(es) and {len(errors)} error(s) "
                  f"across {len(comparisons)} comparison(s)")
        return "failed", reason, evidence
    return "passed", f"{matched} value(s) matched the source workbook across {len(comparisons)} comparison(s)", evidence
