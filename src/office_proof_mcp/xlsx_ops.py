"""Spreadsheet read/write/edit operations with cached formula values."""
from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

from .errors import ToolError
from .formula_check import try_compute_workbook_values
from .fsutil import atomic_save, resolve_local_path
from .ooxml import inject_cached_values, sha256_file

_SCALARS = (str, int, float, bool, type(None))
_CELL_RE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*$")


def _as_xlsx(path: Path, must_exist: bool) -> Path:
    if path.suffix.lower() != ".xlsx":
        raise ToolError("expected a .xlsx file (macro-enabled workbooks are not supported)")
    if must_exist and not path.is_file():
        raise ToolError(f"file not found: {path}")
    return path


def _load_wb(path: Path, data_only: bool):
    try:
        return load_workbook(path, data_only=data_only)
    except Exception as exc:
        raise ToolError(f"cannot open workbook: {type(exc).__name__}: {exc}") from exc


def _validate_scalar(value: Any, label: str) -> Any:
    if not isinstance(value, _SCALARS):
        raise ToolError(f"{label} must be a string, number, boolean or null")
    if isinstance(value, float) and not math.isfinite(value):
        raise ToolError(f"{label} must be finite")
    return value


def _parse_cell_spec(spec: Any, where: str) -> dict[str, Any]:
    if isinstance(spec, dict):
        allowed = {"value", "formula", "cached", "format"}
        unknown = set(spec) - allowed
        if unknown:
            raise ToolError(f"{where}: unknown cell keys {sorted(unknown)}")
        if ("value" in spec) == ("formula" in spec):
            raise ToolError(f"{where}: cell object needs exactly one of value or formula")
        fmt = spec.get("format")
        if fmt is not None:
            if not isinstance(fmt, str) or not fmt:
                raise ToolError(f"{where}: format must be a non-empty string")
        if "formula" in spec:
            formula = spec["formula"]
            if not isinstance(formula, str) or not formula.startswith("=") or len(formula) < 2:
                raise ToolError(f"{where}: formula must be a string starting with '='")
            has_cached = "cached" in spec
            cached = _validate_scalar(spec.get("cached"), f"{where}.cached") if has_cached else None
            return {"formula": formula, "has_cached": has_cached, "cached": cached, "format": fmt}
        return {
            "value": _validate_scalar(spec["value"], f"{where}.value"),
            "format": fmt, "has_cached": False, "cached": None,
        }
    if isinstance(spec, str) and spec.startswith("="):
        if len(spec) < 2:
            raise ToolError(f"{where}: formula must not be empty")
        return {"formula": spec, "has_cached": False, "cached": None, "format": None}
    return {"value": _validate_scalar(spec, where), "format": None, "has_cached": False, "cached": None}


def _put_cell(cell: Any, spec: Any, where: str, explicit: dict[str, dict[str, Any]]) -> bool:
    parsed = _parse_cell_spec(spec, where)
    if parsed.get("formula") is not None:
        cell.value = parsed["formula"]
        if parsed["has_cached"]:
            explicit[cell.coordinate] = {"has": True, "value": parsed["cached"]}
        is_formula = True
    else:
        cell.value = parsed["value"]
        is_formula = False
    if parsed["format"]:
        cell.number_format = parsed["format"]
    return is_formula


def _apply_rows(ws: Any, rows: Any, start_row: int, explicit: dict[str, dict[str, Any]]) -> tuple[int, int, int]:
    if not isinstance(rows, list):
        raise ToolError("rows must be a list of row lists")
    row_count = 0
    for r_offset, row in enumerate(rows):
        if not isinstance(row, list):
            raise ToolError(f"row {start_row + r_offset} must be a list")
        for c_index, spec in enumerate(row, start=1):
            coord = f"{get_column_letter(c_index)}{start_row + r_offset}"
            _put_cell(ws.cell(row=start_row + r_offset, column=c_index), spec, f"{ws.title}!{coord}", explicit)
        row_count += 1
    return row_count, 0, start_row + len(rows)


def _formula_cells(wb: Workbook):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                raw = cell.value
                if cell.data_type == "f" or (isinstance(raw, str) and raw.startswith("=")):
                    yield ws.title, cell.coordinate, raw if isinstance(raw, str) else str(raw)


def _finalize_caches(
    tmp: Path,
    wb: Workbook,
    explicit: dict[str, dict[str, dict[str, Any]]],
    old_caches: dict[str, dict[str, Any]] | None = None,
    old_formulas: dict[tuple[str, str], str] | None = None,
) -> tuple[dict[str, dict[str, Any]], list[str], int]:
    computed = try_compute_workbook_values(tmp)
    caches: dict[str, dict[str, Any]] = {}
    uncached: list[str] = []
    total = 0
    for sheet, coord, formula in _formula_cells(wb):
        total += 1
        override = explicit.get(sheet, {}).get(coord)
        key = (sheet.upper(), coord.upper())
        if override and override.get("has"):
            value = override["value"]
        elif computed is not None and computed.get(key) is not None:
            value = computed[key]
        elif (
            computed is None
            and old_caches is not None
            and coord in old_caches.get(sheet, {})
            and old_formulas is not None
            and old_formulas.get((sheet, coord)) == formula
        ):
            value = old_caches[sheet][coord]
        else:
            uncached.append(f"{sheet}!{coord}")
            continue
        caches.setdefault(sheet, {})[coord] = value
    return caches, uncached, total


def write_workbook(path: str | Path, sheets: Any, properties: dict[str, Any] | None = None) -> dict[str, Any]:
    target = _as_xlsx(resolve_local_path(str(path)), False)
    if not isinstance(sheets, list) or not sheets:
        raise ToolError("sheets must be a non-empty list")
    wb = Workbook()
    default = wb.active
    explicit: dict[str, dict[str, dict[str, Any]]] = {}
    names: list[str] = []
    total_rows = 0
    for index, sheet in enumerate(sheets):
        if not isinstance(sheet, dict) or set(sheet) - {"name", "rows"}:
            raise ToolError("each sheet must be an object with name and optional rows")
        name = sheet.get("name")
        if not isinstance(name, str) or not name.strip():
            raise ToolError("each sheet needs a non-empty string name")
        if name in names:
            raise ToolError(f"duplicate sheet name: {name}")
        ws = default if index == 0 else wb.create_sheet()
        try:
            ws.title = name
        except Exception as exc:
            raise ToolError(f"invalid sheet name {name!r}: {exc}") from exc
        names.append(name)
        explicit[name] = {}
        try:
            rc, _, _ = _apply_rows(ws, sheet.get("rows", []), 1, explicit[name])
        except ToolError:
            raise
        except Exception as exc:
            raise ToolError(f"invalid cell in sheet {name!r}: {exc}") from exc
        total_rows += rc

    if properties is not None:
        if not isinstance(properties, dict):
            raise ToolError("properties must be an object")
        allowed = {"title", "creator", "subject", "description", "keywords"}
        unknown = set(properties) - allowed
        if unknown:
            raise ToolError(f"unknown properties: {sorted(unknown)}")
        for key, value in properties.items():
            if value is not None:
                if not isinstance(value, str):
                    raise ToolError(f"properties.{key} must be a string")
                setattr(wb.properties, key, value)

    result: dict[str, Any] = {
        "path": str(target), "format": "xlsx", "sheets": names, "rows_written": total_rows,
        "formula_cells": 0, "cached_values_written": 0, "uncached_formula_cells": [],
    }

    def save(tmp: Path) -> None:
        try:
            wb.save(str(tmp))
        except Exception as exc:
            raise ToolError(f"cannot write workbook: {exc}") from exc
        caches, uncached, total = _finalize_caches(tmp, wb, explicit)
        written = inject_cached_values(tmp, caches) if caches else 0
        result["formula_cells"] = total
        result["cached_values_written"] = written
        result["uncached_formula_cells"] = uncached

    atomic_save(target, save)
    return result


def _parse_range(cell_range: Any) -> tuple[int, int, int, int]:
    if not isinstance(cell_range, str) or not cell_range.strip():
        raise ToolError("range must be a non-empty A1 range string")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(cell_range.replace("$", ""))
    except Exception as exc:
        raise ToolError(f"invalid range {cell_range!r}: {exc}") from exc
    if None in (min_col, min_row, max_col, max_row):
        raise ToolError(f"invalid range {cell_range!r}")
    return int(min_col), int(min_row), int(max_col), int(max_row)


def read_workbook(path: str | Path, sheet: str | None = None, cell_range: str | None = None) -> dict[str, Any]:
    target = _as_xlsx(resolve_local_path(str(path)), True)
    wb_f = _load_wb(target, data_only=False)
    try:
        wb_v = _load_wb(target, data_only=True)
    except Exception:
        wb_f.close()
        raise
    try:
        names = wb_f.sheetnames
        if sheet is not None:
            if not isinstance(sheet, str) or sheet not in names:
                raise ToolError(f"unknown sheet {sheet!r}; available: {names}")
            selected = [sheet]
        else:
            selected = list(names)
        bounds = None
        if cell_range is not None:
            if sheet is None and len(names) != 1:
                raise ToolError("range requires sheet when the workbook has multiple sheets")
            bounds = _parse_range(cell_range)
        sheets_out = []
        for name in selected:
            ws = wb_f[name]
            ws_v = wb_v[name]
            if bounds is not None:
                min_col, min_row, max_col, max_row = bounds
                rows = ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col)
            else:
                rows = ws.iter_rows()
            cells = []
            for row in rows:
                for cell in row:
                    raw = cell.value
                    is_formula = cell.data_type == "f" or (isinstance(raw, str) and raw.startswith("="))
                    if raw is None and not is_formula:
                        continue
                    if is_formula:
                        formula = raw if isinstance(raw, str) else str(raw)
                        cached = ws_v[cell.coordinate].value
                        value = cached
                    else:
                        formula = None
                        cached = None
                        value = raw
                    cells.append({
                        "ref": cell.coordinate, "row": cell.row, "column": cell.column,
                        "value": value, "formula": formula, "cached": cached,
                        "number_format": cell.number_format, "data_type": cell.data_type,
                    })
            sheets_out.append({
                "name": ws.title, "max_row": ws.max_row, "max_column": ws.max_column, "cells": cells,
            })
        return {"path": str(target), "format": "xlsx", "sheet_names": names, "sheets": sheets_out}
    finally:
        wb_f.close()
        wb_v.close()


def _old_formula_state(wb: Workbook) -> tuple[dict[str, dict[str, Any]], dict[tuple[str, str], str]]:
    old_formulas: dict[tuple[str, str], str] = {}
    for sheet, coord, formula in _formula_cells(wb):
        old_formulas[(sheet, coord)] = formula
    wb_v = load_workbook(wb._office_proof_mcp_path, data_only=True) if hasattr(wb, "_office_proof_mcp_path") else None
    if wb_v is not None:
        wb_v.close()
    return {}, old_formulas


def edit_workbook(path: str | Path, operations: Any) -> dict[str, Any]:
    target = _as_xlsx(resolve_local_path(str(path)), True)
    if not isinstance(operations, list) or not operations:
        raise ToolError("operations must be a non-empty list")
    wb = _load_wb(target, data_only=False)
    wb_v = _load_wb(target, data_only=True)
    old_caches: dict[str, dict[str, Any]] = {}
    old_formulas: dict[tuple[str, str], str] = {}
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    raw = cell.value
                    if cell.data_type == "f" or (isinstance(raw, str) and raw.startswith("=")):
                        old_formulas[(ws.title, cell.coordinate)] = raw if isinstance(raw, str) else str(raw)
                        cached = wb_v[ws.title][cell.coordinate].value
                        if cached is not None:
                            old_caches.setdefault(ws.title, {})[cell.coordinate] = cached
    finally:
        wb_v.close()

    explicit: dict[str, dict[str, dict[str, Any]]] = {}

    def get_sheet(name: Any) -> Any:
        if not isinstance(name, str) or name not in wb.sheetnames:
            raise ToolError(f"unknown sheet {name!r}; available: {wb.sheetnames}")
        explicit.setdefault(name, {})
        return wb[name]

    for index, op in enumerate(operations):
        if not isinstance(op, dict) or not isinstance(op.get("op"), str):
            raise ToolError(f"operation {index} needs a string op")
        kind = op["op"]
        if kind == "set_cell":
            unknown = set(op) - {"op", "sheet", "cell", "value", "formula", "cached", "format"}
            if unknown:
                raise ToolError(f"set_cell: unknown keys {sorted(unknown)}")
            ws = get_sheet(op.get("sheet"))
            coord = op.get("cell")
            if not isinstance(coord, str):
                raise ToolError("set_cell needs a string cell like 'B2'")
            coord = coord.replace("$", "").strip().upper()
            if not _CELL_RE.match(coord):
                raise ToolError(f"invalid cell reference: {coord!r}")
            try:
                cell = ws[coord]
            except Exception as exc:
                raise ToolError(f"invalid cell reference: {coord!r}") from exc
            spec = {key: op[key] for key in ("value", "formula", "cached", "format") if key in op}
            _put_cell(cell, spec, f"{ws.title}!{coord}", explicit[ws.title])
        elif kind == "append_rows":
            unknown = set(op) - {"op", "sheet", "rows"}
            if unknown:
                raise ToolError(f"append_rows: unknown keys {sorted(unknown)}")
            ws = get_sheet(op.get("sheet"))
            rows = op.get("rows")
            if not isinstance(rows, list):
                raise ToolError("append_rows needs a rows list")
            start = 1 if ws.max_row == 1 and ws["A1"].value is None else ws.max_row + 1
            try:
                _apply_rows(ws, rows, start, explicit[ws.title])
            except ToolError:
                raise
            except Exception as exc:
                raise ToolError(f"invalid appended cell: {exc}") from exc
        elif kind == "add_sheet":
            unknown = set(op) - {"op", "name"}
            if unknown:
                raise ToolError(f"add_sheet: unknown keys {sorted(unknown)}")
            name = op.get("name")
            if not isinstance(name, str) or not name.strip():
                raise ToolError("add_sheet needs a non-empty string name")
            if name in wb.sheetnames:
                raise ToolError(f"sheet already exists: {name}")
            try:
                wb.create_sheet(title=name)
            except Exception as exc:
                raise ToolError(f"invalid sheet name {name!r}: {exc}") from exc
            explicit.setdefault(name, {})
        else:
            raise ToolError(f"unknown xlsx operation: {kind}")

    result: dict[str, Any] = {
        "path": str(target), "format": "xlsx", "operations_applied": len(operations),
        "sheet_names": list(wb.sheetnames), "formula_cells": 0,
        "cached_values_written": 0, "uncached_formula_cells": [],
    }

    def save(tmp: Path) -> None:
        try:
            wb.save(str(tmp))
        except Exception as exc:
            raise ToolError(f"cannot write workbook: {exc}") from exc
        caches, uncached, total = _finalize_caches(
            tmp, wb, explicit, old_caches=old_caches, old_formulas=old_formulas
        )
        written = inject_cached_values(tmp, caches) if caches else 0
        result["formula_cells"] = total
        result["cached_values_written"] = written
        result["uncached_formula_cells"] = uncached

    atomic_save(target, save)
    return result


def list_sheets(path: str | Path) -> dict[str, Any]:
    """Return sheet names and used dimensions without cell contents."""
    target = _as_xlsx(resolve_local_path(str(path)), True)
    wb = _load_wb(target, False)
    try:
        names = list(wb.sheetnames)
        sheets = [{"name": ws.title, "rows": ws.max_row, "cols": ws.max_column} for ws in wb.worksheets]
    finally:
        wb.close()
    return {"path": str(target), "names": names, "sheets": sheets}


def _json_scalar(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, bool)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if hasattr(value, "isoformat"):
        try:
            return value.isoformat()
        except Exception:
            pass
    return str(value)


def read_range(
    path: str | Path,
    sheet: str,
    cell_range: str | None = None,
    include_formulas: bool = False,
) -> dict[str, Any]:
    """Return a rectangular value grid for one range, or only that range's formulas."""
    target = _as_xlsx(resolve_local_path(str(path)), True)
    if not isinstance(sheet, str) or not sheet:
        raise ToolError("sheet must be a non-empty string")
    data = read_workbook(target, sheet=sheet, cell_range=cell_range)
    ws = data["sheets"][0]
    if cell_range is None:
        max_col = max(1, int(ws["max_column"] or 1))
        max_row = max(1, int(ws["max_row"] or 1))
        cell_range = f"A1:{get_column_letter(max_col)}{max_row}"
    min_col, min_row, max_col, max_row = _parse_range(cell_range)
    grid = [[None for _ in range(max_col - min_col + 1)] for _ in range(max_row - min_row + 1)]
    formulas: list[dict[str, Any]] = []
    for cell in ws["cells"]:
        row_index = cell["row"] - min_row
        col_index = cell["column"] - min_col
        if 0 <= row_index < len(grid) and 0 <= col_index < len(grid[0]):
            grid[row_index][col_index] = _json_scalar(cell["value"])
            if include_formulas and cell["formula"] is not None:
                formulas.append({"cell": cell["ref"], "formula": cell["formula"], "cached": _json_scalar(cell["cached"])})
    result: dict[str, Any] = {"sheet": ws["name"], "range": cell_range, "rows": grid}
    if include_formulas:
        result["formulas"] = formulas
    return result


def find_cells(
    path: str | Path,
    term: str,
    sheet: str | None = None,
    match_case: bool = False,
    limit: int = 200,
) -> dict[str, Any]:
    """Find cells whose value or formula contains term; return compact matches."""
    target = _as_xlsx(resolve_local_path(str(path)), True)
    if not isinstance(term, str) or not term:
        raise ToolError("term must be a non-empty string")
    if not isinstance(limit, int) or isinstance(limit, bool) or not 1 <= limit <= 5000:
        raise ToolError("limit must be an integer from 1 to 5000")
    wb_f = _load_wb(target, False)
    try:
        wb_v = _load_wb(target, True)
    except Exception:
        wb_f.close()
        raise
    try:
        names = list(wb_f.sheetnames)
        if sheet is not None:
            if not isinstance(sheet, str) or sheet not in names:
                raise ToolError(f"unknown sheet {sheet!r}; available: {names}")
            selected = [sheet]
        else:
            selected = names
        needle = term if match_case else term.casefold()
        matches: list[dict[str, Any]] = []
        truncated = False
        for name in selected:
            ws = wb_f[name]
            ws_v = wb_v[name]
            for row in ws.iter_rows():
                for cell in row:
                    raw = cell.value
                    if raw is None:
                        continue
                    is_formula = cell.data_type == "f" or (isinstance(raw, str) and raw.startswith("="))
                    cached = ws_v[cell.coordinate].value if is_formula else None
                    candidates = [raw]
                    if is_formula and cached is not None:
                        candidates.append(cached)
                    haystacks = [str(_json_scalar(item)) for item in candidates]
                    if not match_case:
                        haystacks = [text.casefold() for text in haystacks]
                    if not any(needle in text for text in haystacks):
                        continue
                    if len(matches) >= limit:
                        truncated = True
                        break
                    shown = cached if is_formula and cached is not None else raw
                    matches.append({"sheet": name, "cell": cell.coordinate, "value": _json_scalar(shown)})
                if truncated:
                    break
            if truncated:
                break
        return {"count": len(matches), "matches": matches, "truncated": truncated}
    finally:
        wb_f.close()
        wb_v.close()


def list_formulas(path: str | Path, sheet: str | None = None) -> dict[str, Any]:
    """Return every formula cell with its formula text and cached value."""
    from .formula_check import formula_cells_from_workbook

    target = _as_xlsx(resolve_local_path(str(path)), True)
    if sheet is not None:
        if not isinstance(sheet, str) or not sheet:
            raise ToolError("sheet must be a non-empty string")
        names = list_sheets(target)["names"]
        if sheet not in names:
            raise ToolError(f"unknown sheet {sheet!r}; available: {names}")
    try:
        cells = formula_cells_from_workbook(target)
    except ToolError:
        raise
    except Exception as exc:
        raise ToolError(f"cannot read formula cells: {type(exc).__name__}: {exc}") from exc
    if sheet is not None:
        cells = [cell for cell in cells if cell["sheet"] == sheet]
    for cell in cells:
        cell["cached"] = _json_scalar(cell["cached"])
    return {"count": len(cells), "formulas": cells}


def set_cells(path: str | Path, sheet: str, cells: Any) -> dict[str, Any]:
    """Set values or formulas in one sheet; receipt only, dependents recomputed."""
    if not isinstance(sheet, str) or not sheet:
        raise ToolError("sheet must be a non-empty string")
    if not isinstance(cells, list) or not cells:
        raise ToolError("cells must be a non-empty list")
    allowed = {"cell", "value", "formula", "cached", "format"}
    operations: list[dict[str, Any]] = []
    for index, item in enumerate(cells):
        if not isinstance(item, dict):
            raise ToolError(f"cells[{index}] must be an object")
        unknown = set(item) - allowed
        if unknown:
            raise ToolError(f"cells[{index}] has unknown keys {sorted(unknown)}")
        if not isinstance(item.get("cell"), str):
            raise ToolError(f"cells[{index}] needs a string cell reference")
        operations.append({"op": "set_cell", "sheet": sheet, **item})
    target = _as_xlsx(resolve_local_path(str(path)), True)
    result = edit_workbook(target, operations)
    return {
        "ok": True, "path": result["path"], "sheet": sheet, "updated": len(cells),
        "formula_cells": result["formula_cells"], "uncached": result["uncached_formula_cells"],
        "sha256": sha256_file(target),
    }


def rename_sheet(path: str | Path, old_name: str, new_name: str) -> dict[str, Any]:
    """Rename one worksheet and return a short receipt."""
    target = _as_xlsx(resolve_local_path(str(path)), True)
    if not isinstance(old_name, str) or not old_name:
        raise ToolError("old_name must be a non-empty string")
    if not isinstance(new_name, str) or not new_name.strip():
        raise ToolError("new_name must be a non-empty string")
    if len(new_name) > 31 or any(ch in new_name for ch in "[]:*?/\\"):
        raise ToolError("new_name must be 1-31 characters and contain none of [ ] : * ? / \\")
    wb = _load_wb(target, False)
    try:
        if old_name not in wb.sheetnames:
            raise ToolError(f"unknown sheet {old_name!r}; available: {wb.sheetnames}")
        if new_name != old_name:
            existing = {name.casefold() for name in wb.sheetnames if name != old_name}
            if new_name.casefold() in existing:
                raise ToolError(f"sheet already exists: {new_name}")
            try:
                wb[old_name].title = new_name
            except Exception as exc:
                raise ToolError(f"cannot rename sheet: {exc}") from exc
        sheets = list(wb.sheetnames)
        atomic_save(target, lambda tmp: wb.save(str(tmp)))
    finally:
        wb.close()
    return {"ok": True, "path": str(target), "from": old_name, "to": new_name,
            "sheets": sheets, "sha256": sha256_file(target)}
