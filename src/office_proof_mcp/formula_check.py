"""Formula recomputation check backed by the optional 'formulas' package."""
from __future__ import annotations

import contextlib
import datetime as _dt
import io
import math
from numbers import Real
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


def _extract_ranges_value(raw: Any) -> Any:
    value = raw
    for _ in range(8):
        if isinstance(value, (str, bytes, int, float, bool, list, tuple, dict, type(None))):
            break
        if hasattr(value, "value"):
            nxt = value.value
            if nxt is value:
                break
            value = nxt
            continue
        break
    if hasattr(value, "ravel"):
        arr = value.ravel()
        if getattr(arr, "size", 0) == 1:
            value = arr[0]
        elif getattr(arr, "size", 0) == 0:
            return None
    if isinstance(value, (list, tuple)) and len(value) == 1:
        value = value[0]
    if hasattr(value, "item"):
        try:
            value = value.item()
        except (ValueError, TypeError):
            pass
    return value


def _compute_with_formulas(path: Path) -> dict[tuple[str, str], Any]:
    import formulas

    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        model = formulas.ExcelModel().loads(str(path)).finish()
        solution = model.calculate()
    out: dict[tuple[str, str], Any] = {}
    for key, raw in solution.items():
        text = str(key)
        if "!" not in text:
            continue
        head, cell = text.rsplit("!", 1)
        cell = cell.replace("$", "").strip().upper()
        if not cell or ":" in cell:
            continue
        sheet = head.split("]", 1)[1] if "]" in head else head
        sheet = sheet.strip("'").upper()
        out[(sheet, cell)] = _extract_ranges_value(raw)
    return out


def _load_compute():
    try:
        import formulas  # noqa: F401
    except Exception:
        return None
    return _compute_with_formulas


def try_compute_workbook_values(path: Path) -> dict[tuple[str, str], Any] | None:
    """Return recomputed (SHEET_UPPER, CELL_UPPER) -> value, or None when unavailable."""
    compute = _load_compute()
    if compute is None:
        return None
    try:
        return compute(path)
    except Exception:
        return None


def formula_cells_from_workbook(path: Path) -> list[dict[str, Any]]:
    wb_f = load_workbook(path, data_only=False)
    try:
        wb_v = load_workbook(path, data_only=True)
    except Exception:
        wb_f.close()
        raise
    cells: list[dict[str, Any]] = []
    try:
        for ws in wb_f.worksheets:
            ws_v = wb_v[ws.title]
            for row in ws.iter_rows():
                for cell in row:
                    raw = cell.value
                    if cell.data_type == "f" or (isinstance(raw, str) and raw.startswith("=")):
                        formula = raw if isinstance(raw, str) else str(raw)
                        cells.append({
                            "sheet": ws.title,
                            "cell": cell.coordinate,
                            "formula": formula,
                            "cached": ws_v[cell.coordinate].value,
                        })
    finally:
        wb_f.close()
        wb_v.close()
    return cells


def values_equal(cached: Any, recomputed: Any) -> bool:
    if isinstance(cached, bool) or isinstance(recomputed, bool):
        return isinstance(cached, bool) and isinstance(recomputed, bool) and cached is recomputed
    if cached is None or recomputed is None:
        return cached is None and recomputed is None
    if isinstance(cached, Real) and isinstance(recomputed, Real):
        try:
            return math.isclose(float(cached), float(recomputed), rel_tol=1e-6, abs_tol=1e-9)
        except (TypeError, ValueError, OverflowError):
            return False
    if isinstance(cached, (_dt.datetime, _dt.date, _dt.time)):
        return str(cached) == str(recomputed)
    if isinstance(cached, str) and isinstance(recomputed, str):
        return cached == recomputed
    try:
        return bool(cached == recomputed)
    except Exception:
        return False


def check_formulas(path: Path) -> tuple[str, str, dict[str, Any]]:
    evidence: dict[str, Any] = {
        "backend": None,
        "formula_cells": 0,
        "checked": 0,
        "mismatches": [],
        "missing_cache": [],
        "errors": [],
    }
    try:
        cells = formula_cells_from_workbook(path)
    except Exception as exc:
        evidence["errors"].append({"error": f"{type(exc).__name__}: {exc}"})
        return "failed", f"could not read formula cells: {type(exc).__name__}: {exc}", evidence

    evidence["formula_cells"] = len(cells)
    if not cells:
        evidence["backend"] = "not-required"
        return "passed", "workbook contains no formula cells", evidence

    compute = _load_compute()
    if compute is None:
        evidence["backend_error"] = "formulas (or pycel) is not installed"
        return (
            "skipped",
            "formula backend unavailable: install the optional 'formulas' package; cached values were not recomputed",
            evidence,
        )

    evidence["backend"] = "formulas"
    try:
        computed = compute(path)
    except Exception as exc:
        evidence["errors"].append({"error": f"{type(exc).__name__}: {exc}"})
        return "failed", f"formula recomputation failed: {type(exc).__name__}: {exc}", evidence

    sentinel = object()
    for cell in cells:
        key = (cell["sheet"].upper(), cell["cell"].upper())
        recomputed = computed.get(key, sentinel)
        if recomputed is sentinel:
            evidence["errors"].append({
                "sheet": cell["sheet"], "cell": cell["cell"], "formula": cell["formula"],
                "error": "no recomputed value",
            })
            continue
        if cell["cached"] is None:
            evidence["missing_cache"].append({
                "sheet": cell["sheet"], "cell": cell["cell"], "formula": cell["formula"],
                "recomputed": recomputed,
            })
            continue
        evidence["checked"] += 1
        if not values_equal(cell["cached"], recomputed):
            evidence["mismatches"].append({
                "sheet": cell["sheet"], "cell": cell["cell"], "formula": cell["formula"],
                "cached": cell["cached"], "recomputed": recomputed,
            })

    bad = evidence["mismatches"] or evidence["missing_cache"] or evidence["errors"]
    if bad:
        reason = (
            f"{len(evidence['mismatches'])} value mismatch(es), "
            f"{len(evidence['missing_cache'])} missing cached value(s), "
            f"{len(evidence['errors'])} recomputation error(s) across {len(cells)} formula cell(s)"
        )
        return "failed", reason, evidence
    return "passed", f"{evidence['checked']} formula cell(s) recomputed and matched cached values", evidence
