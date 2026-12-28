"""MCP tool schemas and dispatch. Only stdlib imports at module load."""
from __future__ import annotations

import contextlib
import copy
import io
import json
import math
from typing import Any, Callable

from .errors import ToolError

_PATH = {"type": "string", "description": "Path to the local Office file."}
_STR = lambda desc: {"type": "string", "description": desc}
_BOOL = lambda desc: {"type": "boolean", "description": desc}
_STR_ARRAY = lambda desc: {"type": "array", "items": {"type": "string"}, "description": desc}


def _tool(
    name: str,
    title: str,
    description: str,
    properties: dict[str, Any],
    required: tuple[str, ...] = ("path",),
    readonly: bool = True,
) -> dict[str, Any]:
    annotations: dict[str, Any] = {"readOnlyHint": readonly, "openWorldHint": False}
    if not readonly:
        annotations.update({"destructiveHint": True, "idempotentHint": False})
    return {
        "name": name, "title": title, "description": description,
        "inputSchema": {"type": "object", "properties": properties, "required": list(required)},
        "annotations": annotations,
    }


_DOCX_BLOCK = {
    "type": "object",
    "properties": {
        "type": {"type": "string", "enum": ["heading", "paragraph", "bullets", "table", "page_break"]},
        "text": {"type": "string"}, "level": {"type": "integer", "minimum": 1, "maximum": 9},
        "style": {"type": "string"}, "items": {"type": "array", "items": {"type": "string"}},
        "rows": {"type": "array", "items": {"type": "array", "items": {"type": ["string", "number", "boolean", "null"]}}},
        "header": {"type": "boolean"},
    },
    "required": ["type"],
}
_PPTX_SLIDE = {
    "type": "object",
    "properties": {
        "title": {"type": "string"}, "bullets": {"type": "array", "items": {"type": "string"}},
        "table": {"type": ["object", "array"], "description": "Table {rows: [[...]], header?: bool} or rows array."},
        "notes": {"type": "string"},
    },
}

TOOL_SPECS: list[dict[str, Any]] = [
    _tool("docx_outline", "Word outline", "List paragraph previews (max 120 chars) and table dimensions without returning whole document text.", {"path": _PATH}),
    _tool("docx_find", "Find in Word", "Find paragraphs or table cells containing a term; returns only matches with full text.", {
        "path": _PATH, "term": _STR("Text to find."),
        "match_case": _BOOL("Case-sensitive search (default false)."),
        "limit": {"type": "integer", "minimum": 1, "maximum": 1000, "default": 50},
    }, ("path", "term")),
    _tool("docx_paragraph", "Word paragraph", "Read the full text and style of one body paragraph (0-based index).", {
        "path": _PATH, "index": {"type": "integer", "minimum": 0},
    }, ("path", "index")),
    _tool("docx_table", "Word table", "Extract one Word table as rows of strings (0-based index, default 0).", {
        "path": _PATH, "index": {"type": "integer", "minimum": 0, "default": 0},
    }),
    _tool("docx_create", "Create Word document", "Create a .docx from heading, paragraph, bullets, table and page_break blocks; returns a short receipt.", {
        "path": _PATH, "content": {"type": "array", "items": _DOCX_BLOCK},
        "title": {"type": "string"}, "author": {"type": "string"},
    }, ("path", "content"), readonly=False),
    _tool("docx_replace", "Replace in Word", "Replace a whole paragraph (index + text) or substring (find + replace, optionally scoped to index); fails when nothing matches. Returns a receipt.", {
        "path": _PATH, "index": {"type": "integer", "minimum": 0},
        "find": {"type": "string"}, "replace": {"type": "string"}, "text": {"type": "string"},
    }),
    _tool("xlsx_sheets", "Excel sheets", "List sheet names and used row/column counts without cell contents.", {"path": _PATH}),
    _tool("xlsx_range", "Excel range", "Read one rectangular range as a compact grid of values; optionally list formula cells in that range.", {
        "path": _PATH, "sheet": {"type": "string"}, "range": {"type": "string", "description": "A1 range; defaults to the used range."},
        "include_formulas": _BOOL("Include formula objects for formula cells in the range (default false)."),
    }, ("path", "sheet")),
    _tool("xlsx_find", "Find in Excel", "Find cells whose value or formula contains a term; returns only cell references and values.", {
        "path": _PATH, "term": _STR("Text to find."), "sheet": {"type": "string"},
        "match_case": _BOOL("Case-sensitive search (default false)."),
        "limit": {"type": "integer", "minimum": 1, "maximum": 5000, "default": 200},
    }, ("path", "term")),
    _tool("xlsx_formulas", "Excel formulas", "List every formula cell with sheet, cell reference, formula text and cached value; optional sheet filter.", {
        "path": _PATH, "sheet": {"type": "string"},
    }),
    _tool("xlsx_create", "Create Excel workbook", "Create a .xlsx from sheets and row grids; formulas are recalculated and cached when the optional formulas backend is available. Returns a receipt.", {
        "path": _PATH,
        "sheets": {"type": "array", "items": {"type": "object", "properties": {
            "name": {"type": "string"},
            "rows": {"type": "array", "items": {"type": "array", "items": {"description": "Scalar or {value|formula, cached?, format?}."}}},
        }, "required": ["name"]}},
        "properties": {"type": "object", "description": "Optional title, creator, subject, description, keywords."},
    }, ("path", "sheets"), readonly=False),
    _tool("xlsx_set_cells", "Set Excel cells", "Set values or formulas in one sheet. Formula dependencies are recalculated and cached when the formulas backend is available. Returns a receipt.", {
        "path": _PATH, "sheet": {"type": "string"},
        "cells": {"type": "array", "items": {"type": "object", "properties": {
            "cell": {"type": "string"}, "value": {}, "formula": {"type": "string"},
            "cached": {}, "format": {"type": "string"},
        }, "required": ["cell"]}},
    }, ("path", "sheet", "cells"), readonly=False),
    _tool("xlsx_rename_sheet", "Rename Excel sheet", "Rename a worksheet without changing its cells; returns a receipt.", {
        "path": _PATH, "old_name": {"type": "string"}, "new_name": {"type": "string"},
    }, ("path", "old_name", "new_name"), readonly=False),
    _tool("pptx_outline", "PowerPoint outline", "List compact slide metadata: title, shape count and table dimensions.", {"path": _PATH}),
    _tool("pptx_slide", "PowerPoint slide", "Read the text and tables of one slide (1-based index); optionally include notes.", {
        "path": _PATH, "index": {"type": "integer", "minimum": 1},
        "include_notes": _BOOL("Include speaker notes (default false)."),
    }, ("path", "index")),
    _tool("pptx_create", "Create PowerPoint deck", "Create a .pptx from slide specs (title, bullets, table, notes); returns a short receipt.", {
        "path": _PATH, "slides": {"type": "array", "items": _PPTX_SLIDE},
        "title": {"type": "string"}, "author": {"type": "string"},
    }, ("path", "slides"), readonly=False),
    _tool("pptx_add_slide", "Add PowerPoint slide", "Append one slide with optional title, bullets, table (rows/header) and notes; returns a receipt.", {
        "path": _PATH, "title": {"type": "string"}, "bullets": {"type": "array", "items": {"type": "string"}},
        "table": {"type": ["object", "array"], "description": "Table {rows: [[...]], header?: bool} or rows array."},
        "notes": {"type": "string"},
    }),
    _tool("office_verify", "Verify Office file", "Deterministically verify formulas, layout, deck/workbook consistency, integrity and artifact sha256. proven is fail-closed and includes hash-chained evidence.", {
        "path": _PATH, "source": {"type": "string", "description": "Optional source .xlsx workbook for deck consistency."},
        "references": {"type": "array", "items": {"type": "object", "properties": {
            "slide": {"type": "integer", "minimum": 1}, "shape": {"type": "string"},
            "row": {"type": "integer", "minimum": 1}, "column": {"type": "integer", "minimum": 1},
            "cell": {"type": "string", "description": "Workbook cell like Summary!B2."},
        }, "required": ["slide", "cell"]}},
        "expected_sha256": {"type": "string", "pattern": "^[0-9a-fA-F]{64}$", "description": "Hash recorded when the file was previously verified."},
    }),
]

_BY_NAME: dict[str, dict[str, Any]] = {spec["name"]: spec for spec in TOOL_SPECS}


def list_tools() -> list[dict[str, Any]]:
    return copy.deepcopy(TOOL_SPECS)


def has_tool(name: str) -> bool:
    return isinstance(name, str) and name in _BY_NAME


def _opt_bool(args: dict[str, Any], key: str, default: bool = False) -> bool:
    value = args.get(key, default)
    if value is None:
        return default
    if not isinstance(value, bool):
        raise ToolError(f"{key} must be a boolean")
    return value


def _opt_int(args: dict[str, Any], key: str, default: int) -> int:
    if key not in args or args[key] is None:
        return default
    value = args[key]
    if not isinstance(value, int) or isinstance(value, bool):
        raise ToolError(f"{key} must be an integer")
    return value


def _validate_args(name: str, args: dict[str, Any]) -> None:
    schema = _BY_NAME[name]["inputSchema"]
    allowed = set(schema["properties"])
    unknown = sorted(set(args) - allowed)
    if unknown:
        raise ToolError(f"unknown argument(s): {', '.join(unknown)}")
    missing = [key for key in schema.get("required", []) if key not in args or args[key] is None]
    if missing:
        raise ToolError(f"missing required argument(s): {', '.join(missing)}")


def _docx_outline(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import docx_outline
    return docx_outline(args["path"])


def _docx_find(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import docx_find
    return docx_find(args["path"], args["term"], match_case=_opt_bool(args, "match_case"), limit=_opt_int(args, "limit", 50))


def _docx_paragraph(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import docx_paragraph
    return docx_paragraph(args["path"], args.get("index"))


def _docx_table(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import docx_table
    return docx_table(args["path"], args.get("index", 0))


def _docx_create(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import write_docx
    return write_docx(args["path"], args["content"], title=args.get("title"), author=args.get("author"))


def _docx_replace(args: dict[str, Any]) -> dict[str, Any]:
    from .docx_ops import docx_replace
    return docx_replace(args["path"], index=args.get("index"), find=args.get("find"),
                        replace=args.get("replace"), text=args.get("text"))


def _xlsx_sheets(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import list_sheets
    return list_sheets(args["path"])


def _xlsx_range(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import read_range
    return read_range(args["path"], args["sheet"], cell_range=args.get("range"),
                      include_formulas=_opt_bool(args, "include_formulas"))


def _xlsx_find(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import find_cells
    return find_cells(args["path"], args["term"], sheet=args.get("sheet"),
                      match_case=_opt_bool(args, "match_case"), limit=_opt_int(args, "limit", 200))


def _xlsx_formulas(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import list_formulas
    return list_formulas(args["path"], sheet=args.get("sheet"))


def _xlsx_create(args: dict[str, Any]) -> dict[str, Any]:
    from .ooxml import sha256_file
    from .xlsx_ops import write_workbook
    result = write_workbook(args["path"], args["sheets"], properties=args.get("properties"))
    return {
        "ok": True, "path": result["path"], "sheets": result["sheets"],
        "rows": result["rows_written"], "formula_cells": result["formula_cells"],
        "cached_values_written": result["cached_values_written"],
        "uncached": result["uncached_formula_cells"], "sha256": sha256_file(__import__("pathlib").Path(result["path"])),
    }


def _xlsx_set_cells(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import set_cells
    return set_cells(args["path"], args["sheet"], args["cells"])


def _xlsx_rename_sheet(args: dict[str, Any]) -> dict[str, Any]:
    from .xlsx_ops import rename_sheet
    return rename_sheet(args["path"], args["old_name"], args["new_name"])


def _pptx_outline(args: dict[str, Any]) -> dict[str, Any]:
    from .pptx_ops import pptx_outline
    return pptx_outline(args["path"])


def _pptx_slide(args: dict[str, Any]) -> dict[str, Any]:
    from .pptx_ops import pptx_slide
    return pptx_slide(args["path"], args.get("index"), include_notes=_opt_bool(args, "include_notes"))


def _pptx_create(args: dict[str, Any]) -> dict[str, Any]:
    from .pptx_ops import write_presentation
    return write_presentation(args["path"], args["slides"], title=args.get("title"), author=args.get("author"))


def _pptx_add_slide(args: dict[str, Any]) -> dict[str, Any]:
    from .pptx_ops import pptx_add_slide
    spec = {key: args[key] for key in ("title", "bullets", "table", "notes") if key in args}
    return pptx_add_slide(args["path"], spec)


def _office_verify(args: dict[str, Any]) -> dict[str, Any]:
    from .verify import verify_office
    return verify_office(args["path"], source=args.get("source"), references=args.get("references"),
                         expected_sha256=args.get("expected_sha256"))


_HANDLERS: dict[str, Callable[[dict[str, Any]], dict[str, Any]]] = {
    "docx_outline": _docx_outline, "docx_find": _docx_find, "docx_paragraph": _docx_paragraph,
    "docx_table": _docx_table, "docx_create": _docx_create, "docx_replace": _docx_replace,
    "xlsx_sheets": _xlsx_sheets, "xlsx_range": _xlsx_range, "xlsx_find": _xlsx_find,
    "xlsx_formulas": _xlsx_formulas, "xlsx_create": _xlsx_create, "xlsx_set_cells": _xlsx_set_cells,
    "xlsx_rename_sheet": _xlsx_rename_sheet,
    "pptx_outline": _pptx_outline, "pptx_slide": _pptx_slide, "pptx_create": _pptx_create,
    "pptx_add_slide": _pptx_add_slide, "office_verify": _office_verify,
}


def _jsonable(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, bool)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if isinstance(value, dict):
        return {str(key): _jsonable(item) for key, item in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [_jsonable(item) for item in value]
    if hasattr(value, "isoformat"):
        try:
            return value.isoformat()
        except Exception:
            pass
    return str(value)


def _error_result(message: str) -> dict[str, Any]:
    return {"content": [{"type": "text", "text": message or "tool error"}], "isError": True}


def call_tool(name: str, args: dict[str, Any]) -> dict[str, Any]:
    """Run one tool; failures are MCP results with isError=true, never exceptions."""
    if name not in _HANDLERS:
        raise KeyError(name)
    try:
        if not isinstance(args, dict):
            raise ToolError("arguments must be an object")
        _validate_args(name, args)
        with contextlib.redirect_stdout(io.StringIO()):
            payload = _jsonable(_HANDLERS[name](args))
        if not isinstance(payload, dict):
            raise ToolError("tool handler returned a non-object payload")
        text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
        return {"content": [{"type": "text", "text": text}], "structuredContent": payload, "isError": False}
    except ToolError as exc:
        return _error_result(str(exc))
    except Exception as exc:
        return _error_result(f"{type(exc).__name__}: {exc}")
