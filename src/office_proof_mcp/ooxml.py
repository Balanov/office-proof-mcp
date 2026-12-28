"""OOXML package helpers shared by spreadsheet, layout and integrity checks."""
from __future__ import annotations

import datetime as _dt
import hashlib
import os
import posixpath
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from .errors import ToolError

NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_ODR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

KIND_BY_SUFFIX = {".docx": "docx", ".xlsx": "xlsx", ".pptx": "pptx"}


def detect_kind(path: Path) -> str:
    """Return docx/xlsx/pptx from the suffix, or raise a tool error."""
    kind = KIND_BY_SUFFIX.get(path.suffix.lower())
    if kind is None:
        raise ToolError(f"unsupported file type {path.suffix or '(none)'!r}; expected .docx, .xlsx or .pptx")
    return kind


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def parse_xml(data: bytes) -> ET.Element:
    return ET.fromstring(data)


def sheet_part_map(zf: zipfile.ZipFile) -> dict[str, str]:
    """Map worksheet names to archive part names using workbook.xml and its rels."""
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    targets = {rel.get("Id"): rel.get("Target") for rel in rels.findall(_q(NS_REL_PKG, "Relationship"))}
    out: dict[str, str] = {}
    for sheet in workbook.iter(_q(NS_S, "sheet")):
        rid = sheet.get(_q(NS_ODR, "id"))
        target = targets.get(rid)
        if not target:
            continue
        if target.startswith("/"):
            part = target.lstrip("/")
        else:
            part = posixpath.normpath(posixpath.join("xl", target))
        out[sheet.get("name", "")] = part
    return out


def content_types_map(zf: zipfile.ZipFile) -> tuple[dict[str, str], dict[str, str]]:
    """Return (overrides by part name, defaults by extension) from [Content_Types].xml."""
    root = ET.fromstring(zf.read("[Content_Types].xml"))
    overrides: dict[str, str] = {}
    defaults: dict[str, str] = {}
    for element in root:
        local = element.tag.rsplit("}", 1)[-1]
        if local == "Override":
            overrides[(element.get("PartName") or "").lstrip("/")] = element.get("ContentType") or ""
        elif local == "Default":
            defaults[(element.get("Extension") or "").lower()] = element.get("ContentType") or ""
    return overrides, defaults


def _set_formula_cache(cell: ET.Element, value: Any) -> None:
    for old in cell.findall(_q(NS_S, "v")):
        cell.remove(old)
    v = ET.SubElement(cell, _q(NS_S, "v"))
    if value is None:
        cell.attrib.pop("t", None)
        return
    if isinstance(value, bool):
        cell.set("t", "b")
        v.text = "1" if value else "0"
    elif isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        from openpyxl.utils.datetime import to_excel

        cell.attrib.pop("t", None)
        v.text = repr(float(to_excel(value)))
    elif isinstance(value, (int, float)):
        cell.attrib.pop("t", None)
        v.text = repr(value)
    else:
        text = str(value)
        cell.set("t", "e" if text.startswith("#") else "str")
        v.text = text


def inject_cached_values(path: Path, caches_by_sheet: dict[str, dict[str, Any]]) -> int:
    """Patch cached <v> values into formula cells of an existing .xlsx file in place."""
    ET.register_namespace("", NS_S)
    with zipfile.ZipFile(path, "r") as zf:
        part_map = sheet_part_map(zf)
        entries = [(info, zf.read(info.filename)) for info in zf.infolist()]

    wanted: dict[str, dict[str, Any]] = {}
    for sheet, cells in caches_by_sheet.items():
        part = part_map.get(sheet)
        if part and cells:
            wanted[part] = cells

    written = 0
    rewritten: list[tuple[zipfile.ZipInfo, bytes]] = []
    for info, data in entries:
        cells = wanted.get(info.filename)
        if cells:
            root = ET.fromstring(data)
            for cell in root.iter(_q(NS_S, "c")):
                ref = cell.get("r")
                if ref in cells and cell.find(_q(NS_S, "f")) is not None:
                    _set_formula_cache(cell, cells[ref])
                    written += 1
            data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        rewritten.append((info, data))

    if written == 0:
        return 0

    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".xlsx", dir=str(path.parent))
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
            for info, data in rewritten:
                out.writestr(info, data)
        os.replace(tmp, path)
    except Exception:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise
    return written
