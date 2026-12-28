"""OOXML package integrity: opens, well-formed parts, external links, macros and secrets."""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

from .errors import ToolError
from .fsutil import resolve_local_path
from .ooxml import content_types_map, detect_kind

_SECRET_PATTERNS = [
    ("private_key", re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH |DSA )?PRIVATE KEY-----")),
    ("aws_access_key", re.compile(r"\b(?:AKIA|ASIA)[0-9A-Z]{16}\b")),
    ("github_token", re.compile(r"\b(?:gh[pousr]_[A-Za-z0-9]{36,}|github_pat_[A-Za-z0-9_]{20,})\b")),
    ("api_secret_key", re.compile(r"\bsk-[A-Za-z0-9_-]{20,}\b")),
    ("slack_token", re.compile(r"\bxox[baprs]-[A-Za-z0-9-]{10,}\b")),
    ("google_api_key", re.compile(r"\bAIza[0-9A-Za-z_-]{35}\b")),
]
_SENSITIVE_PROPERTY = re.compile(r"password|passwd|secret|api[_-]?key|token|private[_-]?key|credential", re.I)
_REQUIRED = {
    "docx": ("[Content_Types].xml", "_rels/.rels", "word/document.xml"),
    "xlsx": ("[Content_Types].xml", "_rels/.rels", "xl/workbook.xml"),
    "pptx": ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml"),
}


def _local(tag: Any) -> str:
    return str(tag).rsplit("}", 1)[-1]


def _is_secret_part(name: str) -> bool:
    return name.lower().endswith((".xml", ".rels", ".txt"))


def _scan_secrets(zf: zipfile.ZipFile, names: list[str]) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    for name in names:
        lower = name.lower()
        if not _is_secret_part(name):
            continue
        try:
            raw = zf.read(name)
        except Exception:
            continue
        if len(raw) > 8 * 1024 * 1024:
            continue
        text = raw.decode("utf-8", "ignore")
        for kind, pattern in _SECRET_PATTERNS:
            if pattern.search(text):
                findings.append({"part": name, "kind": kind})
        if lower == "docprops/custom.xml":
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                root = None
            if root is not None:
                for prop in root.iter():
                    if _local(prop.tag) != "property":
                        continue
                    prop_name = prop.attrib.get("name", "")
                    has_value = any((child.text or "").strip() for child in prop)
                    if has_value and _SENSITIVE_PROPERTY.search(prop_name):
                        findings.append({"part": name, "kind": "sensitive_custom_property", "property": prop_name})
    return findings


def _open_with_library(path: Path, kind: str) -> None:
    if kind == "docx":
        from docx import Document

        Document(str(path))
    elif kind == "xlsx":
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True)
        wb.close()
    elif kind == "pptx":
        from pptx import Presentation

        Presentation(str(path))
    else:
        raise ToolError(f"unsupported kind: {kind}")


def check_integrity(path: str | Path, kind: str | None = None) -> tuple[str, str, dict[str, Any]]:
    """Validate OOXML package integrity. Returns (status, reason, evidence)."""
    target = resolve_local_path(str(path))
    if not target.is_file():
        raise ToolError(f"file not found: {target}")
    actual_kind = detect_kind(target)
    if kind is not None and kind != actual_kind:
        raise ToolError(f"integrity kind {kind!r} does not match file kind {actual_kind!r}")
    kind = actual_kind
    required = list(_REQUIRED[kind])
    evidence: dict[str, Any] = {
        "applicable": True, "opens": False, "zip_entries": 0, "xml_parts_parsed": 0,
        "required_parts": required, "missing_parts": [], "parse_errors": [], "crc_error": None,
        "open_error": None, "external_links": [], "macros": [], "secrets": [],
    }
    try:
        zf = zipfile.ZipFile(target, "r")
    except Exception as exc:
        evidence["open_error"] = f"{type(exc).__name__}: {exc}"
        return "failed", f"not a readable OOXML package: {evidence['open_error']}", evidence
    try:
        with zf:
            bad = zf.testzip()
            if bad is not None:
                evidence["crc_error"] = bad
            names = zf.namelist()
            evidence["zip_entries"] = len(names)
            name_set = set(names)
            evidence["missing_parts"] = [part for part in required if part not in name_set]

            parsed_roots: dict[str, ET.Element] = {}
            for name in names:
                if name.lower().endswith((".xml", ".rels")):
                    try:
                        parsed_roots[name] = ET.fromstring(zf.read(name))
                    except ET.ParseError as exc:
                        evidence["parse_errors"].append({"part": name, "error": str(exc)})
                    except Exception as exc:
                        evidence["parse_errors"].append({"part": name, "error": f"{type(exc).__name__}: {exc}"})
            evidence["xml_parts_parsed"] = len(parsed_roots)

            overrides: dict[str, str] = {}
            defaults: dict[str, str] = {}
            try:
                overrides, defaults = content_types_map(zf)
            except Exception as exc:
                evidence["parse_errors"].append({"part": "[Content_Types].xml", "error": f"{type(exc).__name__}: {exc}"})

            for name, root in parsed_roots.items():
                if name.lower().endswith(".rels"):
                    for rel in root.iter():
                        if _local(rel.tag) != "Relationship":
                            continue
                        rel_type = rel.get("Type") or ""
                        if (rel.get("TargetMode") or "").lower() == "external":
                            evidence["external_links"].append({
                                "part": name, "target": rel.get("Target") or "", "type": rel_type,
                            })
                        lowered_type = rel_type.lower()
                        if "vba" in lowered_type or "macro" in lowered_type:
                            evidence["macros"].append({"part": name, "kind": "macro_relationship", "type": rel_type})
                lowered = name.lower()
                if lowered.startswith("xl/externallinks/"):
                    evidence["external_links"].append({"part": name, "kind": "external_link_part"})
                if lowered == "xl/workbook.xml":
                    refs = next((el for el in root.iter() if _local(el.tag) == "externalReferences"), None)
                    if refs is not None and len(list(refs)):
                        evidence["external_links"].append({"part": name, "kind": "external_references", "count": len(list(refs))})
            for name in names:
                lowered = name.lower()
                if "vbaproject.bin" in lowered or "/vba/" in lowered or lowered.endswith(".vba"):
                    evidence["macros"].append({"part": name, "kind": "macro_part"})
            for part, ctype in list(overrides.items()) + [(f"*.{ext}", item) for ext, item in defaults.items()]:
                lowered_type = (ctype or "").lower()
                if "macro" in lowered_type or "vba" in lowered_type:
                    evidence["macros"].append({"part": part, "kind": "macro_content_type", "content_type": ctype})

            evidence["secrets"] = _scan_secrets(zf, names)
    except Exception as exc:
        evidence["open_error"] = f"{type(exc).__name__}: {exc}"
        return "failed", f"cannot read OOXML package: {evidence['open_error']}", evidence

    try:
        _open_with_library(target, kind)
        evidence["opens"] = True
    except Exception as exc:
        evidence["open_error"] = f"{type(exc).__name__}: {exc}"

    problems: list[str] = []
    if evidence["open_error"]:
        problems.append("open_error")
    if evidence["crc_error"]:
        problems.append("crc_error")
    if evidence["missing_parts"]:
        problems.append("missing_parts")
    if evidence["parse_errors"]:
        problems.append("parse_errors")
    if evidence["external_links"]:
        problems.append("external_links")
    if evidence["macros"]:
        problems.append("macros")
    if evidence["secrets"]:
        problems.append("secrets")
    if problems:
        return "failed", f"integrity issues: {', '.join(problems)}", evidence
    return ("passed",
            f"package opens; {evidence['xml_parts_parsed']} XML part(s) parsed; no external links, macros or embedded secrets",
            evidence)
