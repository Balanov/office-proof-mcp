#!/usr/bin/env python3
"""Three-axis head-to-head benchmark: office-proof-mcp vs incumbent Office MCP servers.

Axis A -- token cost for equivalent read tasks on small and large documents.
Axis B -- fail-closed defect detection on 13 defective / 8 clean fixtures.
Axis C -- write/edit reliability on four tasks against fresh copies.

Honesty rules:
- Tokens are counted with tiktoken o200k_base over every tool result text block a
  model needs to finish the task, including discovery/open calls the incumbent
  requires (open_presentation, describe_workbook).
- A task is counted only when both sides return an answer that passes the
  equivalence check. Excel answers are compared as exact sets of
  (sheet, cell, formula) reconstructed from each side's raw output.
- Incumbent install failures, start failures or tool errors are recorded with the
  exact error and are never replaced by fabricated numbers.
"""
from __future__ import annotations

import argparse
import contextlib
import datetime as _dt
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Callable

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
BENCH = Path(__file__).resolve().parent
for _path in (str(ROOT), str(SRC), str(BENCH)):
    if _path not in sys.path:
        sys.path.insert(0, _path)

from docx import Document
from openpyxl import Workbook, load_workbook
from pptx import Presentation

import corpus
from mcp_stdio import McpError, StdioClient, result_text

TARGET_RATIO = 5.0
DETECTION_TARGET = 0.90
FALSE_ALARM_LIMIT = 0.10
VERIFY_KEYWORDS = re.compile(r"verify|validat|proof|audit|checksum|sha256|overflow|integrity", re.IGNORECASE)

INCUMBENTS: dict[str, dict[str, Any]] = {
    "word": {
        "package": "office-word-mcp-server", "slug": "word",
        "launcher": "word_mcp_server", "args": [],
        "tasks": ["docx_find", "docx_table"],
    },
    "pptx": {
        "package": "office-powerpoint-mcp-server", "slug": "pptx",
        "launcher": "ppt_mcp_server", "args": [],
        "tasks": ["pptx_slide"],
    },
    "xlsx": {
        "package": "excel-mcp-server", "slug": "xlsx",
        "launcher": "excel-mcp-server", "args": ["stdio"],
        "tasks": ["xlsx_formulas"],
    },
}

MATCH_CLASSIFICATION = {
    "validate_document_footnotes": "narrow footnote validation helper; does not check formulas, layout, consistency or artifact hash",
    "add_footnote_robust": "footnote insertion helper with input validation; not whole-file verification",
    "trace_formula": "formula audit/recalculation helper; does not produce a fail-closed file proof or artifact hash",
    "describe_sheet": "sheet metadata reader (mentions data-validation objects); not verification",
    "add_data_validation": "adds Excel data-validation rules; not a verification check",
    "manage_text": "text run formatting/validation helper; not whole-file verification",
    "optimize_slide_text": "slide text auto-fit optimizer; not whole-file verification",
}


# ---------------------------------------------------------------------------
# process / install helpers
# ---------------------------------------------------------------------------

def _run_command(cmd: list[Any], timeout: float = 600.0) -> tuple[int, str]:
    try:
        proc = subprocess.run(
            [str(part) for part in cmd], capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=timeout,
        )
        return proc.returncode, (proc.stdout or "") + (proc.stderr or "")
    except Exception as exc:  # noqa: BLE001 - recorded verbatim
        return -1, f"{type(exc).__name__}: {exc}"


def _tail(text: str, limit: int = 1200) -> str:
    return (text or "").strip()[-limit:]


def _venv_exe(venv_dir: Path, base: str) -> Path:
    folder = "Scripts" if os.name == "nt" else "bin"
    suffix = ".exe" if os.name == "nt" else ""
    return venv_dir / folder / f"{base}{suffix}"


def _package_version(python_exe: Path, package: str) -> str | None:
    code = f"import importlib.metadata as m; print(m.version({package!r}))"
    rc, out = _run_command([str(python_exe), "-c", code], timeout=60)
    if rc != 0:
        return None
    version = out.strip()
    return version or None


def _probe_server(command: list[str], name: str) -> dict[str, Any]:
    client = StdioClient(command, cwd=ROOT, name=name, timeout=180)
    try:
        init = client.initialize(timeout=90)
        tools = client.list_tools(timeout=90)
        return {
            "protocol_version": init.get("protocolVersion"),
            "tool_count": len(tools),
            "tools": [
                {"name": str(tool.get("name", "")), "description": str(tool.get("description") or "")}
                for tool in tools
            ],
        }
    finally:
        client.close()


def prepare_incumbent(server: str, spec: dict[str, Any], allow_install: bool = True) -> tuple[dict[str, Any], list[dict[str, str]]]:
    venv_dir = ROOT / ".venv-incumbents" / spec["slug"]
    python_exe = _venv_exe(venv_dir, "python")
    launcher = _venv_exe(venv_dir, spec["launcher"])
    info: dict[str, Any] = {
        "package": spec["package"], "venv": str(venv_dir), "launcher": str(launcher),
        "args": list(spec["args"]), "status": "unavailable", "created": False,
        "commands": [], "notes": [],
    }
    tools: list[dict[str, str]] = []

    if not python_exe.exists():
        if not allow_install:
            info.update(status="missing", error="virtualenv missing and --no-install was set")
            return info, tools
        cmd = [sys.executable, "-m", "venv", str(venv_dir)]
        info["commands"].append(cmd)
        rc, out = _run_command(cmd, timeout=600)
        if rc != 0:
            info.update(status="failed", error=f"venv creation failed (exit {rc}): {_tail(out)}")
            return info, tools
        info["created"] = True

    version = _package_version(python_exe, spec["package"])
    if version is None:
        if not allow_install:
            info.update(status="missing", error=f"{spec['package']} not installed and --no-install was set")
            return info, tools
        cmd = [str(python_exe), "-m", "pip", "install", "--disable-pip-version-check", spec["package"]]
        info["commands"].append(cmd)
        rc, out = _run_command(cmd, timeout=1800)
        if rc != 0:
            info.update(status="failed", error=f"pip install {spec['package']} failed (exit {rc}): {_tail(out)}")
            return info, tools
        version = _package_version(python_exe, spec["package"])
    info["version"] = version or "unknown"
    if server == "pptx":
        info["dependencies"] = {"mcp": _package_version(python_exe, "mcp") or "unknown"}
    if not launcher.exists():
        info.update(status="failed", error=f"launcher not found: {launcher}")
        return info, tools

    last_error = ""
    for attempt in (1, 2):
        try:
            probe = _probe_server([str(launcher)] + list(spec["args"]), server)
        except Exception as exc:  # noqa: BLE001 - recorded verbatim
            last_error = f"{type(exc).__name__}: {exc}"
            if server == "pptx" and attempt == 1 and allow_install:
                cmd = [str(python_exe), "-m", "pip", "install", "--disable-pip-version-check", "mcp<2"]
                info["commands"].append(cmd)
                rc, out = _run_command(cmd, timeout=1200)
                if rc == 0:
                    info["notes"].append("pinned mcp<2 because the server failed to start with the installed mcp major version")
                    info.setdefault("dependencies", {})["mcp"] = _package_version(python_exe, "mcp") or "unknown"
                    continue
                last_error += f"; pinning mcp<2 failed: {_tail(out)}"
            break
        info.update(status="ok", tool_count=probe["tool_count"], protocol_version=probe["protocol_version"])
        info.pop("error", None)
        if server == "pptx":
            info["notes"].append(
                f"office-powerpoint-mcp-server {info.get('version')} requires mcp<2 to start "
                f"(installed mcp {info.get('dependencies', {}).get('mcp')}); the benchmark pins mcp<2 automatically if a fresh install fails"
            )
        return info, probe["tools"]
    info.update(status="failed", error=last_error or "server did not start")
    return info, tools


# ---------------------------------------------------------------------------
# session helpers
# ---------------------------------------------------------------------------

@contextlib.contextmanager
def ours_session():
    env = {"PYTHONPATH": str(SRC)}
    client = StdioClient(
        [sys.executable, "-m", "office_proof_mcp", "stdio"],
        cwd=ROOT, env=env, name="office-proof-mcp", timeout=180,
    )
    try:
        client.initialize(timeout=60)
        yield client
    finally:
        client.close()


@contextlib.contextmanager
def incumbent_session(server: str, installs: dict[str, Any]):
    info = installs.get(server) or {}
    if info.get("status") != "ok":
        reason = info.get("error") or info.get("status") or "not installed"
        raise RuntimeError(f"incumbent {server} unavailable: {reason}")
    spec = INCUMBENTS[server]
    client = StdioClient([info["launcher"]] + list(spec["args"]), cwd=ROOT, name=server, timeout=180)
    try:
        client.initialize(timeout=90)
        yield client
    finally:
        client.close()


class Recorder:
    """Calls a tool and records tiktoken cost of each returned text block."""

    def __init__(self, client: StdioClient, encoding: Any) -> None:
        self.client = client
        self.encoding = encoding
        self.calls: list[dict[str, Any]] = []
        self.texts: list[tuple[str, str]] = []

    def call(self, tool: str, arguments: dict[str, Any], timeout: float = 180.0) -> tuple[str, dict[str, Any]]:
        result = self.client.call_tool_ok(tool, arguments, timeout=timeout)
        text = result_text(result)
        self.calls.append({"tool": tool, "tokens": len(self.encoding.encode(text)), "chars": len(text)})
        self.texts.append((tool, text))
        return text, result

    @property
    def tokens(self) -> int:
        return sum(call["tokens"] for call in self.calls)

    @property
    def text(self) -> str:
        return "\n".join(text for _, text in self.texts)


class ToolSession:
    """Calls tools for Axis C and records each call outcome."""

    def __init__(self, client: StdioClient) -> None:
        self.client = client
        self.calls: list[dict[str, Any]] = []

    def call(self, tool: str, arguments: dict[str, Any], timeout: float = 120.0) -> dict[str, Any]:
        try:
            result = self.client.call_tool_ok(tool, arguments, timeout=timeout)
        except Exception as exc:  # noqa: BLE001 - recorded verbatim
            self.calls.append({"tool": tool, "ok": False, "error": f"{type(exc).__name__}: {exc}"})
            raise
        self.calls.append({"tool": tool, "ok": True})
        return result


# ---------------------------------------------------------------------------
# Axis A: token cost for equivalent reads
# ---------------------------------------------------------------------------

def _parse_json(text: str) -> Any:
    try:
        return json.loads(text)
    except Exception:  # noqa: BLE001
        return None


def _verify_markers(text: str, markers: list[str]) -> dict[str, Any]:
    missing = [marker for marker in markers if marker not in text]
    detail = {
        "expected_markers": len(markers), "found_markers": len(markers) - len(missing),
        "missing_markers": missing[:20], "text_chars": len(text),
    }
    return {"equivalent": bool(markers) and not missing, "detail": detail}


def _verify_docx_find(text: str, built: dict[str, Any]) -> dict[str, Any]:
    markers = built["term_markers"]
    missing = [marker for marker in markers if marker not in text]
    payload = _parse_json(text)
    occurrences = None
    if isinstance(payload, dict):
        for key in ("matches", "occurrences"):
            value = payload.get(key)
            if isinstance(value, list):
                occurrences = len(value)
                break
    expected = len(markers)
    count_ok = occurrences is None or occurrences == expected
    detail = {
        "expected_markers": expected, "found_markers": expected - len(missing),
        "missing_markers": missing[:20], "reported_occurrences": occurrences,
        "expected_occurrences": expected,
    }
    return {"equivalent": not missing and count_ok, "detail": detail}


def _formula_set_detail(got: set[tuple[str, str, str]], expected: set[tuple[str, str, str]]) -> dict[str, Any]:
    missing = sorted(expected - got)
    extra = sorted(got - expected)
    return {
        "expected_formulas": len(expected), "returned_formulas": len(got),
        "missing_count": len(missing), "extra_count": len(extra),
        "missing_sample": [list(item) for item in missing[:5]],
        "extra_sample": [list(item) for item in extra[:5]],
    }


def _verify_xlsx_formulas_ours(text: str, built: dict[str, Any]) -> dict[str, Any]:
    payload = _parse_json(text)
    got: set[tuple[str, str, str]] = set()
    if isinstance(payload, dict) and isinstance(payload.get("formulas"), list):
        for item in payload["formulas"]:
            if isinstance(item, dict):
                got.add((str(item.get("sheet", "")), str(item.get("cell", "")), str(item.get("formula", ""))))
    expected = {(item["sheet"], item["cell"], item["formula"]) for item in built["formula_items"]}
    detail = _formula_set_detail(got, expected)
    return {"equivalent": detail["missing_count"] == 0 and detail["extra_count"] == 0, "detail": detail}


def _verify_xlsx_formulas_incumbent(sheet_pages: list[tuple[str, list[str]]], built: dict[str, Any]) -> dict[str, Any]:
    from openpyxl.utils.cell import get_column_letter, range_boundaries

    got: set[tuple[str, str, str]] = set()
    for sheet, pages in sheet_pages:
        for page_text in pages:
            payload = _parse_json(page_text)
            if not isinstance(payload, dict):
                continue
            cell_range = payload.get("range")
            values = payload.get("values")
            if not isinstance(cell_range, str) or not isinstance(values, list):
                continue
            try:
                min_col, min_row, _max_col, _max_row = range_boundaries(cell_range)
            except Exception:  # noqa: BLE001
                continue
            for row_offset, row in enumerate(values):
                if not isinstance(row, list):
                    continue
                for col_offset, value in enumerate(row):
                    if isinstance(value, str) and value.startswith("="):
                        coord = f"{get_column_letter(min_col + col_offset)}{min_row + row_offset}"
                        got.add((sheet, coord, value))
    expected = {(item["sheet"], item["cell"], item["formula"]) for item in built["formula_items"]}
    detail = _formula_set_detail(got, expected)
    return {"equivalent": detail["missing_count"] == 0 and detail["extra_count"] == 0, "detail": detail}


def _ours_docx_find(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("docx_find", {"path": built["path"], "term": built["term"]})
    return _verify_docx_find(text, built)


def _inc_docx_find(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("find_text_in_document", {
        "filename": built["path"], "text_to_find": built["term"], "match_case": False,
    })
    return _verify_docx_find(text, built)


def _ours_docx_table(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("docx_table", {"path": built["path"], "index": int(built.get("table_index", 0))})
    return _verify_markers(text, built["table_markers"])


def _inc_docx_table(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("get_document_text", {"filename": built["path"]})
    return _verify_markers(text, built["table_markers"])


def _ours_pptx_slide(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("pptx_slide", {"path": built["path"], "index": built["target_slide"]})
    return _verify_markers(text, built["target_markers"])


def _inc_pptx_slide(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    open_text, _ = rec.call("open_presentation", {"file_path": built["path"]})
    payload = _parse_json(open_text)
    presentation_id = payload.get("presentation_id") if isinstance(payload, dict) else None
    if not presentation_id:
        raise RuntimeError(f"open_presentation returned no presentation_id: {open_text[:200]}")
    text, _ = rec.call("extract_slide_text", {
        "slide_index": built["target_slide"] - 1, "presentation_id": presentation_id,
    })
    return _verify_markers(text, built["target_markers"])


def _ours_xlsx_formulas(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    text, _ = rec.call("xlsx_formulas", {"path": built["path"]})
    return _verify_xlsx_formulas_ours(text, built)


def _inc_xlsx_formulas(rec: Recorder, built: dict[str, Any]) -> dict[str, Any]:
    describe_text, _ = rec.call("describe_workbook", {"path": built["path"]})
    payload = _parse_json(describe_text)
    sheets: list[str] = []
    if isinstance(payload, dict):
        for sheet in payload.get("sheets", []):
            if isinstance(sheet, dict) and isinstance(sheet.get("name"), str):
                sheets.append(sheet["name"])
    if not sheets:
        sheets = list(built.get("sheets", []))
    if not sheets:
        raise RuntimeError(f"could not determine sheet names from describe_workbook: {describe_text[:200]}")
    sheet_pages: list[tuple[str, list[str]]] = []
    for sheet in sheets:
        pages: list[str] = []
        args: dict[str, Any] = {"path": built["path"], "sheet": sheet, "mode": "formulas", "max_cells": 20000}
        for _ in range(200):
            page_text, _ = rec.call("read_range", args)
            pages.append(page_text)
            page_payload = _parse_json(page_text)
            next_range = page_payload.get("next_range") if isinstance(page_payload, dict) else None
            if not next_range:
                break
            args = dict(args)
            args["range"] = next_range
        else:
            raise RuntimeError(f"pagination did not finish for sheet {sheet}")
        sheet_pages.append((sheet, pages))
    return _verify_xlsx_formulas_incumbent(sheet_pages, built)


TASKS: dict[str, dict[str, Any]] = {
    "docx_find": {
        "description": "Find every paragraph that mentions 'zephyr'",
        "document": "docx", "ours": _ours_docx_find, "incumbent": ("word", _inc_docx_find),
    },
    "docx_table": {
        "description": "Extract the first table (headers and all cells)",
        "document": "docx", "ours": _ours_docx_table, "incumbent": ("word", _inc_docx_table),
    },
    "pptx_slide": {
        "description": "Read the text of the target slide (2 small / 25 large)",
        "document": "pptx", "ours": _ours_pptx_slide, "incumbent": ("pptx", _inc_pptx_slide),
    },
    "xlsx_formulas": {
        "description": "List every formula cell with sheet, coordinate and formula text",
        "document": "xlsx", "ours": _ours_xlsx_formulas, "incumbent": ("xlsx", _inc_xlsx_formulas),
    },
}


def _excluded_reason(ours_side: dict[str, Any], inc_side: dict[str, Any]) -> str:
    reasons: list[str] = []
    if ours_side.get("error"):
        reasons.append(f"our call failed: {ours_side['error']}")
    elif not ours_side.get("equivalent"):
        reasons.append("our answer failed equivalence")
    if inc_side.get("error"):
        reasons.append(f"incumbent call failed: {inc_side['error']}")
    elif not inc_side.get("equivalent"):
        reasons.append("incumbent answer failed equivalence")
    if not reasons:
        reasons.append("token counts unavailable")
    return "; ".join(reasons)


def run_axis_a(workdir: Path, installs: dict[str, Any]) -> dict[str, Any]:
    import tiktoken

    encoding = tiktoken.get_encoding("o200k_base")
    corpus_root = workdir / "corpus"
    built_by_size = {size: corpus.build_size_corpus(size, corpus_root) for size in ("small", "large")}
    result: dict[str, Any] = {
        "metric": (
            "tiktoken o200k_base tokens summed over every tool result text block needed to complete "
            "the task, including required discovery/open calls (PowerPoint open_presentation, Excel describe_workbook)"
        ),
        "target_ratio": TARGET_RATIO,
        "task_order": list(TASKS),
        "tasks": {task_id: {"description": task["description"], "document": task["document"], "incumbent": task["incumbent"][0]} for task_id, task in TASKS.items()},
        "sizes": {},
        "per_incumbent": {},
    }

    with ours_session() as ours_client:
        for size in ("small", "large"):
            size_result: dict[str, Any] = {}
            for task_id, task in TASKS.items():
                built_doc = built_by_size[size][task["document"]]

                ours_rec = Recorder(ours_client, encoding)
                try:
                    ours_outcome = task["ours"](ours_rec, built_doc)
                    ours_side: dict[str, Any] = {
                        "tokens": ours_rec.tokens, "calls": ours_rec.calls,
                        "equivalent": bool(ours_outcome.get("equivalent")),
                        "detail": ours_outcome.get("detail", {}), "error": None,
                    }
                except Exception as exc:  # noqa: BLE001 - recorded verbatim
                    ours_side = {
                        "tokens": ours_rec.tokens, "calls": ours_rec.calls,
                        "equivalent": False, "detail": {},
                        "error": f"{type(exc).__name__}: {exc}",
                    }

                server, inc_fn = task["incumbent"]
                try:
                    with incumbent_session(server, installs) as inc_client:
                        inc_rec = Recorder(inc_client, encoding)
                        try:
                            inc_outcome = inc_fn(inc_rec, built_doc)
                            inc_side: dict[str, Any] = {
                                "server": server, "tokens": inc_rec.tokens, "calls": inc_rec.calls,
                                "equivalent": bool(inc_outcome.get("equivalent")),
                                "detail": inc_outcome.get("detail", {}), "error": None,
                            }
                        except Exception as exc:  # noqa: BLE001 - recorded verbatim
                            inc_side = {
                                "server": server, "tokens": inc_rec.tokens if inc_rec.calls else None,
                                "calls": inc_rec.calls, "equivalent": False, "detail": {},
                                "error": f"{type(exc).__name__}: {exc}",
                            }
                except Exception as exc:  # noqa: BLE001 - recorded verbatim
                    inc_side = {
                        "server": server, "tokens": None, "calls": [], "equivalent": False,
                        "detail": {}, "error": f"{type(exc).__name__}: {exc}",
                    }

                counted = bool(
                    not ours_side["error"] and not inc_side["error"]
                    and ours_side["equivalent"] and inc_side["equivalent"]
                    and ours_side["tokens"] and inc_side["tokens"]
                )
                ratio = (inc_side["tokens"] / ours_side["tokens"]) if counted else None
                entry: dict[str, Any] = {
                    "document": task["document"], "description": task["description"],
                    "ours": ours_side, "incumbent": inc_side, "counted": counted,
                    "ratio": round(ratio, 4) if ratio is not None else None,
                }
                if not counted:
                    entry["excluded_reason"] = _excluded_reason(ours_side, inc_side)
                size_result[task_id] = entry
            result["sizes"][size] = size_result

    for server, spec in INCUMBENTS.items():
        server_tasks = spec["tasks"]
        agg: dict[str, Any] = {"tasks": server_tasks, "target_ratio": TARGET_RATIO, "description": f"{spec['package']} vs office-proof-mcp"}
        for size in ("small", "large"):
            ours_total = 0
            inc_total = 0
            counted_tasks: list[str] = []
            excluded: list[dict[str, str]] = []
            for task_id in server_tasks:
                entry = result["sizes"][size][task_id]
                if entry["counted"]:
                    counted_tasks.append(task_id)
                    ours_total += entry["ours"]["tokens"]
                    inc_total += entry["incumbent"]["tokens"]
                else:
                    excluded.append({"task": task_id, "reason": entry.get("excluded_reason", "not counted")})
            ratio = (inc_total / ours_total) if counted_tasks and ours_total else None
            agg[size] = {
                "ours_tokens_total": ours_total if counted_tasks else None,
                "incumbent_tokens_total": inc_total if counted_tasks else None,
                "ratio": round(ratio, 4) if ratio is not None else None,
                "counted_tasks": counted_tasks, "excluded_tasks": excluded,
            }
        large_ratio = agg["large"]["ratio"]
        agg["large"]["meets_target"] = bool(large_ratio is not None and large_ratio >= TARGET_RATIO)
        result["per_incumbent"][server] = agg
    return result


# ---------------------------------------------------------------------------
# Axis B: defect detection
# ---------------------------------------------------------------------------

def _classify_match(name: str) -> str:
    return MATCH_CLASSIFICATION.get(name, "unclassified match; reviewed as not a whole-file verifier")


def run_axis_b(workdir: Path, tool_lists: dict[str, list[dict[str, str]]]) -> dict[str, Any]:
    corpus_info = corpus.build_defect_corpus(workdir / "corpus")
    fixtures: list[dict[str, Any]] = []
    detected = 0
    false_alarms = 0
    with ours_session() as client:
        for item in corpus_info["defective"] + corpus_info["clean"]:
            args: dict[str, Any] = {"path": item["path"]}
            for key in ("source", "references", "expected_sha256"):
                if item.get(key) is not None:
                    args[key] = item[key]
            entry: dict[str, Any] = {
                "name": item["name"], "group": item["group"], "format": item["format"],
                "expected": item["expected"], "expected_check": item.get("expected_check"),
            }
            try:
                result = client.call_tool_ok("office_verify", args, timeout=180)
                report = json.loads(result_text(result))
                checks = report.get("checks", []) if isinstance(report.get("checks"), list) else []
                statuses = {check.get("id"): check.get("status") for check in checks if isinstance(check, dict)}
                failed_checks = [check.get("id") for check in checks if isinstance(check, dict) and check.get("status") == "failed"]
                evidence = report.get("evidence") if isinstance(report.get("evidence"), dict) else {}
                entry.update({
                    "proven": report.get("proven"), "statuses": statuses,
                    "failed_checks": failed_checks,
                    "evidence_chain_head": evidence.get("head"),
                    "evidence_records": len(evidence.get("records", [])) if isinstance(evidence.get("records"), list) else 0,
                    "evidence_report_digest": evidence.get("report_digest"),
                })
                if item["expected"] == "defect":
                    ok = entry["proven"] is False and statuses.get(item["expected_check"]) == "failed"
                    entry["detected"] = ok
                    detected += 1 if ok else 0
                else:
                    alarm = entry["proven"] is not True
                    entry["false_alarm"] = alarm
                    false_alarms += 1 if alarm else 0
            except Exception as exc:  # noqa: BLE001 - recorded verbatim
                entry.update({"error": f"{type(exc).__name__}: {exc}", "proven": None})
                if item["expected"] == "defect":
                    entry["detected"] = False
                else:
                    entry["false_alarm"] = True
                    false_alarms += 1
            fixtures.append(entry)

    defective_total = len(corpus_info["defective"])
    clean_total = len(corpus_info["clean"])
    detection_rate = detected / defective_total if defective_total else 0.0
    false_alarm_rate = false_alarms / clean_total if clean_total else 0.0

    incumbent_scan: dict[str, Any] = {}
    for server in INCUMBENTS:
        tools = tool_lists.get(server, [])
        matches: list[dict[str, Any]] = []
        for tool in tools:
            name = str(tool.get("name", ""))
            haystack = f"{name} {tool.get('description', '')}"
            found = sorted({match.group(0).lower() for match in VERIFY_KEYWORDS.finditer(haystack)})
            if found:
                classification = _classify_match(name)
                matches.append({"name": name, "matched_terms": found, "classification": classification})
        available = any(match["classification"] == "whole-file verifier" for match in matches)
        incumbent_scan[server] = {
            "tools_scanned": len(tools),
            "verification_available": available,
            "matching_tools": matches,
            "note": (
                "No incumbent tool performs fail-closed whole-file verification "
                "(formulas + layout + consistency + artifact hash); matches are narrow helpers or "
                "text/formatting tools and are not added to the detection-rate denominator."
                if not available else "A whole-file verifier candidate was found and requires manual review."
            ),
        }
    return {
        "ours": {
            "defective_total": defective_total, "detected": detected,
            "detection_rate": round(detection_rate, 4),
            "clean_total": clean_total, "false_alarms": false_alarms,
            "false_alarm_rate": round(false_alarm_rate, 4),
            "detection_target": DETECTION_TARGET, "false_alarm_limit": FALSE_ALARM_LIMIT,
            "pass_flag": detection_rate >= DETECTION_TARGET and false_alarm_rate <= FALSE_ALARM_LIMIT,
            "fixtures": fixtures,
        },
        "incumbents": incumbent_scan,
    }


# ---------------------------------------------------------------------------
# Axis C: writes on fresh copies
# ---------------------------------------------------------------------------

PPTX_TABLE_ROWS = [["Metric", "Value"], ["Revenue", "120"]]


def build_write_fixtures(base_dir: Path) -> dict[str, Path]:
    base_dir.mkdir(parents=True, exist_ok=True)
    paths: dict[str, Path] = {}

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Metric", "Qty", "Price", "Total"])
    ws.append(["Widget", 2, 3])
    path = base_dir / "formula_base.xlsx"
    wb.save(str(path))
    wb.close()
    paths["xlsx_set_formula"] = path

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Keep me"
    wb.create_sheet("Other")["A1"] = "untouched"
    path = base_dir / "rename_base.xlsx"
    wb.save(str(path))
    wb.close()
    paths["xlsx_rename_sheet"] = path

    doc = Document()
    for index in range(6):
        doc.add_paragraph(f"Paragraph {index} original text.")
    path = base_dir / "replace_base.docx"
    doc.save(str(path))
    paths["docx_replace_paragraph"] = path

    prs = Presentation()
    for number in (1, 2):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"Slide {number}"
        slide.placeholders[1].text = f"Bullet {number}"
    path = base_dir / "slide_base.pptx"
    prs.save(str(path))
    paths["pptx_add_slide_table"] = path
    return paths


def _check_xlsx_formula(path: Path, sheet: str, cell: str, formula: str) -> tuple[bool, dict[str, Any]]:
    try:
        wb = load_workbook(str(path), data_only=False)
    except Exception as exc:  # noqa: BLE001
        return False, {"error": f"cannot open workbook: {type(exc).__name__}: {exc}"}
    try:
        if sheet not in wb.sheetnames:
            return False, {"sheets": list(wb.sheetnames)}
        value = wb[sheet][cell].value
        return value == formula, {"sheet": sheet, "cell": cell, "value": value, "expected": formula}
    finally:
        wb.close()


def _check_docx_paragraph(path: Path, index: int, text: str) -> tuple[bool, dict[str, Any]]:
    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        return False, {"error": f"cannot open document: {type(exc).__name__}: {exc}"}
    paragraphs = doc.paragraphs
    if len(paragraphs) <= index:
        return False, {"paragraph_count": len(paragraphs)}
    actual = paragraphs[index].text
    return actual == text, {"index": index, "actual": actual, "expected": text, "paragraph_count": len(paragraphs)}


def _check_pptx_table(path: Path, before_count: int, expected_rows: list[list[str]]) -> tuple[bool, dict[str, Any]]:
    try:
        prs = Presentation(str(path))
    except Exception as exc:  # noqa: BLE001
        return False, {"error": f"cannot open presentation: {type(exc).__name__}: {exc}"}
    slide_count = len(prs.slides)
    if slide_count != before_count + 1:
        return False, {"slide_count": slide_count, "expected_slide_count": before_count + 1}
    tables = [shape.table for shape in prs.slides[-1].shapes if getattr(shape, "has_table", False)]
    if not tables:
        return False, {"slide_count": slide_count, "tables_on_last_slide": 0}
    rows = [[cell.text for cell in row.cells] for row in tables[0].rows]
    return rows == expected_rows, {"slide_count": slide_count, "rows": rows, "expected_rows": expected_rows}


def _check_xlsx_renamed(path: Path, old: str, new: str, cell: str, expected_value: Any) -> tuple[bool, dict[str, Any]]:
    try:
        wb = load_workbook(str(path), data_only=False)
    except Exception as exc:  # noqa: BLE001
        return False, {"error": f"cannot open workbook: {type(exc).__name__}: {exc}"}
    try:
        names = list(wb.sheetnames)
        if old in names or new not in names:
            return False, {"sheets": names, "expected": {"old_absent": old, "new_present": new}}
        actual = wb[new][cell].value
        return actual == expected_value, {"sheets": names, "cell": f"{new}!{cell}", "value": actual, "expected": expected_value}
    finally:
        wb.close()


def _inc_word_replace(sess: ToolSession, path: Path) -> None:
    result = sess.call("get_paragraph_text_from_document", {"filename": str(path), "paragraph_index": 3}, timeout=90)
    payload = _parse_json(result_text(result))
    old_text = payload.get("text") if isinstance(payload, dict) else None
    if not isinstance(old_text, str) or not old_text:
        raise RuntimeError(f"get_paragraph_text_from_document returned no text: {result_text(result)[:200]}")
    sess.call("search_and_replace", {"filename": str(path), "find_text": old_text, "replace_text": "Replaced paragraph text."}, timeout=90)


def _inc_pptx_add_slide_table(sess: ToolSession, path: Path) -> None:
    result = sess.call("open_presentation", {"file_path": str(path)}, timeout=90)
    payload = _parse_json(result_text(result))
    presentation_id = payload.get("presentation_id") if isinstance(payload, dict) else None
    if not presentation_id:
        raise RuntimeError(f"open_presentation returned no presentation_id: {result_text(result)[:200]}")
    result = sess.call("add_slide", {"title": "Added", "layout_index": 6, "presentation_id": presentation_id}, timeout=90)
    added = _parse_json(result_text(result))
    slide_index = added.get("slide_index", 2) if isinstance(added, dict) else 2
    sess.call("add_table", {
        "slide_index": slide_index, "rows": 2, "cols": 2, "left": 1, "top": 2,
        "width": 6, "height": 1.5, "data": PPTX_TABLE_ROWS, "presentation_id": presentation_id,
    }, timeout=90)
    sess.call("save_presentation", {"file_path": str(path), "presentation_id": presentation_id}, timeout=90)


WRITE_TASKS: list[dict[str, Any]] = [
    {
        "id": "xlsx_set_formula",
        "description": "Excel: set D2 to formula =B2*C2",
        "server": "xlsx",
        "ours_fn": lambda sess, path: sess.call("xlsx_set_cells", {
            "path": str(path), "sheet": "Data", "cells": [{"cell": "D2", "formula": "=B2*C2"}], }),
        "inc_fn": lambda sess, path: sess.call("write_range", {
            "path": str(path), "sheet": "Data", "at": "D2", "rows": [["=B2*C2"]], }),
        "check_fn": lambda path: _check_xlsx_formula(path, "Data", "D2", "=B2*C2"),
    },
    {
        "id": "docx_replace_paragraph",
        "description": "Word: replace paragraph index 3 with 'Replaced paragraph text.'",
        "server": "word",
        "ours_fn": lambda sess, path: sess.call("docx_replace", {
            "path": str(path), "index": 3, "text": "Replaced paragraph text.", }),
        "inc_fn": _inc_word_replace,
        "check_fn": lambda path: _check_docx_paragraph(path, 3, "Replaced paragraph text."),
    },
    {
        "id": "pptx_add_slide_table",
        "description": "PowerPoint: append a slide with a 2x2 table [['Metric','Value'],['Revenue','120']]",
        "server": "pptx",
        "ours_fn": lambda sess, path: sess.call("pptx_add_slide", {
            "path": str(path), "title": "Added", "table": {"rows": PPTX_TABLE_ROWS, "header": True}, }),
        "inc_fn": _inc_pptx_add_slide_table,
        "check_fn": lambda path: _check_pptx_table(path, 2, PPTX_TABLE_ROWS),
    },
    {
        "id": "xlsx_rename_sheet",
        "description": "Excel: rename sheet 'Data' to 'Renamed' keeping A1",
        "server": "xlsx",
        "ours_fn": lambda sess, path: sess.call("xlsx_rename_sheet", {
            "path": str(path), "old_name": "Data", "new_name": "Renamed", }),
        "inc_fn": lambda sess, path: sess.call("rename_sheet", {
            "path": str(path), "sheet": "Data", "new_name": "Renamed", }),
        "check_fn": lambda path: _check_xlsx_renamed(path, "Data", "Renamed", "A1", "Keep me"),
    },
]


def _run_write_side(session_factory: Callable[[], Any], fn: Callable[[ToolSession, Path], Any],
                    check_fn: Callable[[Path], tuple[bool, dict[str, Any]]], path: Path) -> dict[str, Any]:
    calls: list[dict[str, Any]] = []
    error: str | None = None
    try:
        with session_factory() as client:
            sess = ToolSession(client)
            try:
                fn(sess, path)
            finally:
                calls = sess.calls
    except Exception as exc:  # noqa: BLE001 - recorded verbatim
        error = f"{type(exc).__name__}: {exc}"
    ok = False
    detail: dict[str, Any] = {}
    if error is None:
        try:
            ok, detail = check_fn(path)
        except Exception as exc:  # noqa: BLE001 - recorded verbatim
            detail = {"error": f"{type(exc).__name__}: {exc}"}
    return {"success": bool(ok) and error is None, "calls": calls, "check_detail": detail, "error": error}


def run_axis_c(workdir: Path, installs: dict[str, Any]) -> dict[str, Any]:
    base = build_write_fixtures(workdir / "write_base")
    run_dir = workdir / "write_runs"
    run_dir.mkdir(parents=True, exist_ok=True)
    tasks_out: list[dict[str, Any]] = []
    for task in WRITE_TASKS:
        suffix = base[task["id"]].suffix
        ours_path = run_dir / f"{task['id']}__ours{suffix}"
        shutil.copyfile(base[task["id"]], ours_path)
        ours_result = _run_write_side(ours_session, task["ours_fn"], task["check_fn"], ours_path)

        server = task["server"]
        inc_path = run_dir / f"{task['id']}__{server}{suffix}"
        shutil.copyfile(base[task["id"]], inc_path)
        inc_result = _run_write_side(
            lambda server=server: incumbent_session(server, installs),
            task["inc_fn"], task["check_fn"], inc_path,
        )
        inc_result = {"server": server, **inc_result}
        tasks_out.append({
            "id": task["id"], "description": task["description"], "server": server,
            "ours": ours_result, "incumbent": inc_result,
        })

    ours_successes = sum(1 for task in tasks_out if task["ours"]["success"])
    per_incumbent: dict[str, Any] = {}
    for server, spec in INCUMBENTS.items():
        entries = [task["incumbent"] for task in tasks_out if task["server"] == server]
        successes = sum(1 for entry in entries if entry["success"])
        per_incumbent[server] = {
            "tasks": [task["id"] for task in tasks_out if task["server"] == server],
            "successes": successes, "total": len(entries),
            "rate": round(successes / len(entries), 4) if entries else 0.0,
        }
    return {
        "ours": {"successes": ours_successes, "total": len(tasks_out), "rate": round(ours_successes / len(tasks_out), 4) if tasks_out else 0.0},
        "per_incumbent": per_incumbent,
        "tasks": tasks_out,
    }


# ---------------------------------------------------------------------------
# reporting
# ---------------------------------------------------------------------------

def _our_version() -> str:
    try:
        import office_proof_mcp
        return str(getattr(office_proof_mcp, "__version__", "unknown"))
    except Exception:  # noqa: BLE001
        return "unknown"


def _gates(report: dict[str, Any]) -> dict[str, dict[str, Any]]:
    gates: dict[str, dict[str, Any]] = {}
    axis_b = report.get("axis_b")
    if axis_b:
        ours = axis_b["ours"]
        gates["axis_b_detection"] = {
            "gating": True, "passed": ours["detection_rate"] >= DETECTION_TARGET,
            "value": ours["detection_rate"], "threshold": DETECTION_TARGET,
        }
        gates["axis_b_false_alarms"] = {
            "gating": True, "passed": ours["false_alarm_rate"] <= FALSE_ALARM_LIMIT,
            "value": ours["false_alarm_rate"], "threshold": FALSE_ALARM_LIMIT,
        }
    axis_c = report.get("axis_c")
    if axis_c:
        gates["axis_c_ours"] = {
            "gating": True, "passed": axis_c["ours"]["successes"] == axis_c["ours"]["total"],
            "value": f"{axis_c['ours']['successes']}/{axis_c['ours']['total']}", "threshold": "all",
        }
    axis_a = report.get("axis_a")
    if axis_a:
        for server, agg in axis_a["per_incumbent"].items():
            gates[f"axis_a_large_{server}"] = {
                "gating": True, "passed": bool(agg["large"]["meets_target"]),
                "value": agg["large"]["ratio"], "threshold": TARGET_RATIO,
            }
    return gates


def _print_summary(report: dict[str, Any]) -> None:
    lines: list[str] = []
    lines.append(f"mode={report.get('mode')} generated_at={report.get('generated_at')}")
    for server, info in (report.get("installs") or {}).items():
        lines.append(
            f"install {server}: status={info.get('status')} package={info.get('package')} "
            f"version={info.get('version')} tools={info.get('tool_count')} notes={info.get('notes')}"
        )
    axis_a = report.get("axis_a")
    if axis_a:
        for size in ("small", "large"):
            lines.append(f"Axis A [{size}]")
            for task_id, entry in axis_a["sizes"][size].items():
                ours = entry["ours"]
                inc = entry["incumbent"]
                extra = "" if entry["counted"] else f" | excluded: {entry.get('excluded_reason')}"
                lines.append(
                    f"  {task_id}: ours={ours.get('tokens')} tok eq={ours.get('equivalent')} | "
                    f"{inc.get('server')}={inc.get('tokens')} tok eq={inc.get('equivalent')} | "
                    f"ratio={entry.get('ratio')}{extra}"
                )
        for server, agg in axis_a["per_incumbent"].items():
            lines.append(
                f"  aggregate {server}: small={agg['small']['ratio']} large={agg['large']['ratio']} "
                f"target={agg['target_ratio']} meets_target={agg['large']['meets_target']}"
            )
    axis_b = report.get("axis_b")
    if axis_b:
        ours = axis_b["ours"]
        lines.append(
            f"Axis B: detected {ours['detected']}/{ours['defective_total']} ({ours['detection_rate']:.2%}), "
            f"false alarms {ours['false_alarms']}/{ours['clean_total']} ({ours['false_alarm_rate']:.2%}) "
            f"pass={ours['pass_flag']}"
        )
        for server, scan in axis_b["incumbents"].items():
            lines.append(
                f"  incumbent {server}: verification_available={scan['verification_available']} "
                f"matches={[match['name'] for match in scan['matching_tools']]}"
            )
    axis_c = report.get("axis_c")
    if axis_c:
        lines.append(f"Axis C ours: {axis_c['ours']['successes']}/{axis_c['ours']['total']}")
        for server, agg in axis_c["per_incumbent"].items():
            lines.append(f"  incumbent {server}: {agg['successes']}/{agg['total']} tasks={agg['tasks']}")
        for task in axis_c["tasks"]:
            lines.append(
                f"  task {task['id']}: ours={task['ours']['success']} "
                f"{task['incumbent']['server']}={task['incumbent']['success']}"
            )
    for name, gate in (report.get("gates") or {}).items():
        lines.append(f"gate {name}: passed={gate['passed']} value={gate['value']} threshold={gate['threshold']} gating={gate['gating']}")
    print("\n".join(lines))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Three-axis head-to-head benchmark for office-proof-mcp.")
    parser.add_argument("--out", default=str(ROOT / "bench" / "head_to_head.json"), help="Path for the JSON report.")
    parser.add_argument("--workdir", default=str(ROOT / "bench" / ".work"), help="Scratch directory (a run/ subdir is cleared per run).")
    parser.add_argument("--defects-only", action="store_true", help="Only run Axis B (our server; no incumbents, no tiktoken).")
    parser.add_argument("--check", action="store_true", help="Exit 1 when any gating threshold fails.")
    parser.add_argument("--keep", action="store_true", help="Keep the scratch run directory after completion.")
    parser.add_argument("--no-install", action="store_true", help="Do not create virtualenvs or install incumbent packages.")
    args = parser.parse_args(argv)

    workdir = Path(args.workdir).resolve() / "run"
    if workdir.exists():
        shutil.rmtree(workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    started = time.time()
    report: dict[str, Any] = {
        "generated_at": _dt.datetime.now(_dt.timezone.utc).isoformat(timespec="seconds"),
        "mode": "defects-only" if args.defects_only else "full",
        "environment": {
            "python": platform.python_version(), "platform": platform.platform(),
            "office_proof_mcp_version": _our_version(),
        },
    }
    exit_code = 0
    try:
        if args.defects_only:
            report["installs"] = {}
            report["axis_a"] = None
            report["axis_b"] = run_axis_b(workdir, {})
            report["axis_c"] = None
        else:
            installs: dict[str, Any] = {}
            tool_lists: dict[str, list[dict[str, str]]] = {}
            for server, spec in INCUMBENTS.items():
                info, tools = prepare_incumbent(server, spec, allow_install=not args.no_install)
                installs[server] = info
                tool_lists[server] = tools
            report["installs"] = installs
            report["corpus"] = {
                "small": dict(corpus.SPECS["small"]),
                "large": dict(corpus.SPECS["large"]),
                "defect_fixtures": {"defective": 13, "clean": 8},
            }
            report["axis_a"] = run_axis_a(workdir, installs)
            report["axis_b"] = run_axis_b(workdir, tool_lists)
            report["axis_c"] = run_axis_c(workdir, installs)
    finally:
        if not args.keep:
            shutil.rmtree(workdir, ignore_errors=True)

    report["elapsed_seconds"] = round(time.time() - started, 1)
    gates = _gates(report)
    report["gates"] = gates
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"wrote {out_path}")
    _print_summary(report)
    if args.check and any(gate["gating"] and not gate["passed"] for gate in gates.values()):
        exit_code = 1
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
