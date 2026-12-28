"""Fail-closed office verification: formulas, layout, consistency, integrity, artifact."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from . import consistency, formula_check, integrity, layout
from .errors import ToolError
from .evidence import build_evidence, evidence_key
from .fsutil import resolve_local_path
from .ooxml import detect_kind, sha256_file

_HEX64 = re.compile(r"^[0-9a-f]{64}$")


def _check(check_id: str, status: str, blocking: bool, reason: str, evidence: dict[str, Any]) -> dict[str, Any]:
    return {
        "id": check_id, "status": status, "blocking": blocking,
        "reason": reason, "evidence": evidence,
    }


def verify_office(
    path: Any,
    source: Any = None,
    references: Any = None,
    expected_sha256: str | None = None,
) -> dict[str, Any]:
    """Verify one Office file and return a fail-closed report with hash-chained evidence."""
    target = resolve_local_path(str(path))
    if not target.is_file():
        raise ToolError(f"file not found: {target}")
    kind = detect_kind(target)

    expected: str | None = None
    if expected_sha256 is not None:
        if not isinstance(expected_sha256, str) or not _HEX64.match(expected_sha256.strip().lower()):
            raise ToolError("expected_sha256 must be a 64-character hex digest")
        expected = expected_sha256.strip().lower()

    source_path: Path | None = None
    if source is not None:
        source_path = resolve_local_path(str(source))
        if not source_path.is_file():
            raise ToolError(f"source workbook not found: {source_path}")

    sha_before = sha256_file(target)
    checks: list[dict[str, Any]] = []

    if kind == "xlsx":
        status, reason, ev = formula_check.check_formulas(target)
        checks.append(_check("formulas", status, True, reason, ev))
    else:
        checks.append(_check(
            "formulas", "skipped", False, "formula recomputation applies only to .xlsx workbooks",
            {"applicable": False},
        ))

    status, reason, ev = layout.check_layout(target, kind)
    checks.append(_check("layout", status, kind in ("docx", "pptx"), reason, ev))

    if kind == "pptx" and source_path is not None:
        status, reason, ev = consistency.check_consistency(target, source_path, references)
        checks.append(_check("consistency", status, True, reason, ev))
    elif source_path is not None:
        checks.append(_check(
            "consistency", "failed", True, "source-workbook consistency is defined only for .pptx decks",
            {"applicable": False, "source": str(source_path)},
        ))
    else:
        checks.append(_check(
            "consistency", "skipped", False, "no source workbook supplied", {"applicable": False},
        ))

    status, reason, ev = integrity.check_integrity(target, kind)
    checks.append(_check("integrity", status, True, reason, ev))

    sha_after = sha256_file(target)
    artifact_ev = {
        "path": str(target),
        "sha256": sha_after,
        "sha256_before": sha_before,
        "sha256_after": sha_after,
        "expected_sha256": expected,
        "matches_expected": expected is None or sha_after == expected,
        "stable_during_verification": sha_before == sha_after,
    }
    artifact_ok = artifact_ev["matches_expected"] and artifact_ev["stable_during_verification"]
    if not artifact_ev["stable_during_verification"]:
        artifact_reason = "file changed while it was being verified"
    elif expected is not None and sha_after != expected:
        artifact_reason = "sha256 does not match expected_sha256"
    else:
        artifact_reason = "sha256 recorded; artifact matches the verified bytes"
    checks.append(_check("artifact", "passed" if artifact_ok else "failed", True, artifact_reason, artifact_ev))

    proven = all(check["status"] == "passed" for check in checks if check["blocking"])
    artifact = {"path": str(target), "sha256": sha_after, "size_bytes": target.stat().st_size}
    report: dict[str, Any] = {
        "proven": proven, "format": kind, "path": str(target),
        "artifact": artifact, "checks": checks,
    }
    core = {"proven": proven, "format": kind, "artifact": artifact, "checks": checks}
    report["evidence"] = build_evidence(checks, core, key=evidence_key())
    return report
