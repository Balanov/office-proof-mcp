"""Hash-chained evidence for verification reports, built on mcp_attest.receipts."""
from __future__ import annotations

import os
from typing import Any

from mcp_attest.receipts import GENESIS, canonical, chain_hash, sha256_hex, sign


def evidence_key() -> str | None:
    return os.environ.get("OFFICE_PROOF_EVIDENCE_KEY") or os.environ.get("MCP_ATTEST_KEY") or None


def build_evidence(
    checks: list[dict[str, Any]],
    report_core: dict[str, Any],
    key: str | None = None,
) -> dict[str, Any]:
    records: list[dict[str, Any]] = []
    prev = GENESIS
    for index, check in enumerate(checks, start=1):
        body = {
            "seq": index,
            "check": check["id"],
            "status": check["status"],
            "blocking": check["blocking"],
            "reason": check["reason"],
            "evidence": check["evidence"],
        }
        digest = chain_hash(prev, body)
        record: dict[str, Any] = {
            "type": "evidence", "id": f"e{index:06d}", "prev": prev, "body": body, "hash": digest,
        }
        signature = sign(digest, key)
        if signature:
            record["sig"] = signature
        records.append(record)
        prev = digest
    return {
        "genesis": GENESIS,
        "head": prev,
        "signed": bool(key),
        "report_digest": sha256_hex(canonical(report_core)),
        "records": records,
    }
