"""Local filesystem helpers: path validation and atomic replacement."""
from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Any, Callable

from .errors import ToolError


def resolve_local_path(raw: Any) -> Path:
    """Expand and resolve a local path, rejecting URLs and empty values."""
    if not isinstance(raw, str) or not raw.strip():
        raise ToolError("path must be a non-empty string")
    if "://" in raw or "\x00" in raw:
        raise ToolError("path must be a local filesystem path, not a URL")
    return Path(raw).expanduser().resolve()


def atomic_save(path: Path, writer: Callable[[Path], None]) -> None:
    """Run writer on a sibling temp file and atomically replace path on success."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=path.suffix or ".tmp", dir=str(path.parent))
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        writer(tmp)
        os.replace(tmp, path)
    except Exception:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise
