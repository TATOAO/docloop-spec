"""Paths, file helpers and constants shared by the shim and the worker."""
from __future__ import annotations

import hashlib
import json
import os
import time
import uuid
from collections.abc import Callable
from contextlib import suppress
from datetime import datetime, timezone
from pathlib import Path
from typing import TypeVar

IMPL_ID = "word-win"
VERSION = "0.2.0"
PACKAGE_DIR = Path(__file__).resolve().parent
IMPL_DIR = PACKAGE_DIR.parent
REPO_ROOT = IMPL_DIR.parent.parent
SCHEMA_DIR = REPO_ROOT / "schemas"

HEARTBEAT_INTERVAL_S = 5
HEARTBEAT_STALE_S = 30
DEFAULT_DEADLINE_MS = 120_000
T = TypeVar("T")


def spool_dir(*, create: bool = True) -> Path:
    override = os.environ.get("DOCLOOP_WORD_SPOOL")
    base = Path(override) if override else Path(os.environ["LOCALAPPDATA"]) / "docloop" / "word-win"
    if create:
        for sub in ("inbox", "jobs"):
            (base / sub).mkdir(parents=True, exist_ok=True)
    return base


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def utcnow_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def new_job_id() -> str:
    return f"{datetime.now(timezone.utc):%Y%m%dT%H%M%S%f}-{uuid.uuid4().hex[:8]}"


def read_json(path: Path):
    # utf-8-sig tolerates a BOM, as the spec asks consumers to.
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def retry_permission(operation: Callable[[], T], *, until: float | None = None) -> T:
    """Allow a brief Windows file lock to clear. Only retry a local file operation."""
    retries, delay = 4, 0.05
    while True:
        try:
            return operation()
        except PermissionError:
            if not retries or (until is not None and time.monotonic() + delay >= until):
                raise
            retries -= 1
            time.sleep(delay)
            if until is not None and time.monotonic() >= until:
                raise


def write_json_atomic(path: Path, obj) -> None:
    path = Path(path)
    tmp = path.with_name(f"{path.name}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp")
    try:
        tmp.write_bytes((json.dumps(obj, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))
        retry_permission(lambda: os.replace(tmp, path))
    except OSError:
        with suppress(OSError):
            tmp.unlink(missing_ok=True)
        raise
