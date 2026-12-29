"""Paths, file helpers and constants shared by the shim and the worker."""
from __future__ import annotations

import hashlib
import json
import os
import uuid
from datetime import datetime, timezone
from pathlib import Path

IMPL_ID = "word-win"
VERSION = "0.2.0"
PACKAGE_DIR = Path(__file__).resolve().parent
IMPL_DIR = PACKAGE_DIR.parent
REPO_ROOT = IMPL_DIR.parent.parent
SCHEMA_DIR = REPO_ROOT / "schemas"

HEARTBEAT_INTERVAL_S = 5
HEARTBEAT_STALE_S = 30
DEFAULT_DEADLINE_MS = 120_000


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


def write_json_atomic(path: Path, obj) -> None:
    path = Path(path)
    tmp = path.with_name(f"{path.name}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp")
    tmp.write_bytes((json.dumps(obj, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))
    os.replace(tmp, path)
