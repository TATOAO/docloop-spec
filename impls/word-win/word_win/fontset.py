"""Fontset of the fonts installed on this machine (spec 01 section 6).

Word uses system fonts, so the reference records the installed set. Hashes are cached
by (path, size, mtime) so only new or changed font files are read again.
"""
from __future__ import annotations

import hashlib
import os
from pathlib import Path

from .common import read_json, sha256_file, write_json_atomic

FONT_EXTENSIONS = {".ttf", ".ttc", ".otf", ".otc"}


def font_dirs() -> list[Path]:
    windir = Path(os.environ.get("WINDIR", r"C:\Windows"))
    dirs = [windir / "Fonts"]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    return [d for d in dirs if d.is_dir()]


def system_fontset(cache_path: Path) -> dict:
    try:
        cache = read_json(cache_path) if cache_path.exists() else {}
    except ValueError:
        cache = {}
    fresh: dict[str, str] = {}
    files = []
    for directory in font_dirs():
        for entry in sorted(directory.iterdir(), key=lambda p: p.name.lower()):
            if entry.suffix.lower() not in FONT_EXTENSIONS or not entry.is_file():
                continue
            stat = entry.stat()
            key = f"{entry}|{stat.st_size}|{stat.st_mtime_ns}"
            digest = cache.get(key) or sha256_file(entry)
            fresh[key] = digest
            files.append({"file": str(entry), "sha256": digest})
    write_json_atomic(cache_path, fresh)
    joined = "\n".join(sorted(f["sha256"] for f in files))
    return {
        "schema": "docloop.fontset/1",
        "id": "sha256:" + hashlib.sha256(joined.encode("ascii")).hexdigest(),
        "files": files,
    }
