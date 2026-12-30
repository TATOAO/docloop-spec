"""Fontset of the fonts Word can use on this machine (spec 01 section 6).

Word uses system fonts, so the reference records the installed set: the system fonts, the
user's fonts, and the cloud fonts Word downloads by itself when a document needs one that is
not installed. Hashes are cached by (path, size, mtime) so only new or changed font files are
read again.
"""
from __future__ import annotations

import hashlib
import logging
import os
import stat
from pathlib import Path

from .common import read_json, sha256_file, write_json_atomic

log = logging.getLogger("word_win.fontset")

FONT_EXTENSIONS = {".ttf", ".ttc", ".otf", ".otc"}


class FontsUnsettled(Exception):
    """The installed fonts cannot be identified now: a file is changing or cannot be read."""


def font_dirs() -> list[Path]:
    windir = Path(os.environ.get("WINDIR", r"C:\Windows"))
    dirs = [windir / "Fonts"]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    return [d for d in dirs if d.is_dir()]


def cloud_font_dirs() -> list[Path]:
    """The family folders of Word's downloaded fonts: CloudFonts\\<family>\\<number>.ttf."""
    local = os.environ.get("LOCALAPPDATA")
    if not local:
        return []
    root = Path(local) / "Microsoft" / "FontCache" / "4" / "CloudFonts"
    try:
        return [root, *(d for d in root.iterdir() if d.is_dir())]
    except FileNotFoundError:
        return []


def font_stamp() -> dict[str, tuple[int, int]]:
    """Path -> (size, mtime) of every font file. Reads no file content, so it is cheap to repeat."""
    stamp = {}
    try:
        for directory in [*font_dirs(), *cloud_font_dirs()]:
            try:
                entries = sorted(directory.iterdir(), key=lambda p: p.name.lower())
            except FileNotFoundError:
                continue
            for entry in entries:
                if entry.suffix.lower() not in FONT_EXTENSIONS:
                    continue
                try:
                    # A stat of the file itself: Windows updates the size and time kept in the
                    # directory late for a file that is open for writing or has hard links.
                    info = entry.stat()
                except FileNotFoundError:
                    continue  # removed since the directory was listed
                if stat.S_ISREG(info.st_mode):
                    stamp[str(entry)] = (info.st_size, info.st_mtime_ns)
    except OSError as exc:
        raise FontsUnsettled(f"cannot list the fonts: {exc}") from exc
    return stamp


def system_fontset(cache_path: Path, stamp: dict[str, tuple[int, int]] | None = None) -> dict:
    """Hash the font files of `stamp` (default: those present now). Raises FontsUnsettled if a file
    cannot be read or the files are no longer those of `stamp` when all are hashed."""
    stamp = font_stamp() if stamp is None else stamp
    try:
        cache = read_json(cache_path) if cache_path.exists() else {}
    except (OSError, ValueError):
        cache = {}
    fresh: dict[str, str] = {}
    files = []
    for path, (size, mtime_ns) in stamp.items():
        key = f"{path}|{size}|{mtime_ns}"
        try:
            digest = cache.get(key) or sha256_file(Path(path))
        except OSError as exc:
            raise FontsUnsettled(f"cannot read a font file: {exc}") from exc
        fresh[key] = digest
        files.append({"file": path, "sha256": digest})
    if font_stamp() != stamp:
        raise FontsUnsettled("the font files changed while they were hashed")
    try:
        write_json_atomic(cache_path, fresh)
    except OSError:
        log.exception("could not save the font hash cache")  # only costs time at the next hashing
    joined = "\n".join(sorted(f["sha256"] for f in files))
    return {
        "schema": "docloop.fontset/1",
        "id": "sha256:" + hashlib.sha256(joined.encode("ascii")).hexdigest(),
        "files": files,
    }
