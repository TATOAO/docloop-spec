"""Preflight for project-authored DOC controls. External intake still requires DOCX."""
from __future__ import annotations

import hashlib
import io
import struct
from pathlib import Path

import olefile

from . import common

MAX_DOC_BYTES = 20 * 1024 * 1024

# [MS-DOC] FibRgFcLcb entry counts indexed by the effective nFib.
_FIB_COUNTS = {0xC1: 93, 0xD9: 108, 0x101: 136, 0x10C: 164, 0x112: 183}
_STREAMS = {
    "worddocument", "0table", "1table", "data", "\x01compobj", "\x01ole",
    "\x05summaryinformation", "\x05documentsummaryinformation",
}


class BinaryError(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code, self.message = code, message


def read_doc(path: Path) -> tuple[bytes, str]:
    """Use one bounded snapshot for preflight, hashing and queueing."""
    def read() -> bytes:
        with path.open("rb") as stream:
            return stream.read(MAX_DOC_BYTES + 1)

    try:
        data = common.retry_permission(read)
    except PermissionError as exc:
        # A locked file says nothing about the document itself.
        raise BinaryError("environment", f"Cannot access DOC: {exc}") from exc
    except OSError as exc:
        raise BinaryError("invalid_input", f"Cannot read DOC: {exc}") from exc
    check_doc(data)
    return data, hashlib.sha256(data).hexdigest()


def worker_input(job_dir: Path, job: dict, enabled: bool) -> tuple[Path, dict]:
    """Resolve only fixed spool names. Old tickets have no format field."""
    fmt = job.get("input_format", "docx")
    requested = job["params"].get("options", {}).get("x-word-win.input_format", "docx")
    if fmt not in ("docx", "doc") or fmt != requested:
        raise BinaryError("invalid_request", "Inconsistent DOC input format")
    if fmt == "docx":
        return job_dir / "input.docx", {}
    if not enabled:
        raise BinaryError("environment", "Binary DOC is disabled on this worker")
    path = job_dir / "input.doc"
    _, digest = read_doc(path)
    if digest != job.get("input_sha256") or digest != job["params"]["document"].get("sha256", digest):
        raise BinaryError("invalid_input", "Queued DOC does not match the request")
    return path, {"input_format": "doc", "input_sha256": digest}


def _check_fib(word: bytes) -> str:
    """Check the file information block and return the active table stream name."""
    signature, version = struct.unpack_from("<HH", word)
    flags, = struct.unpack_from("<H", word, 10)
    if signature != 0xA5EC:
        raise BinaryError("invalid_input", "Invalid WordDocument signature")
    if flags & 0x8100:
        raise BinaryError("unsupported_feature", "Encrypted or obfuscated DOC")
    if flags & 1:
        raise BinaryError("unsupported_feature", "Word template")
    if version not in _FIB_COUNTS:
        raise BinaryError("unsupported_feature", "Unsupported binary Word version")

    csw, = struct.unpack_from("<H", word, 32)
    cslw, cb_mac = struct.unpack_from("<HI", word, 62)
    count, = struct.unpack_from("<H", word, 152)
    extra = 154 + 8 * count
    csw_new, = struct.unpack_from("<H", word, extra)
    if csw_new:
        version, = struct.unpack_from("<H", word, extra + 2)
    if (csw != 14 or cslw != 22 or _FIB_COUNTS.get(version) != count or csw_new not in (0, 2, 5)
            or not extra + 2 + csw_new * 2 < cb_mac <= len(word)):
        raise BinaryError("invalid_input", "Invalid DOC file information block")

    # FibRgFcLcb97 field tables across all stories, commands, macro records,
    # template associations and variables. Controls do not need these records.
    for index in (16, 17, 18, 19, 20, 24, 25, 26, 32, 48, 57, 59, 60):
        length, = struct.unpack_from("<I", word, 154 + 8 * index + 4)
        if length:
            raise BinaryError("unsupported_feature", "DOC fields, commands, associations or variables")
    return "1Table" if flags & 0x0200 else "0Table"


def check_doc(data: bytes) -> None:
    """Validate a bounded snapshot before submitting it to the Word worker."""
    if len(data) > MAX_DOC_BYTES:
        raise BinaryError("unsupported_feature", "DOC exceeds 20 MiB")
    if not data.startswith(olefile.MAGIC):
        raise BinaryError("invalid_input", "Expected a binary Word compound file")
    try:
        with olefile.OleFileIO(io.BytesIO(data), raise_defects=olefile.DEFECT_INCORRECT) as ole:
            if len(data) % ole.sector_size:
                raise BinaryError("invalid_input", "Incomplete DOC sector")
            if ole.exists("EncryptedPackage"):
                raise BinaryError("unsupported_feature", "Encrypted Office package")
            if ole.get_type("WordDocument") != olefile.STGTY_STREAM:
                raise BinaryError("invalid_input", "Missing WordDocument stream")
            table = _check_fib(ole.openstream("WordDocument").read())
            if ole.get_type(table) != olefile.STGTY_STREAM or not ole.get_size(table):
                raise BinaryError("invalid_input", f"Missing or empty {table} stream")

            # Some writers leave an empty ObjectPool. Reject nested storage,
            # embedded objects, macros, ActiveX and any unrecognized streams.
            for path in ole.listdir(streams=False, storages=True):
                if len(path) != 1 or path[0].lower() != "objectpool":
                    raise BinaryError("unsupported_feature", "Unexpected DOC storage")
            for path in ole.listdir():
                if len(path) != 1 or path[0].lower() not in _STREAMS:
                    raise BinaryError("unsupported_feature", "Unexpected DOC stream")
                # Opening a stream follows its sector chain, including the
                # mini-FAT. Presence in the directory alone is insufficient.
                if path[0].lower() != "worddocument":
                    ole.openstream(path).close()
    except BinaryError:
        raise
    except Exception as exc:
        # olefile reports damaged sectors and malformed directory entries
        # through several exception classes. Never queue a partial read.
        raise BinaryError("invalid_input", "Malformed Word compound file") from exc
