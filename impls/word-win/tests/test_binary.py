"""Portable DOC preflight checks. The synthetic containers never go to Word."""
from __future__ import annotations

import hashlib
import struct
import tempfile
import unittest
from pathlib import Path

import olefile

from word_win.binary import MAX_DOC_BYTES, BinaryError, check_doc, worker_input


def compound_doc(*, table="0Table", flags=0, empty_table=False, storage=None, embedded=False,
                 word="WordDocument", signature=0xA5EC, version=0xC1, csw=14, count=93,
                 new_version=None, descriptor=None) -> bytes:
    """CFB v3 with two regular 4096-byte streams and a Word 97 FIB."""
    end, free = olefile.ENDOFCHAIN, olefile.FREESECT
    header = bytearray(512)
    header[:8] = olefile.MAGIC
    struct.pack_into("<5H", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<9I", header, 40, 0, 1, 1, 0, 4096, end, 0, end, 0)
    struct.pack_into("<109I", header, 76, 0, *([free] * 108))
    # Sector 0 holds the FAT, 1–2 the directory, 3–10 WordDocument and 11–18 the table.
    sectors = [olefile.FATSECT, 2, end, *range(4, 11), end, *range(12, 19), end]
    fat = struct.pack("<128I", *sectors, *([free] * (128 - len(sectors))))
    directory = bytearray(1024)

    def entry(index, name, kind, first, size, *, child=free, left=free, right=free, color=1):
        offset = 128 * index
        label = (name + "\0").encode("utf-16le")
        struct.pack_into("<64sHBBIII", directory, offset, label, len(label), kind, color, left, right, child)
        struct.pack_into("<IQ", directory, offset + 116, first, size)

    entry(0, "Root Entry", olefile.STGTY_ROOT, end, 0, child=2)
    entries = [(word, olefile.STGTY_STREAM, 3, 4096),
               (table, olefile.STGTY_STREAM, end if empty_table else 11, 0 if empty_table else 4096)]
    if storage:
        entries.append((storage, olefile.STGTY_STORAGE, 0, 0))
    if embedded:
        entry(4, "Contents", olefile.STGTY_STREAM, end, 0)
    entries.sort(key=lambda item: (len(item[0]), item[0].upper()))
    for i, item in enumerate(entries, 1):
        child = 4 if embedded and item[0] == storage else free
        entry(i, *item, child=child, left=1 if i == 2 else free,
              right=3 if i == 2 and storage else free, color=int(i == 2))

    fib = bytearray(4096)
    struct.pack_into("<HH6xH", fib, 0, signature, version, flags)
    struct.pack_into("<H", fib, 32, csw)
    struct.pack_into("<HI", fib, 62, 22, len(fib))
    struct.pack_into("<H", fib, 152, count)
    if new_version is not None:
        struct.pack_into("<HH", fib, 154 + count * 8, 2, new_version)
    if descriptor is not None:
        struct.pack_into("<II", fib, 154 + descriptor * 8, 0, 16)
    return bytes(header + fat + directory + fib + bytes(4096))


class BinaryTests(unittest.TestCase):
    def rejected(self, data, code):
        with self.assertRaises(BinaryError) as failure:
            check_doc(data)
        self.assertEqual(failure.exception.code, code)
        self.assertTrue(failure.exception.message)

    def test_table_selected_by_fib(self):
        for table, flag in [("0Table", 0), ("1Table", 0x200)]:
            with self.subTest(table=table):
                self.assertIsNone(check_doc(compound_doc(table=table, flags=flag)))
                self.rejected(compound_doc(table=table, flags=flag ^ 0x200), "invalid_input")
                self.rejected(compound_doc(table=table, flags=flag, empty_table=True), "invalid_input")

    def test_effective_fib_version(self):
        self.assertIsNone(check_doc(compound_doc(version=0x101, count=136)))
        self.assertIsNone(check_doc(compound_doc(new_version=0x10C, count=164)))
        self.rejected(compound_doc(new_version=0x10C, count=93), "invalid_input")

    def test_bad_container(self):
        good = compound_doc()
        for data in [b"", b"{\\rtf1}", b"PK\x03\x04", olefile.MAGIC, good[:-512], good[:-1], good + b"\0"]:
            with self.subTest(size=len(data)):
                self.rejected(data, "invalid_input")

    def test_missing_or_invalid_fib(self):
        for change in [dict(word="Workbook"), dict(signature=0), dict(csw=0), dict(count=0), dict(count=0xFFFF)]:
            with self.subTest(**change):
                self.rejected(compound_doc(**change), "invalid_input")

    def test_unsupported_documents(self):
        for change in [dict(version=0x65), dict(version=0xFFFF), dict(flags=1),
                       dict(flags=0x100), dict(flags=0x8000)]:
            with self.subTest(**change):
                self.rejected(compound_doc(**change), "unsupported_feature")

    def test_storage(self):
        self.assertIsNone(check_doc(compound_doc(storage="ObjectPool")))
        self.rejected(compound_doc(storage="ObjectPool", embedded=True), "unsupported_feature")
        for name in ["vBa", "Macros", "ActiveX", "Unknown"]:
            with self.subTest(storage=name):
                self.rejected(compound_doc(storage=name), "unsupported_feature")

    def test_field_command_and_association_descriptors(self):
        for descriptor in (16, 24, 32, 48, 57, 59, 60):
            with self.subTest(descriptor=descriptor):
                self.rejected(compound_doc(descriptor=descriptor), "unsupported_feature")

    def test_size_limit(self):
        self.assertEqual(MAX_DOC_BYTES, 20 * 1024 * 1024)
        self.rejected(compound_doc().ljust(MAX_DOC_BYTES + 1, b"\0"), "unsupported_feature")


class WorkerInputTests(unittest.TestCase):
    def setUp(self):
        self.path = Path(self.enterContext(tempfile.TemporaryDirectory()))
        data = compound_doc()
        (self.path / "input.doc").write_bytes(data)
        self.digest = hashlib.sha256(data).hexdigest()
        self.job = {"params": {"options": {"x-word-win.input_format": "doc"},
                               "document": {"path": "../unused", "sha256": self.digest}},
                    "input_format": "doc", "input_sha256": self.digest}

    def test_fixed_paths_and_receipt(self):
        self.assertEqual(worker_input(self.path, {"params": {}}, False), (self.path / "input.docx", {}))
        self.assertEqual(worker_input(self.path, self.job, True),
                         (self.path / "input.doc", {"input_format": "doc", "input_sha256": self.digest}))

    def test_trial_only(self):
        with self.assertRaises(BinaryError) as failure:
            worker_input(self.path, self.job, False)
        self.assertEqual(failure.exception.code, "environment")
        for fmt in ("docx", "../other", None):
            with self.subTest(fmt=fmt), self.assertRaises(BinaryError):
                worker_input(self.path, dict(self.job, input_format=fmt), True)

    def test_recheck_snapshot_and_request(self):
        with self.assertRaises(BinaryError):
            worker_input(self.path, dict(self.job, input_sha256="0" * 64), True)
        self.job["params"]["document"]["sha256"] = "0" * 64
        with self.assertRaises(BinaryError):
            worker_input(self.path, self.job, True)
        del self.job["params"]["document"]["sha256"]
        for data in (compound_doc(table="1Table", flags=0x200), b"damaged"):
            with self.subTest(size=len(data)), self.assertRaises(BinaryError):
                (self.path / "input.doc").write_bytes(data)
                worker_input(self.path, self.job, True)
