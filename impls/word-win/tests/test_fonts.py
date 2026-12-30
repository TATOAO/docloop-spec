"""Font changes around an export, with fake font folders and a fake Word. Runs anywhere.

  uv run python -m unittest discover -s tests -p "test_*.py"
"""
from __future__ import annotations

import hashlib
import io
import os
import runpy
import struct
import sys
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import Mock, patch

from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
# Imported by full name first: another test file may have loaded and dropped its own copies of these.
import word_win.fontset, word_win.fontwatch  # noqa: E401, E402
from word_win import cli, common, fontset, fontwatch, pdffonts  # noqa: E402

# A private copy of the worker, with stand-ins for the Windows modules.
with patch.dict(sys.modules, {"msvcrt": Mock(), "pythoncom": Mock(),
                              "word_win.word": Mock(WordSession=Mock, WordJobError=RuntimeError)}):
    Worker = runpy.run_module("word_win.worker")["Worker"]

SETTLE = 0.6  # long enough to tell a wait from a slow test machine


def docx(fonts=("Arial",), text="plain") -> bytes:
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as package:
        package.writestr("[Content_Types].xml", "<Types/>")
        package.writestr("word/document.xml", "<w:document>" + "".join(
            f'<w:rFonts w:ascii="{f}"/>' for f in fonts) + f"<w:t>{text}</w:t></w:document>")
    return data.getvalue()


def sfnt(version: str, revision: float) -> bytes:
    text = version.encode("utf-16-be")
    head = struct.pack(">Ii", 0x10000, round(revision * 65536)) + b"\0" * 46
    name = struct.pack(">HHH", 0, 1, 18) + struct.pack(">HHHHHH", 3, 1, 0x409, 5, len(text), 0) + text
    start = 12 + 32
    return (struct.pack(">IHHHH", 0x10000, 2, 0, 0, 0) + struct.pack(">4sIII", b"head", 0, start, len(head))
            + struct.pack(">4sIII", b"name", 0, start + len(head), len(name)) + head + name)


def write_pdf(path: Path, fonts=(("ABCDEF+Arial", "Version 7.03", 7.03),)) -> None:
    writer = PdfWriter()
    writer.add_blank_page(width=100, height=100)
    for name, version, revision in fonts:
        descriptor = DictionaryObject({NameObject("/Type"): NameObject("/FontDescriptor"),
                                       NameObject("/FontName"): NameObject("/" + name)})
        if version:
            program = DecodedStreamObject()
            program.set_data(sfnt(version, revision))
            descriptor[NameObject("/FontFile2")] = writer._add_object(program)
        writer._add_object(descriptor)
    writer.write(str(path))


def expected_id(*contents: bytes) -> str:
    digests = sorted(hashlib.sha256(c).hexdigest() for c in contents)
    return "sha256:" + hashlib.sha256("\n".join(digests).encode()).hexdigest()


class FontCase(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.system = self.root / "win" / "Fonts"
        self.system.mkdir(parents=True)
        (self.system / "arial.ttf").write_bytes(b"arial")
        self.cloud = self.root / "local" / "Microsoft" / "FontCache" / "4" / "CloudFonts"
        self.enterContext(patch.dict(os.environ, {"WINDIR": str(self.root / "win"),
                                                  "LOCALAPPDATA": str(self.root / "local")}))

    def download(self, family="MingLiU", number="43296341670", data=b"mingliu") -> Path:
        path = self.cloud / family / f"{number}.ttf"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
        return path


class FontsetTest(FontCase):
    def test_no_cloud_folder_keeps_the_old_id(self):
        self.assertEqual(fontset.system_fontset(self.root / "cache")["id"], expected_id(b"arial"))

    def test_cloud_fonts_join_the_same_formula(self):
        self.download()
        self.download("Aptos", "1", b"aptos")
        self.download("Aptos", "2", b"aptos bold")
        (self.cloud / "Aptos" / "3.tmp").write_bytes(b"not a font")
        found = fontset.system_fontset(self.root / "cache")
        self.assertEqual(found["id"], expected_id(b"arial", b"mingliu", b"aptos", b"aptos bold"))
        self.assertEqual(cli.schema_errors("common.schema.json#/$defs/Fontset", found), [])

    def test_id_is_a_content_hash(self):
        first = fontset.system_fontset(self.root / "cache")["id"]
        os.utime(self.system / "arial.ttf", (1, 1))
        self.assertEqual(fontset.system_fontset(self.root / "cache")["id"], first)

    def test_vanishing_file_is_skipped_by_the_check(self):
        gone = self.download()
        stat = Path.stat

        def vanish(path, **kwargs):
            if path == gone:
                raise FileNotFoundError(path)
            return stat(path, **kwargs)

        with patch.object(Path, "stat", vanish):
            self.assertEqual(len(fontset.font_stamp()), 1)

    def test_file_that_vanishes_before_hashing_is_unsettled(self):
        gone = self.download()
        stamp = fontset.font_stamp()
        gone.unlink()
        with self.assertRaises(fontset.FontsUnsettled):
            fontset.system_fontset(self.root / "cache", stamp)

    def test_locked_file_is_unsettled_then_read_when_free(self):
        self.download()
        watch = fontwatch.FontWatch(self.root / "cache", poll_s=0.01)
        real, denied = common.sha256_file, []

        def locked(path):
            if len(denied) < 3 and "CloudFonts" in str(path):
                denied.append(path)
                raise PermissionError("locked")
            return real(path)

        with patch.object(fontset, "sha256_file", locked):
            found = watch.refresh(0, time.monotonic() + 5)
        self.assertEqual((found["id"], len(denied)), (expected_id(b"arial", b"mingliu"), 3))

        with patch.object(fontset, "sha256_file", side_effect=PermissionError("locked")):
            os.utime(self.system / "arial.ttf", (1, 1))
            with self.assertRaisesRegex(fontset.FontsUnsettled, "locked"):
                watch.refresh(0, time.monotonic() + 0.05)

    def test_unchanged_fonts_are_not_read_again(self):
        watch = fontwatch.FontWatch(self.root / "cache")
        watch.refresh(0, time.monotonic() + 5)
        with patch.object(fontset, "sha256_file", side_effect=AssertionError("read a font")):
            self.assertFalse(watch.changed())
            self.download()
            self.assertTrue(watch.changed())

    def test_check_of_350_fonts_is_fast(self):
        for i in range(350):
            (self.system / f"{i}.ttf").write_bytes(b"x")
        start = time.monotonic()
        fontset.font_stamp()
        self.assertLess(time.monotonic() - start, 0.5)


class ExportTest(FontCase):
    def setUp(self):
        super().setUp()
        self.spool = self.root / "spool"
        self.spool.mkdir()
        with patch.dict(sys.modules, {"win32ts": None}):
            self.worker = Worker(self.spool)
        self.worker.fonts.settle_s, self.worker.fonts.poll_s = SETTLE, 0.02
        self.worker.session.build = "16.0.test"
        self.worker.session.render.side_effect = self.render
        self.worker.adopt_fonts(self.worker.fonts.refresh(0, time.monotonic() + 5))
        self.old = expected_id(b"arial")
        self.exports = 0
        self.during = lambda number: None  # what happens while export `number` runs
        self.pdf_fonts = (("ABCDEF+Arial", "Version 7.03", 7.03),)
        self.fonts_at_export = []
        self.timers = []
        self.addCleanup(lambda: [t.join() for t in self.timers])

    def render(self, src, pdf, view, deadline_s):
        self.exports += 1
        self.deadline_s = deadline_s
        self.fonts_at_export.append(len(fontset.font_stamp()))
        self.during(self.exports)
        write_pdf(pdf, self.pdf_fonts)
        return {}

    def later(self, seconds, action):
        self.timers.append(threading.Timer(seconds, action))
        self.timers[-1].start()

    def job(self, name="j1", document=None, **extra):
        job_dir = self.spool / "jobs" / name
        job_dir.mkdir(parents=True)
        (job_dir / "input.docx").write_bytes(document or docx())
        start = time.monotonic()
        result = self.worker.handle(job_dir, {"params": {}, **extra})
        self.seconds = time.monotonic() - start
        self.pdf = job_dir / "document.pdf"
        return result

    def codes(self, result):
        return [w["code"] for w in result["warnings"]]

    def test_download_during_the_export_is_exported_again_by_a_new_word(self):
        self.during = lambda n: self.download() if n == 1 else None
        result = self.job()
        self.assertEqual((result["status"], result["fontset"]), ("ok", expected_id(b"arial", b"mingliu")))
        self.assertEqual(self.fonts_at_export, [1, 2])
        self.worker.session.reset.assert_called_once_with()
        self.assertIn("x-word-win.fonts_changed", self.codes(result))
        self.assertEqual(self.worker.state["fontset"], result["fontset"])
        self.assertEqual(common.read_json(self.spool / "fontset.json")["id"], result["fontset"])

    def test_download_just_after_the_export_is_caught_by_the_wait(self):
        self.during = lambda n: self.later(SETTLE / 2, self.download) if n == 1 else None
        result = self.job(document=docx(["MingLiU"]))
        self.assertEqual((result["fontset"], self.exports), (expected_id(b"arial", b"mingliu"), 2))

    def test_download_after_the_wait_leaves_a_true_id_and_changes_the_next_job(self):
        first = self.job()
        self.assertEqual((first["status"], first["fontset"]), ("ok", self.old))  # drawn without the font
        self.download()
        second = self.job("j2")
        self.assertEqual((second["fontset"], self.exports), (expected_id(b"arial", b"mingliu"), 2))
        self.worker.session.reset.assert_called_once_with()  # the old Word may not know the font

    def test_no_download_waits_once_then_costs_almost_nothing(self):
        first = self.job()
        self.assertEqual((first["fontset"], self.exports), (self.old, 1))
        self.assertGreaterEqual(self.seconds, SETTLE)
        with patch.object(fontset, "sha256_file", side_effect=AssertionError("read a font")):
            self.job("j2", docx(text="other words"))
            self.assertLess(self.seconds, SETTLE)
        self.worker.session.reset.assert_not_called()

    def test_new_font_name_script_or_face_waits_again(self):
        self.job()
        self.job("j2", docx(["MingLiU"]))
        self.assertGreaterEqual(self.seconds, SETTLE)
        self.job("j3", docx(text="ひらがな"))
        self.assertGreaterEqual(self.seconds, SETTLE)
        self.pdf_fonts = (("ABCDEF+Aptos,Bold", "", 0),)
        self.job("j4")
        self.assertGreaterEqual(self.seconds, SETTLE)
        self.job("j5")
        self.assertLess(self.seconds, SETTLE)

    def test_file_still_being_written_is_not_hashed_half(self):
        def start(number):
            if number == 1:
                path = self.download(data=b"ming")
                self.later(SETTLE / 2, lambda: path.write_bytes(b"mingliu"))
        self.during = start
        result = self.job()
        self.assertEqual((result["fontset"], self.exports), (expected_id(b"arial", b"mingliu"), 2))

    def test_font_that_vanishes_again(self):
        def flicker(number):
            if number == 1:
                self.later(SETTLE / 2, self.download().unlink)
        self.during = flicker
        result = self.job()
        self.assertEqual((result["status"], result["fontset"], self.exports), ("ok", self.old, 2))

    def test_attempts_exhausted_gives_a_typed_error_and_no_pdf(self):
        self.during = lambda n: self.download(number=str(n), data=str(n).encode())
        result = self.job()
        self.assertEqual((result["status"], result["error"]["code"]), ("error", "environment"))
        self.assertEqual(result["error"]["details"]["reason"], "fonts_unsettled")
        self.assertEqual((self.exports, len(result["error"]["details"]["discarded_under"])), (3, 3))
        self.assertNotIn("fontset", result)
        self.assertFalse(self.pdf.exists())

    def test_fonts_that_never_settle_stop_in_time(self):
        self.during = lambda n: self.download()
        with patch.object(fontwatch, "EXTRA_S", 1.0), \
                patch.object(fontset, "sha256_file", side_effect=PermissionError("locked")):
            result = self.job(deadline_ms=200)
        self.assertEqual(result["error"]["details"]["reason"], "fonts_unsettled")
        self.assertLess(self.seconds, 3)
        self.assertFalse(self.pdf.exists())

    def test_repeated_export_keeps_the_deadline(self):
        self.during = lambda n: self.download() if n == 1 else None
        self.job(deadline_ms=5000)
        self.assertLessEqual(self.deadline_s, 5)

    def test_time_spent_waiting_shortens_the_first_export(self):
        self.download()  # before the job, so the job starts with a wait
        with patch.object(fontwatch, "EXTRA_S", 1.0):
            result = self.job(deadline_ms=2000)
        self.assertEqual(result["status"], "ok")
        # 3 s in all, minus the wait before (SETTLE) and the one kept for afterwards
        self.assertLessEqual(self.deadline_s, 3 - 2 * SETTLE)

    def test_good_export_is_kept_when_reading_it_used_up_the_time(self):
        read = pdffonts.read

        def slow_read(path):
            time.sleep(1)
            return read(path)

        with patch.object(fontwatch, "EXTRA_S", 0.7), patch.object(pdffonts, "read", slow_read):
            self.assertEqual(self.job(deadline_ms=100)["status"], "ok")
        self.assertEqual(self.exports, 1)
        self.job("j2")
        self.assertGreaterEqual(self.seconds, SETTLE)  # the wait that was cut short is made up for

    def test_cancelled_job_is_not_exported_again(self):
        def cancel(number):
            self.download(number=str(number))
            (self.spool / "jobs" / "j1" / "cancel").touch()
        self.during = cancel
        result = self.job()
        self.assertEqual((self.exports, result["error"]["code"]), (1, "timeout"))
        self.assertFalse(self.pdf.exists())

    def test_cancel_while_waiting_for_fonts_stops_before_the_export(self):
        self.download()
        self.later(SETTLE / 2, (self.spool / "jobs" / "j1" / "cancel").touch)
        self.assertEqual(self.job()["error"]["code"], "timeout")
        self.assertEqual(self.exports, 0)

    def test_new_time_with_the_same_content_is_no_change(self):
        self.during = lambda n: os.utime(self.system / "arial.ttf", (n, n))
        result = self.job()
        self.assertEqual((result["status"], result["fontset"], self.exports), ("ok", self.old, 1))
        self.assertNotIn("x-word-win.fonts_changed", self.codes(result))
        self.worker.session.reset.assert_not_called()

    def test_new_content_of_the_same_size_is_a_change(self):
        self.during = lambda n: (self.system / "arial.ttf").write_bytes(b"ARIAL")
        self.assertEqual((self.job()["fontset"], self.exports), (expected_id(b"ARIAL"), 2))

    def test_linked_font_counts(self):
        target = self.root / "elsewhere.ttf"
        target.write_bytes(b"linked")
        (self.system / "link.ttf").symlink_to(target)
        self.assertEqual(self.job()["fontset"], expected_id(b"arial", b"linked"))

    def test_word_error_is_passed_on(self):
        self.worker.session.render.side_effect = RuntimeError()
        self.worker.export_once = Mock(return_value={"status": "error", "error": {"code": "timeout", "message": "t"}})
        self.assertEqual(self.job()["error"]["code"], "timeout")
        self.worker.export_once.assert_called_once()

    def test_unreadable_document_waits_once_per_content(self):
        self.job(document=b"not a zip")
        self.assertGreaterEqual(self.seconds, SETTLE)
        self.job("j2", b"not a zip")
        self.assertLess(self.seconds, SETTLE)

    def test_idle_worker_publishes_a_late_font_and_restarts_word_for_the_next_job(self):
        self.job()
        self.download()
        self.worker.check_idle_fonts()
        self.assertEqual(self.worker.state["fontset"], expected_id(b"arial", b"mingliu"))
        self.worker.session.reset.assert_not_called()  # COM belongs to the main thread
        result = self.job("j2")
        self.assertEqual((result["fontset"], self.exports), (self.worker.state["fontset"], 2))
        self.worker.session.reset.assert_called_once_with()

    def test_idle_check_never_runs_inside_a_job(self):
        self.during = lambda n: (self.download(), self.worker.check_idle_fonts()) if n == 1 else None
        self.assertEqual(self.job()["fontset"], expected_id(b"arial", b"mingliu"))
        self.assertEqual(self.exports, 2)

    def test_idle_check_survives_an_unreadable_font(self):
        self.download()
        with patch.object(fontset, "sha256_file", side_effect=PermissionError("locked")), \
                patch.object(time, "monotonic", side_effect=range(0, 10_000, 4)):
            self.worker.check_idle_fonts()
        self.assertIn("locked", self.worker.state["fontset_error"])
        self.worker.check_idle_fonts()
        self.assertIsNone(self.worker.state["fontset_error"])

    def test_worker_starts_when_a_locked_font_is_free_again(self):
        self.download()
        with patch.dict(sys.modules, {"win32ts": None}):
            worker = Worker(self.spool)
        refresh, tries = worker.fonts.refresh, []

        def first_locked(quiet_s, until):
            tries.append(1)
            if len(tries) == 1:
                raise fontset.FontsUnsettled("locked")
            return refresh(0, until)

        with patch.object(worker.fonts, "refresh", first_locked):
            worker.hash_fonts()
        self.assertEqual((worker.fontset_id, len(tries)), (expected_id(b"arial", b"mingliu"), 2))

    def test_embedded_fonts_are_recorded(self):
        self.pdf_fonts = (("BCDEEE+FangSong", "Version 5.03", 5.03), ("BCDFEE+FangSong", "Version 2.00", 2.0),
                          ("BCDGEE+FangSong", "Version 5.03", 5.03), ("Courier", "", 0))
        self.assertEqual(self.job()["embedded_fonts"], [
            {"name": "Courier", "embedded": False},
            {"name": "FangSong", "embedded": True, "revision": 2.0, "version": "Version 2.00"},
            {"name": "FangSong", "embedded": True, "revision": 5.03, "version": "Version 5.03"}])


class ResponseTest(FontCase):
    def respond(self, result):
        """Run the shim against a worker that answers every job with `result`."""
        spool, out = self.root / "spool", self.root / "out"
        source = self.root / "in.docx"
        source.write_bytes(docx())
        request = self.root / "request.json"
        common.write_json_atomic(request, {"schema": "docloop.request/1", "id": "r", "interface": "renderer",
                                           "method": "render", "params": {"document": {"path": str(source)},
                                                                          "outputs": ["pdf"]}})
        write = common.write_json_atomic

        def answer(path, obj):
            write(path, obj)
            if Path(path).parent.name == "inbox":
                job_dir = spool / "jobs" / Path(path).stem
                write_pdf(job_dir / "document.pdf")
                write(job_dir / "result.json", result)

        with patch.dict(os.environ, {"DOCLOOP_WORD_SPOOL": str(spool)}):
            common.spool_dir()
            write(spool / "worker.json", {"state": "idle", "updated_epoch": time.time()})
            with patch.object(common, "write_json_atomic", answer):
                code = cli.run(request, out)
        response = common.read_json(out / "response.json")
        self.assertEqual(cli.schema_errors("common.schema.json#/$defs/Response", response), [])
        return code, response, out

    def test_fonts_reach_the_provenance(self):
        fonts = [{"name": "Arial", "embedded": True, "revision": 7.03, "version": "Version 7.03"}]
        code, response, _ = self.respond({
            "status": "ok", "word_build": "16", "fontset": expected_id(b"a"), "embedded_fonts": fonts,
            "page_count": 1, "view": {"revisions": "final", "comments": False}, "warnings": [
                {"code": "x-word-win.fonts_changed", "message": "m", "details": {}}]})
        self.assertEqual((code, response["provenance"]["x-word-win.embedded_fonts"]), (0, fonts))

    def test_unsettled_fonts_are_an_environment_error_without_pdf(self):
        code, response, out = self.respond({"status": "error", "error": {
            "code": "environment", "message": "m", "details": {"reason": "fonts_unsettled"}}})
        self.assertEqual((code, response["error"]["details"]["reason"]), (1, "fonts_unsettled"))
        self.assertNotIn("fontset", response["provenance"])
        self.assertFalse((out / "document.pdf").exists())


class PdfFontsTest(unittest.TestCase):
    def test_broken_pdf_and_font_do_not_raise(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "x.pdf"
            path.write_bytes(b"%PDF-1.7 broken")
            fonts, problem = pdffonts.read(path)
        self.assertEqual(fonts, [])
        self.assertIn("could not read", problem)
        self.assertEqual(pdffonts.sfnt_version(b"\0\1\0\0\0\x09"), {})


if __name__ == "__main__":
    unittest.main()
