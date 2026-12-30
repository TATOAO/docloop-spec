"""Exercise the worker on a temporary spool without loading Windows APIs or Word."""
from __future__ import annotations

import os
import runpy
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from pypdf import PdfWriter

from test_binary import compound_doc
from word_win import common

# Load a private copy so the stubbed worker cannot leak into other tests.
with patch.dict(sys.modules, {"msvcrt": Mock(), "pythoncom": Mock(),
                              "word_win.word": Mock(WordSession=Mock, WordJobError=RuntimeError)}):
    Worker = runpy.run_module("word_win.worker")["Worker"]


class BinaryWorkerTests(unittest.TestCase):
    def setUp(self):
        self.spool = Path(self.enterContext(tempfile.TemporaryDirectory()))
        with patch.dict(sys.modules, {"win32ts": None}):
            self.worker = Worker(self.spool, binary_doc=True)
        self.worker.inbox.mkdir()
        self.worker.jobs.mkdir()

    def test_changed_doc_cannot_receive_a_success_receipt(self):
        src = self.spool / "input.doc"
        src.write_bytes(compound_doc())
        digest = common.sha256_file(src)
        job = {"input_format": "doc", "input_sha256": digest, "params": {
            "document": {"path": str(src), "sha256": digest}, "options": {"x-word-win.input_format": "doc"},
        }}

        def render(path, pdf, view, deadline):
            with PdfWriter() as writer:
                writer.add_blank_page(width=640, height=400)
                writer.write(str(pdf))
            # Both files pass preflight. Only the digest distinguishes them.
            path.write_bytes(compound_doc(table="1Table", flags=0x200))
            return {"save_format": 0}

        self.worker.session.render.side_effect = render
        result = self.worker.handle(self.spool, job)
        self.worker.session.render.assert_called_once()
        self.assertEqual(result["status"], "error")
        self.assertEqual(result["error"]["code"], "invalid_input")
        self.assertNotIn("input_sha256", result)
        self.assertNotIn("input_format", result)

    def recheck_with_lock(self, denied):
        """Lock input.doc only after Word has exported it."""
        src = self.spool / "input.doc"
        src.write_bytes(compound_doc())
        digest = common.sha256_file(src)
        job = {"input_format": "doc", "input_sha256": digest, "params": {
            "document": {"path": str(src), "sha256": digest}, "options": {"x-word-win.input_format": "doc"},
        }}
        exported, attempts, open_file = [], [], Path.open

        def render(path, pdf, view, deadline):
            with PdfWriter() as writer:
                writer.add_blank_page(width=640, height=400)
                writer.write(str(pdf))
            exported.append(path)
            return {"save_format": 0}

        def locked_open(path, *args, **kwargs):
            if path == src and exported:
                attempts.append(path)
                if len(attempts) <= denied:
                    raise PermissionError("input locked")
            return open_file(path, *args, **kwargs)

        self.worker.session.render.side_effect = render
        with patch.object(Path, "open", locked_open), patch.object(time, "sleep", side_effect=[None] * 4):
            result = self.worker.handle(self.spool, job)
        self.worker.session.render.assert_called_once()
        return result, len(attempts)

    def test_transient_input_lock_after_export_keeps_the_result(self):
        result, attempts = self.recheck_with_lock(2)
        self.assertEqual((result["status"], attempts), ("ok", 3))

    def test_persistent_input_lock_does_not_blame_the_document(self):
        result, attempts = self.recheck_with_lock(100)
        self.assertEqual((result["status"], result["error"]["code"], attempts), ("error", "environment", 5))

    def finish_trial(self, denied):
        heartbeat = self.spool / "worker.json"
        unlink, attempts = Path.unlink, []

        def locked_unlink(path, **kwargs):
            if path == heartbeat:
                attempts.append(path)
                if len(attempts) <= denied:
                    raise PermissionError("heartbeat locked")
            return unlink(path, **kwargs)

        self.worker.serve = Mock()
        with patch.object(Path, "unlink", locked_unlink), patch.object(time, "sleep", side_effect=[None] * 4):
            self.worker.run()
        self.worker.session.close.assert_called_once_with()
        return len(attempts), heartbeat.exists()

    def test_trial_retries_heartbeat_removal(self):
        self.assertEqual(self.finish_trial(2), (3, False))

    def test_trial_closes_word_even_when_heartbeat_stays_locked(self):
        with self.assertLogs("word_win.worker", level="ERROR"):
            self.assertEqual(self.finish_trial(100), (5, True))

    def enqueue(self, name):
        directory = self.worker.jobs / name
        directory.mkdir()
        ticket = self.worker.inbox / f"{name}.json"
        common.write_json_atomic(ticket, {})
        return ticket, directory

    def publish_with_lock(self, denied, *, cancelled=False):
        ticket, directory = self.enqueue("first")
        if cancelled:
            (directory / "cancel").touch()
        replace, attempts = os.replace, []

        def locked_replace(src, dst):
            if Path(dst) == directory / "result.json":
                attempts.append(src)
                if len(attempts) <= denied:
                    raise PermissionError("result locked")
            replace(src, dst)

        self.worker.set(state="idle")
        self.worker.handle = Mock(return_value={"status": "ok"})
        with patch.object(os, "replace", locked_replace), patch.object(time, "sleep", side_effect=[None] * 4):
            self.assertTrue(self.worker.take(ticket))
        self.assertEqual(self.worker.handle.call_count, 0 if cancelled else 1)
        self.assertEqual(self.worker.state["state"], "idle")
        self.assertIsNone(self.worker.state["current_job"])
        self.assertFalse(list(directory.glob("*.tmp")))
        return directory, len(attempts)

    def test_transient_result_lock_retries_only_publication(self):
        directory, attempts = self.publish_with_lock(2)
        self.assertEqual(attempts, 3)
        self.assertEqual(common.read_json(directory / "result.json"), {"status": "ok"})
        self.assertFalse((directory / "result.error.json").exists())

    def check_failed_publication(self, *, cancelled=False):
        with self.assertLogs("word_win.worker", level="ERROR"):
            directory, attempts = self.publish_with_lock(100, cancelled=cancelled)
        self.assertEqual(attempts, 5)
        self.assertFalse((directory / "result.json").exists())
        failure = common.read_json(directory / "result.error.json")
        self.assertEqual((failure["status"], failure["error"]["code"]), ("error", "environment"))
        ticket, following = self.enqueue("next")
        self.assertTrue(self.worker.take(ticket))
        self.worker.handle.assert_called_with(following, {})
        self.assertEqual(common.read_json(following / "result.json"), {"status": "ok"})

    def test_persistent_result_lock_does_not_block_next_job(self):
        self.check_failed_publication()

    def test_cancelled_job_with_locked_result_does_not_stop_worker(self):
        self.check_failed_publication(cancelled=True)

    def test_unwritable_job_directory_does_not_stop_worker(self):
        ticket, directory = self.enqueue("full")
        self.worker.handle = Mock(return_value={"status": "ok"})
        with (self.assertLogs("word_win.worker", level="ERROR"),
              patch.object(common, "write_json_atomic", side_effect=OSError("disk full")) as write):
            self.assertTrue(self.worker.take(ticket))
        self.assertEqual([call.args[0].name for call in write.call_args_list], ["result.json", "result.error.json"])
        self.assertFalse(list(directory.glob("result*")))
        self.assertEqual(self.worker.state["state"], "idle")
        ticket, following = self.enqueue("next")
        self.assertTrue(self.worker.take(ticket))
        self.assertEqual(common.read_json(following / "result.json"), {"status": "ok"})
