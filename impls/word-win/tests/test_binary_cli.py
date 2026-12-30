"""Exercise the shim and real spool files without starting Word."""
from __future__ import annotations

import os
import shutil
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

from fixtures import package
from test_binary import compound_doc
from word_win import cli, common

FORMAT = "x-word-win.input_format"


class BinaryCliTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.enterContext(patch.dict(os.environ, DOCLOOP_WORD_SPOOL=str(self.root / "spool")))
        self.enterContext(patch.object(cli, "repo_commit", return_value=(None, False)))
        self.spool = common.spool_dir()
        self.doc = self.root / "fixture.doc"
        self.doc.write_bytes(compound_doc())
        self.docx = package(self.root / "control.docx", "")
        self.digest = common.sha256_file(self.doc)
        self.state = {"binary_doc": True}
        self.ack = {"input_format": "doc", "input_sha256": self.digest}

    def submit(self, document, options, *, sha256=None, expect_job=None):
        request = self.root / "request.json"
        out = Path(tempfile.mkdtemp(dir=self.root))
        original = document.read_bytes()
        ref = {"path": document.name}
        if sha256 is not None:
            ref["sha256"] = sha256
        common.write_json_atomic(request, {
            "schema": "docloop.request/1", "interface": "renderer", "method": "render", "id": "fixture",
            "params": {"document": ref, "outputs": ["pdf"], "options": options},
        })
        common.write_json_atomic(self.spool / "worker.json", dict(self.state, updated_epoch=time.time()))

        def take_ticket(_seconds):
            # Stand in for the worker when the shim first polls for a result.
            self.assertIsNotNone(expect_job, "rejected input was queued")
            ticket, = (self.spool / "inbox").glob("*.json")
            job = common.read_json(ticket)
            directory = self.spool / "jobs" / job["id"]
            ticket.rename(directory / "job.json")
            src, = directory.glob("input.*")
            self.assertEqual(src.name, "input." + expect_job)
            self.assertEqual(src.read_bytes(), original)
            if expect_job == "doc":
                self.assertEqual(job["input_format"], "doc")
                self.assertEqual(job["input_sha256"], self.digest)
            (directory / "document.pdf").write_bytes(b"%PDF-test")
            common.write_json_atomic(directory / "result.json", {
                "status": "ok", "page_count": 1, "view": {"revisions": "final", "comments": False},
                **self.ack,
            })

        with patch.object(cli.time, "sleep", side_effect=take_ticket) as poll:
            code = cli.run(request, out)
        self.assertEqual(poll.call_count, int(expect_job is not None))
        response = common.read_json(out / "response.json")
        self.assertEqual(cli.schema_errors("common.schema.json#/$defs/Response", response), [])
        self.assertEqual((out / "document.pdf").exists(), code == 0)
        if code == 0:
            self.assertEqual(cli.schema_errors("render.schema.json#/$defs/RenderResult", response["result"]), [])
            self.assertEqual(response["result"]["pdf"]["sha256"], common.sha256_file(out / "document.pdf"))
        if expect_job is None:
            self.assertFalse(list((self.spool / "inbox").iterdir()))
            self.assertFalse(list((self.spool / "jobs").iterdir()))
        return code, response

    def test_binary_preserves_bytes_and_records_format(self):
        for digest in [None, self.digest]:
            with self.subTest(digest=digest):
                code, response = self.submit(self.doc, {FORMAT: "doc"}, sha256=digest, expect_job="doc")
                self.assertEqual(code, 0)
                provenance = response["provenance"]
                self.assertEqual(provenance["host"][FORMAT], "doc")
                self.assertEqual(provenance["inputs"]["document"], "sha256:" + self.digest)

    def test_status_does_not_claim_a_new_trial_directory(self):
        new_spool = self.root / "trial"
        with patch.dict(os.environ, DOCLOOP_WORD_SPOOL=str(new_spool)):
            self.assertIsNone(cli.worker_state())
            self.assertFalse(new_spool.exists())

    def test_docx_still_works_with_legacy_worker(self):
        self.state = self.ack = {}
        for options in [{}, {FORMAT: "docx"}]:
            with self.subTest(options=options):
                code, response = self.submit(self.docx, options, expect_job="docx")
                self.assertEqual(code, 0)
                self.assertNotIn(FORMAT, response["provenance"]["host"])

    def test_binary_queues_the_checked_snapshot(self):
        def replace_after_preflight():
            self.doc.write_bytes(b"changed on disk")
            return {"fresh": True, "binary_doc": True}

        with patch.object(cli, "worker_state", replace_after_preflight):
            code, _ = self.submit(self.doc, {FORMAT: "doc"}, sha256=self.digest, expect_job="doc")
        self.assertEqual(code, 0)

    def test_reject_before_queue(self):
        for src, options, digest, reason in [
            (self.doc, {}, None, "invalid_input"),
            (self.doc, {FORMAT: "docx"}, None, "invalid_input"),
            (self.docx, {FORMAT: "doc"}, None, "invalid_input"),
            (self.doc, {FORMAT: "doc"}, "0" * 64, "invalid_input"),
            (self.docx, {FORMAT: "rtf"}, None, "invalid_request"),
            (self.docx, {FORMAT: ["doc"]}, None, "invalid_request"),
        ]:
            with self.subTest(src=src.name, options=options, digest=digest):
                code, response = self.submit(src, options, sha256=digest)
                self.assertEqual((code, response["error"]["code"]), (2, reason))

    def test_worker_must_opt_in(self):
        for state in [{}, {"binary_doc": False}, {"binary_doc": "true"}]:
            with self.subTest(state=state):
                self.state = state
                code, response = self.submit(self.doc, {FORMAT: "doc"})
                self.assertEqual((code, response["error"]["code"]), (1, "environment"))

    def test_unsupported_binary_never_reaches_worker(self):
        self.doc.write_bytes(compound_doc(flags=0x100))  # encrypted
        code, response = self.submit(self.doc, {FORMAT: "doc"})
        self.assertEqual((code, response["error"]["code"]), (3, "unsupported_feature"))

    def test_worker_must_confirm_binary_and_digest(self):
        for ack in [{}, {"input_format": "doc"}, {"input_sha256": self.digest},
                    {"input_format": "docx", "input_sha256": self.digest},
                    {"input_format": "doc", "input_sha256": "0" * 64}]:
            with self.subTest(ack=ack):
                self.ack = ack
                code, response = self.submit(self.doc, {FORMAT: "doc"}, expect_job="doc")
                self.assertEqual((code, response["error"]["code"]), (1, "internal"))
                self.assertEqual(response["status"], "error")
                self.assertIsNone(response["result"])

    def submit_with_result_lock(self, *, denied_reads=0, publish_failed=False):
        request, out = self.root / "request.json", self.root / "out"
        common.write_json_atomic(request, {
            "schema": "docloop.request/1", "interface": "renderer", "method": "render", "id": "locked",
            "params": {"document": {"path": self.doc.name}, "outputs": ["pdf"], "options": {FORMAT: "doc"}},
        })
        common.write_json_atomic(self.spool / "worker.json", dict(self.state, updated_epoch=time.time()))
        replace, read_text = os.replace, Path.read_text
        submitted, reads = [], []

        def publish(src, dst):
            replace(src, dst)
            ticket = Path(dst)
            if ticket.parent != self.spool / "inbox":
                return
            # Finish the job as soon as its ticket becomes visible.
            submitted.append(ticket.stem)
            self.assertEqual(len(submitted), 1, "the shim submitted the job twice")
            directory = self.spool / "jobs" / ticket.stem
            ticket.rename(directory / "job.json")
            (directory / "document.pdf").write_bytes(b"%PDF-test")
            if publish_failed:
                common.write_json_atomic(directory / "result.error.json", {
                    "status": "error", "error": {"code": "environment", "message": "Cannot publish result"},
                })
            else:
                common.write_json_atomic(directory / "result.json", {
                    "status": "ok", "page_count": 1, "view": {"revisions": "final", "comments": False},
                    **self.ack,
                })

        def locked_read(path, *args, **kwargs):
            if path.name == "result.json" and path.is_file():
                reads.append(path)
                if denied_reads is None or len(reads) <= denied_reads:
                    raise PermissionError("result locked")
            return read_text(path, *args, **kwargs)

        # A published error must be consumed immediately. Never wait for a real job timeout.
        delays = [None] * (0 if publish_failed else 4) + [AssertionError("too many retry delays")]
        with (
            patch.object(os, "replace", publish),
            patch.object(Path, "read_text", locked_read),
            patch.object(time, "sleep", side_effect=delays),
        ):
            code = cli.run(request, out)
        job_id, = submitted
        self.assertTrue(all(path.parent.name == job_id for path in reads))
        response = common.read_json(out / "response.json")
        self.assertEqual(cli.schema_errors("common.schema.json#/$defs/Response", response), [])
        self.assertEqual((out / "document.pdf").exists(), code == 0)
        if code:
            self.assertEqual((code, response["status"], response["error"]["code"]), (1, "error", "environment"))
            self.assertEqual(response["error"]["details"]["job"], job_id)
        return response, len(reads)

    def test_transient_result_lock_retries_only_the_read(self):
        response, reads = self.submit_with_result_lock(denied_reads=2)
        self.assertEqual((response["status"], reads), ("ok", 3))

    def test_persistent_result_lock_reports_job_after_four_retries(self):
        response, reads = self.submit_with_result_lock(denied_reads=None)
        self.assertEqual((response["status"], reads), ("error", 5))

    def test_worker_publication_error_ends_wait(self):
        response, reads = self.submit_with_result_lock(publish_failed=True)
        self.assertEqual((response["error"]["message"], reads), ("Cannot publish result", 0))

    def submit_with_pdf_lock(self, denied):
        copyfile, attempts = shutil.copyfile, []

        def locked_copy(src, dst, **kwargs):
            if Path(src).name == "document.pdf":
                attempts.append(src)
                if len(attempts) <= denied:
                    Path(dst).write_bytes(b"partial")
                    raise PermissionError("PDF locked")
            return copyfile(src, dst, **kwargs)

        with patch.object(shutil, "copyfile", locked_copy):
            response, _ = self.submit_with_result_lock()
        return response, len(attempts)

    def test_transient_pdf_lock_retries_only_the_copy(self):
        response, attempts = self.submit_with_pdf_lock(2)
        self.assertEqual((response["status"], attempts), ("ok", 3))

    def test_persistent_pdf_lock_reports_job_and_keeps_the_export(self):
        response, attempts = self.submit_with_pdf_lock(100)
        self.assertEqual((response["error"]["code"], attempts), ("environment", 5))
        self.assertTrue((self.spool / "jobs" / response["error"]["details"]["job"] / "document.pdf").is_file())

    def test_transient_heartbeat_lock_does_not_hide_the_worker(self):
        common.write_json_atomic(self.spool / "worker.json", dict(self.state, updated_epoch=time.time()))
        read_text, attempts = Path.read_text, []

        def locked_read(path, *args, **kwargs):
            attempts.append(path)
            if len(attempts) <= 2:
                raise PermissionError("heartbeat locked")
            return read_text(path, *args, **kwargs)

        with patch.object(Path, "read_text", locked_read), patch.object(time, "sleep"):
            self.assertTrue(cli.worker_state()["fresh"])
        self.assertEqual(len(attempts), 3)

    def test_error_receipt_cannot_publish_success_or_an_incomplete_error(self):
        directory = self.spool / "jobs" / "failed"
        directory.mkdir()
        for receipt in ([], {"status": "ok"}, {"status": "error", "error": {}}):
            with self.subTest(receipt=receipt):
                common.write_json_atomic(directory / "result.error.json", receipt)
                with self.assertRaises(cli.Failure) as failure:
                    cli.wait_for_result(directory, give_up=time.monotonic() + 1)
                self.assertEqual(failure.exception.code, "internal")
                self.assertEqual(failure.exception.details["job"], directory.name)

    def test_result_read_stops_without_retry_near_deadline_or_on_other_io_error(self):
        directory = self.spool / "jobs" / "example"
        directory.mkdir()
        (directory / "result.json").write_text("{}", encoding="utf-8")
        for error, remaining in [(PermissionError("locked"), 0.025), (OSError("read failed"), 30)]:
            with (
                self.subTest(error=error, remaining=remaining),
                patch.object(time, "monotonic", return_value=100),
                patch.object(time, "sleep", side_effect=AssertionError("unexpected retry delay")),
                patch.object(Path, "read_text", side_effect=error) as read,
            ):
                with self.assertRaises(cli.Failure) as failure:
                    cli.wait_for_result(directory, give_up=100 + remaining)
                read.assert_called_once()
                self.assertEqual(failure.exception.code, "environment")
                self.assertEqual(failure.exception.details["job"], directory.name)
