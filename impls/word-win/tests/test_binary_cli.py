"""Exercise the shim and real spool files without starting Word."""
from __future__ import annotations

import os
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
