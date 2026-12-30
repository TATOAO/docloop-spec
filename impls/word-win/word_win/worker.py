"""Resident worker: runs in the interactive desktop session and executes queued jobs.

Spool layout (under %LOCALAPPDATA%\\docloop\\word-win, or DOCLOOP_WORD_SPOOL):
  inbox/<id>.json      job submitted by the shim (written atomically)
  jobs/<id>/           input.docx or input.doc, job.json (claimed), outputs, result.json
  worker.json          heartbeat
  worker.log           log
"""
from __future__ import annotations

import argparse
import io
import logging
import logging.handlers
import msvcrt
import os
import sys
import threading
import time
from pathlib import Path

import pythoncom
from pypdf import PdfReader, PdfWriter

from . import binary, common, pdfnorm
from .fontset import system_fontset
from .word import WordJobError, WordSession, kill, word_pids

log = logging.getLogger("word_win.worker")


def strip_mark_of_the_web(path: Path) -> bool:
    try:
        os.remove(f"{path}:Zone.Identifier")
        return True
    except OSError:
        return False


def publish_result(job_dir: Path, result: dict) -> None:
    try:
        common.write_json_atomic(job_dir / "result.json", result)
    except OSError:
        log.exception("job %s could not publish its result", job_dir.name)
        # Do not report a successful export if its receipt could not be saved.
        # If the entire directory is unavailable the caller will time out.
        try:
            common.write_json_atomic(job_dir / "result.error.json", {"status": "error", "error": {
                "code": "environment", "message": "Word worker could not publish the job result"}})
        except OSError:
            log.exception("job %s could not publish its failure", job_dir.name)


class Worker:
    def __init__(self, spool: Path, *, binary_doc: bool = False):
        self.spool = spool
        self.inbox = spool / "inbox"
        self.jobs = spool / "jobs"
        self.session = WordSession()
        self.fontset_id: str | None = None
        self.state = {"pid": os.getpid(), "started_at": common.utcnow_iso(), "state": "starting",
                      "binary_doc": binary_doc,
                      "session_id": _session_id(), "word_build": None, "fontset": None,
                      "current_job": None, "jobs_done": 0, "version": common.VERSION}
        self.lock = threading.Lock()
        self.stopping = threading.Event()

    def heartbeat(self):
        while True:
            with self.lock:
                snapshot = dict(self.state, updated_at=common.utcnow_iso(), updated_epoch=time.time())
            try:
                common.write_json_atomic(self.spool / "worker.json", snapshot)
            except OSError:
                log.exception("heartbeat write failed")
            if self.stopping.wait(common.HEARTBEAT_INTERVAL_S):
                return

    def set(self, **kw):
        with self.lock:
            self.state.update(kw)

    def reap_previous_word(self):
        """Kill the private Word left behind by a previous worker (COM servers outlive their client)."""
        try:
            previous = common.read_json(self.spool / "worker.json").get("word_pid")
        except (OSError, ValueError):
            return
        if previous and previous in word_pids():
            log.warning("killing Word %s left by a previous worker", previous)
            kill(previous)

    def run(self):
        if not self.state["binary_doc"]:
            self.reap_previous_word()
        heartbeat = threading.Thread(target=self.heartbeat, daemon=True)
        heartbeat.start()
        try:
            self.serve()
        finally:
            if self.state["binary_doc"]:
                self.stopping.set()
                heartbeat.join()
                try:
                    common.retry_permission(lambda: (self.spool / "worker.json").unlink(missing_ok=True))
                except OSError:
                    log.exception("could not remove trial worker heartbeat")
                finally:
                    self.session.close()

    def serve(self):
        self.set(state="hashing-fonts")
        fontset = system_fontset(self.spool / "fontset-cache.json")
        common.write_json_atomic(self.spool / "fontset.json", fontset)
        self.fontset_id = fontset["id"]
        self.set(fontset=self.fontset_id, fontset_files=len(fontset["files"]))
        try:
            self.session.ensure()
            self.set(word_build=self.session.build, word_pid=self.session.pid)
        except WordJobError as exc:
            log.error("Word not available at start: %s %s", exc.message, exc.details)
        self.set(state="idle")
        idle_since = time.monotonic()
        while True:
            consumed = False
            for ticket in sorted(self.inbox.glob("*.json")):
                if self.take(ticket):
                    consumed = True
            if consumed:
                idle_since = time.monotonic()
                continue
            if self.state["binary_doc"] and (
                (self.spool / "finish").exists() or time.monotonic() - idle_since >= 1800
            ):
                return
            time.sleep(0.25)

    def take(self, ticket: Path) -> bool:
        job_id = ticket.stem
        job_dir = self.jobs / job_id
        claimed = job_dir / "job.json"
        try:
            os.replace(ticket, claimed)
        except OSError:
            return False
        if (job_dir / "cancel").exists():
            publish_result(job_dir, {"status": "error", "error": {
                "code": "timeout", "message": "cancelled by the caller before it started"}})
            return True
        self.set(state="busy", current_job=job_id)
        try:
            result = self.handle(job_dir, common.read_json(claimed))
        except Exception as exc:  # never let one job kill the worker
            log.exception("job %s crashed", job_id)
            result = {"status": "error", "error": {"code": "internal", "message": f"worker error: {exc!r}"}}
        publish_result(job_dir, result)
        with self.lock:
            self.state.update(state="idle", current_job=None, jobs_done=self.state["jobs_done"] + 1,
                              word_build=self.session.build or self.state["word_build"], word_pid=self.session.pid)
        return True

    def handle(self, job_dir: Path, job: dict) -> dict:
        started_iso, t0 = common.utcnow_iso(), time.monotonic()
        params = job["params"]
        view = dict(params.get("view") or {"revisions": "final", "comments": False})
        view.setdefault("comments", False)
        warnings = []
        if view["revisions"] != "markup" and view["comments"]:
            view["comments"] = False  # Word prints comments only with markup
            warnings.append({"code": "x-word-win.comments_need_markup",
                             "message": "comments are shown only in the markup view; rendered without comments"})
        if view["revisions"] == "markup":
            view.setdefault("markup_mode", "inline")
        try:
            src, receipt = binary.worker_input(job_dir, job, self.state["binary_doc"])
        except binary.BinaryError as exc:
            return {"status": "error", "error": {"code": exc.code, "message": exc.message}}
        motw = strip_mark_of_the_web(src)
        pdf = job_dir / "document.pdf"
        deadline_s = job.get("deadline_ms", common.DEFAULT_DEADLINE_MS) / 1000
        base = {"started_at": started_iso, "word_build": self.session.build, "fontset": self.fontset_id}
        try:
            settings = self.session.render(src, pdf, view, deadline_s)
            if receipt:
                # A changed queue copy cannot attest to the preflight digest.
                binary.worker_input(job_dir, job, self.state["binary_doc"])
        except binary.BinaryError as exc:
            return dict(base, status="error", error={"code": exc.code, "message": exc.message},
                        duration_ms=int((time.monotonic() - t0) * 1000))
        except WordJobError as exc:
            return dict(base, status="error", word_build=self.session.build or base["word_build"],
                        error={"code": exc.code, "message": exc.message, "details": exc.details},
                        duration_ms=int((time.monotonic() - t0) * 1000))
        raw = pdf.read_bytes()
        normalized, fixed = pdfnorm.normalize(raw)
        pdf.write_bytes(normalized)
        settings["pdf_normalization"] = fixed
        if not any(f.startswith("pdf_date") for f in fixed) or not any(f.startswith("trailer_id") for f in fixed):
            warnings.append({"code": "x-word-win.pdf_not_normalized", "details": {"fixed": fixed},
                             "message": "could not find all volatile PDF metadata; output may not be byte-reproducible"})
        reader = PdfReader(str(pdf))
        page_count = len(reader.pages)
        pages = params.get("pages")
        if motw:
            warnings.append({"code": "x-word-win.mark_of_the_web_removed",
                             "message": "input carried a Mark of the Web; removed from the worker's copy"})
        if pages is not None:
            bad = [p for p in pages if p >= page_count]
            if bad:
                return dict(base, status="error", error={"code": "invalid_request",
                            "message": f"requested pages {bad} beyond page count {page_count}"},
                            duration_ms=int((time.monotonic() - t0) * 1000))
            writer = PdfWriter()
            for p in pages:
                writer.add_page(reader.pages[p])
            buffer = io.BytesIO()
            writer.write(buffer)
            pdf.write_bytes(pdfnorm.normalize(buffer.getvalue())[0])  # pypdf writes its own /ID
        return dict(base, status="ok", word_build=self.session.build, pdf="document.pdf",
                    page_count=page_count, view=view, settings=settings, warnings=warnings,
                    duration_ms=int((time.monotonic() - t0) * 1000), **receipt)


def _session_id() -> int | None:
    try:
        import win32ts
        import win32process
        return win32ts.ProcessIdToSessionId(os.getpid())
    except Exception:
        return None


def main(argv=None):
    parser = argparse.ArgumentParser(prog="word-win-worker")
    parser.add_argument("--doc-trial", type=Path, metavar="NEW_SPOOL",
                        help="enable binary controls in a new, isolated queue")
    args = parser.parse_args(argv)
    if args.doc_trial is not None:
        # Do not inherit a production queue, stale heartbeat or previous Word PID.
        args.doc_trial.mkdir(parents=True, exist_ok=False)
        os.environ["DOCLOOP_WORD_SPOOL"] = str(args.doc_trial.resolve())
    spool = common.spool_dir()
    handler = logging.handlers.RotatingFileHandler(spool / "worker.log", maxBytes=5_000_000, backupCount=3, encoding="utf-8")
    logging.basicConfig(level=logging.INFO, handlers=[handler],
                        format="%(asctime)s %(levelname)s %(name)s %(message)s")
    lock_file = open(spool / "worker.lock", "a+")
    try:
        msvcrt.locking(lock_file.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        log.info("another worker holds the lock; exiting")
        sys.exit(0)
    pythoncom.CoInitialize()
    log.info("worker %s starting, pid=%s", common.VERSION, os.getpid())
    try:
        Worker(spool, binary_doc=args.doc_trial is not None).run()
    finally:
        log.info("worker exiting")


if __name__ == "__main__":
    main()
