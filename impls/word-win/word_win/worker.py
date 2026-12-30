"""Resident worker: runs in the interactive desktop session and executes queued jobs.

Spool layout (under %LOCALAPPDATA%\\docloop\\word-win, or DOCLOOP_WORD_SPOOL):
  inbox/<id>.json      job submitted by the shim (written atomically)
  jobs/<id>/           input.docx (from the shim), job.json (claimed), outputs, result.json
  worker.json          heartbeat
  word.json            the worker's own Word process: PID and creation time
  worker.log           log
"""
from __future__ import annotations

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

from . import common, pdfnorm
from .fontset import FontsUnsettled
from .fontwatch import FontWatch, export
from .word import WordJobError, WordSession, kill

log = logging.getLogger("word_win.worker")


def strip_mark_of_the_web(path: Path) -> bool:
    try:
        os.remove(f"{path}:Zone.Identifier")
        return True
    except OSError:
        return False


class Worker:
    def __init__(self, spool: Path):
        self.spool = spool
        self.inbox = spool / "inbox"
        self.jobs = spool / "jobs"
        self.session = WordSession()
        self.session.on_start = self.word_started
        self.fontset_id: str | None = None
        self.fonts = FontWatch(spool / "fontset-cache.json")
        self.font_lock = threading.Lock()  # held for a whole job; the heartbeat checks idle fonts under it
        self.state = {"pid": os.getpid(), "started_at": common.utcnow_iso(), "state": "starting",
                      "session_id": _session_id(), "word_build": None, "fontset": None,
                      "current_job": None, "jobs_done": 0, "version": common.VERSION}
        self.lock = threading.Lock()

    def heartbeat(self):
        while True:
            self.check_idle_fonts()
            with self.lock:
                snapshot = dict(self.state, updated_at=common.utcnow_iso(), updated_epoch=time.time())
            try:
                common.write_json_atomic(self.spool / "worker.json", snapshot)
            except OSError:
                log.exception("heartbeat write failed")
            time.sleep(common.HEARTBEAT_INTERVAL_S)

    def set(self, **kw):
        with self.lock:
            self.state.update(kw)

    def reap_previous_word(self):
        """Kill the private Word left behind by a previous worker (COM servers outlive their client)."""
        try:
            previous = common.read_json(self.spool / "word.json")
            pid, started = previous["pid"], previous["started"]
        except (OSError, ValueError, KeyError, TypeError):
            return
        if kill(pid, started):
            log.warning("killed Word %s left by a previous worker", pid)

    def word_started(self, pid: int, started: str | None):
        """Record every Word at once, also one started inside a job. Its own file: the heartbeat thread writes
        worker.json only every few seconds and could put an older PID back."""
        self.set(word_pid=pid)
        try:
            common.write_json_atomic(self.spool / "word.json", {"pid": pid, "started": started})
        except OSError:
            log.exception("could not record the Word process")

    def adopt_fonts(self, fontset: dict):
        self.fontset_id = fontset["id"]
        self.set(fontset=self.fontset_id, fontset_files=len(fontset["files"]), fontset_error=None)
        try:
            common.write_json_atomic(self.spool / "fontset.json", fontset)
        except OSError:
            log.exception("could not write fontset.json")

    def hash_fonts(self):
        while True:
            try:
                with self.font_lock:
                    self.adopt_fonts(self.fonts.refresh(quiet_s=1, until=time.monotonic() + 30))
                return
            except FontsUnsettled as exc:  # stay up and say so instead of crashing or guessing an ID
                log.error("fonts not ready: %s", exc)
                self.set(fontset_error=str(exc))

    def check_idle_fonts(self):
        """Between jobs, notice a font that arrived, so that worker.json does not show an old fontset."""
        if self.fontset_id is None or not self.font_lock.acquire(blocking=False):
            return
        try:
            if self.fonts.changed():  # stays below HEARTBEAT_STALE_S
                self.adopt_fonts(self.fonts.refresh(self.fonts.settle_s, until=time.monotonic() + 15))
        except FontsUnsettled as exc:
            log.warning("fonts changed but are not ready: %s", exc)
            self.set(fontset_error=str(exc))
        except Exception:  # the heartbeat must go on
            log.exception("font check failed")
        finally:
            self.font_lock.release()

    def handle(self, job_dir: Path, job: dict) -> dict:
        with self.font_lock:
            return export(self.fonts, job_dir, job, self.export_once, self.session.reset, self.adopt_fonts)

    def run(self):
        self.reap_previous_word()
        threading.Thread(target=self.heartbeat, daemon=True).start()
        self.set(state="hashing-fonts")
        self.hash_fonts()
        try:
            self.session.ensure()
            self.set(word_build=self.session.build, word_pid=self.session.pid)
        except WordJobError as exc:
            log.error("Word not available at start: %s %s", exc.message, exc.details)
        self.set(state="idle")
        while True:
            pending = sorted(self.inbox.glob("*.json"))
            if not pending:
                time.sleep(0.25)
                continue
            for ticket in pending:
                self.take(ticket)

    def take(self, ticket: Path):
        job_id = ticket.stem
        job_dir = self.jobs / job_id
        claimed = job_dir / "job.json"
        try:
            os.replace(ticket, claimed)
        except OSError:
            return
        if (job_dir / "cancel").exists():
            common.write_json_atomic(job_dir / "result.json", {"status": "error", "error": {
                "code": "timeout", "message": "cancelled by the caller before it started"}})
            return
        self.set(state="busy", current_job=job_id)
        try:
            result = self.handle(job_dir, common.read_json(claimed))
        except Exception as exc:  # never let one job kill the worker
            log.exception("job %s crashed", job_id)
            result = {"status": "error", "error": {"code": "internal", "message": f"worker error: {exc!r}"}}
        common.write_json_atomic(job_dir / "result.json", result)
        with self.lock:
            self.state.update(state="idle", current_job=None, jobs_done=self.state["jobs_done"] + 1,
                              word_build=self.session.build or self.state["word_build"], word_pid=self.session.pid)

    def export_once(self, job_dir: Path, job: dict) -> dict:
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
        src = job_dir / "input.docx"
        motw = strip_mark_of_the_web(src)
        pdf = job_dir / "document.pdf"
        deadline_s = job.get("deadline_ms", common.DEFAULT_DEADLINE_MS) / 1000
        base = {"started_at": started_iso, "word_build": self.session.build, "fontset": self.fontset_id}
        try:
            settings = self.session.render(src, pdf, view, deadline_s)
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
                    duration_ms=int((time.monotonic() - t0) * 1000))


def _session_id() -> int | None:
    try:
        import win32ts
        import win32process
        return win32ts.ProcessIdToSessionId(os.getpid())
    except Exception:
        return None


def main():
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
        Worker(spool).run()
    finally:
        log.info("worker exiting")


if __name__ == "__main__":
    main()
