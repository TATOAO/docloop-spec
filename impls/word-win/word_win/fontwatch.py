"""Export under one known fontset, although Word downloads missing fonts in the background.

Word draws the export that needs a missing font with a substitute, and writes the downloaded file
some seconds later, possibly after the export has returned. What this module guarantees:

- the font files are the same before and after an accepted export, and the Word process that made
  it started with exactly these files, so the PDF belongs to the fontset ID it is reported under;
- otherwise the PDF is discarded and exported again, a bounded number of times, by a new Word.

A download that ends after the last check cannot make the ID wrong: the PDF was drawn without the
font and is reported under the ID without it. But it would be a reference drawn with a substitute
that is out of date at once. To avoid most of those, the first export that shows a font name,
face or script not seen before under this fontset waits SETTLE_S for a download to land.
"""
from __future__ import annotations

import logging
import re
import threading
import time
import unicodedata
import zipfile
from collections.abc import Callable
from contextlib import suppress
from pathlib import Path

from . import common, pdffonts
from .fontset import FontsUnsettled, font_stamp, system_fontset

log = logging.getLogger("word_win.fontwatch")

SETTLE_S = 10.0  # in the one download timed so far, the file came about 5 s after the first export that needed it began
POLL_S = 0.5
MAX_ATTEMPTS = 3
EXTRA_S = 45.0  # for settling and exporting again, on top of the job's deadline; the shim waits longer
PART_LIMIT = 32 << 20

FONT_NAME = re.compile(rb'(?:[:\s](?:ascii|hAnsi|eastAsia|cs|typeface|font)|<w:font\s+w:name)="([^"]{1,128})"')


class FontWatch:
    """The fontset last hashed, and a cheap check whether the files are still the same."""

    def __init__(self, cache_path: Path, settle_s: float = SETTLE_S, poll_s: float = POLL_S):
        self.cache_path, self.settle_s, self.poll_s = cache_path, settle_s, poll_s
        self.stamp: dict | None = None
        self.fontset: dict | None = None
        self.seen: set[str] = set()  # what earlier exports under this fontset used, download awaited
        self.word_outdated = False  # the running Word started with other fonts
        self.last_export: tuple[str, float] | None = None

    @property
    def id(self) -> str | None:
        return self.fontset["id"] if self.fontset else None

    def changed(self) -> bool:
        """Whether the fonts differ from the ones hashed last. Files that only got a new time are read
        again, and are no change when the ID is still the same."""
        stamp = font_stamp()
        if self.stamp is None or stamp == self.stamp:
            return self.stamp is None
        if {p: size for p, (size, _) in stamp.items()} != {p: size for p, (size, _) in self.stamp.items()}:
            return True
        try:
            if system_fontset(self.cache_path, stamp)["id"] != self.id:
                return True
        except FontsUnsettled:
            return True
        self.stamp = stamp
        return False

    def quiet(self, seconds: float) -> bool:
        """Watch for `seconds`; False as soon as the fonts change."""
        end = time.monotonic() + seconds
        while not self.changed():
            left = end - time.monotonic()
            if left <= 0:
                return True
            threading.Event().wait(min(self.poll_s, left))
        return False

    def stays(self, stamp: dict, seconds: float, until: float) -> bool:
        """Whether the files stay as in `stamp` for `seconds`. Raises FontsUnsettled if `until` is too early."""
        quiet_at = time.monotonic() + seconds
        while True:
            if font_stamp() != stamp:
                return False
            now = time.monotonic()
            if now >= quiet_at:
                return True
            if now >= until:
                raise FontsUnsettled("not enough time left to see whether the fonts still change")
            # not time.sleep: this also runs in the heartbeat thread
            threading.Event().wait(min(self.poll_s, max(quiet_at - now, 0.001)))

    def refresh(self, quiet_s: float, until: float) -> dict:
        """Wait until the fonts have not changed for quiet_s, then hash them. Raises FontsUnsettled."""
        while True:
            try:
                stamp = font_stamp()
                if self.stays(stamp, quiet_s, until):
                    fontset = system_fontset(self.cache_path, stamp)
                    break
                reason = "the font files keep changing"
            except FontsUnsettled as exc:
                reason = str(exc)
            if time.monotonic() >= until:
                raise FontsUnsettled(reason)
            threading.Event().wait(self.poll_s)
        if self.stamp is not None:
            self._log_change(stamp, fontset["id"])
            self.word_outdated = True
        self.stamp, self.fontset, self.seen = stamp, fontset, set()
        return fontset

    def _log_change(self, stamp: dict, new_id: str) -> None:
        old = self.stamp or {}
        log.warning("fonts changed: %s -> %s; added=%s removed=%s rewritten=%s; last export: %s", self.id, new_id,
                    sorted(stamp.keys() - old.keys()), sorted(old.keys() - stamp.keys()),
                    sorted(p for p in stamp.keys() & old.keys() if stamp[p] != old[p]),
                    f"{self.last_export[0]}, {time.monotonic() - self.last_export[1]:.1f} s ago"
                    if self.last_export else None)


def export(watch: FontWatch, job_dir: Path, job: dict, export_once: Callable[[Path, dict], dict],
           restart_word: Callable[[], None], adopt: Callable[[dict], None]) -> dict:
    """Run export_once(job_dir, job), which exports document.pdf, until the fonts did not change around it."""
    deadline_s = job.get("deadline_ms", common.DEFAULT_DEADLINE_MS) / 1000
    until = time.monotonic() + deadline_s + EXTRA_S
    pdf = job_dir / "document.pdf"
    discarded: list[str] = []
    kept_warnings: dict[str, dict] = {}
    reason = "the font files changed during every export"
    try:
        for _ in range(MAX_ATTEMPTS):
            if (job_dir / "cancel").exists():
                return cancelled()
            if watch.changed():
                restart_word()  # first, so that our own Word does not hold a font file open
                adopt(watch.refresh(watch.settle_s, until))
                watch.word_outdated = False
            elif watch.word_outdated:
                restart_word()
                watch.word_outdated = False
            if (job_dir / "cancel").exists():
                return cancelled()
            # Waiting for fonts may have used time; leave enough to watch for a late download afterwards.
            left = until - time.monotonic() - watch.settle_s
            if left <= 0:
                reason = "waiting for the fonts left no time to export"
                break
            result = export_once(job_dir, dict(job, deadline_ms=max(1, int(min(deadline_s, left) * 1000))))
            watch.last_export = (job_dir.name, time.monotonic())
            if result["status"] != "ok":
                return result
            fonts, problem = pdffonts.read(pdf)
            used = document_signals(job_dir) | {f"face:{f['name']}" for f in fonts}
            # Reading a large PDF can take the time reserved for watching. The PDF is still good then, as the
            # fonts are the same now; only the wait is shorter, and the next export with these names waits again.
            wait_s = 0 if used <= watch.seen else min(watch.settle_s, max(until - time.monotonic(), 0))
            if watch.quiet(wait_s):
                if wait_s == watch.settle_s:
                    watch.seen |= used
                result["embedded_fonts"] = fonts
                warnings = result.setdefault("warnings", [])
                codes = {w["code"] for w in warnings}
                warnings += [w for code, w in kept_warnings.items() if code not in codes]
                if problem:
                    warnings.append({"code": "x-word-win.embedded_fonts_unreadable", "message": problem})
                if discarded:
                    warnings.append({"code": "x-word-win.fonts_changed",
                                     "message": "the installed fonts changed during the export; exported again",
                                     "details": {"discarded_under": discarded, "fontset": watch.id}})
                return result
            log.warning("job %s: fonts changed around the export; discarding the PDF", job_dir.name)
            discarded.append(watch.id)
            # The first attempt removes the Mark of the Web, so only its warnings mention it.
            kept_warnings.update((w["code"], w) for w in result.get("warnings", [])
                                 if w["code"] == "x-word-win.mark_of_the_web_removed")
            discard(pdf)
    except FontsUnsettled as exc:
        reason = str(exc)
    discard(pdf)
    return {"status": "error", "error": {
        "code": "environment", "message": f"the installed fonts did not settle: {reason}",
        "details": {"reason": "fonts_unsettled", "discarded_exports": len(discarded), "discarded_under": discarded}}}


def cancelled() -> dict:
    return {"status": "error", "error": {"code": "timeout", "message": "cancelled by the caller"}}


def discard(pdf: Path) -> None:
    with suppress(OSError):  # if it is locked, Word replaces it or the job fails; the shim ignores it then
        pdf.unlink(missing_ok=True)


def document_signals(job_dir: Path) -> set[str]:
    """What in the document can make Word look for a font: the font names it mentions and the scripts
    of its text. Too much is harmless (it costs one wait). A file that cannot be read this way counts
    as new every time its content is."""
    src = next((p for p in (job_dir / "input.docx", job_dir / "input.doc") if p.exists()), None)
    if src is None:
        return set()
    signals: set[str] = set()
    try:
        with zipfile.ZipFile(src) as package:
            for info in package.infolist():
                if not (info.filename.startswith("word/") and info.filename.endswith(".xml")):
                    continue
                with package.open(info) as stream:
                    data = stream.read(PART_LIMIT + 1)
                if len(data) > PART_LIMIT:
                    raise ValueError(f"{info.filename} is too large")
                signals |= {f"name:{m.decode('utf-8', 'replace')}" for m in FONT_NAME.findall(data)}
                signals |= {f"script:{unicodedata.name(c, '?').split()[0]}"
                            for c in set(data.decode("utf-8", "replace")) if ord(c) > 0x24F}
    except Exception as exc:  # untrusted input; Word has already opened it, so only the wait is at stake
        log.info("cannot read font names from %s: %r", src.name, exc)
        try:
            return {f"document:{common.sha256_file(src)}"}
        except OSError:
            return {f"document:{job_dir.name}"}
    return signals
