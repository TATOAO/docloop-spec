"""A private, invisible Word instance driven over COM, with a watchdog.

Must run inside the interactive desktop session (see spec 03 section 4). The instance is
created with DispatchEx so it never attaches to a Word the user has open; if no new
WINWORD process appears, the session refuses to work rather than drive the user's Word.
"""
from __future__ import annotations

import csv
import io
import logging
import os
import re
import subprocess
import threading
import time
from pathlib import Path

import pythoncom
import pywintypes
import win32api
import win32com.client
import win32gui
import win32process

log = logging.getLogger("word_win.word")

# Word constants (WdExportFormat, WdExportItem, WdRevisionsMarkup, ...).
WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_EXPORT_DOCUMENT_WITH_MARKUP = 7
WD_EXPORT_CREATE_NO_BOOKMARKS = 0
WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
WD_REVISIONS_MARKUP_NONE = 0
WD_REVISIONS_MARKUP_ALL = 2
WD_REVISIONS_VIEW_FINAL = 0
WD_REVISIONS_VIEW_ORIGINAL = 1
WD_BALLOON_REVISIONS = 0
WD_INLINE_REVISIONS = 1
WD_NORMAL_VIEW = 1
WD_PRINT_VIEW = 3

RPC_GONE = {-2147023174, -2147023170, -2147417848, -2147418111}  # server unavailable / disconnected / busy
DIALOG_GRACE_S = 8.0
PROGRESS_WINDOW = re.compile(r"publish|发布|saving|保存|printing|打印", re.IGNORECASE)
RECYCLE_AFTER_JOBS = 50
QUIT_S = 20.0
PROCESS_TERMINATE = 0x0001
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

EXPORT_SETTINGS = {
    "ExportFormat": "wdExportFormatPDF",
    "OptimizeFor": "wdExportOptimizeForPrint",
    "Range": "wdExportAllDocument",
    "IncludeDocProps": True,
    "KeepIRM": True,
    "CreateBookmarks": "wdExportCreateNoBookmarks",
    "DocStructureTags": False,
    "BitmapMissingFonts": True,
    "UseISO19005_1": False,
}


class WordJobError(Exception):
    def __init__(self, code: str, message: str, details: dict | None = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.details = details or {}


def word_pids() -> set[int]:
    out = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW,
    ).stdout
    pids = set()
    for row in csv.reader(io.StringIO(out)):
        if len(row) > 1 and row[0].lower() == "winword.exe":
            pids.add(int(row[1]))
    return pids


def visible_windows(pid: int) -> list[dict]:
    """Visible top-level windows of a process, with the text of their child controls."""
    found: list[dict] = []

    def on_top(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        if win32process.GetWindowThreadProcessId(hwnd)[1] != pid:
            return True
        texts: list[str] = []

        def on_child(child, __):
            text = win32gui.GetWindowText(child).strip()
            if text and text not in texts:
                texts.append(text)
            return len(texts) < 30

        try:
            win32gui.EnumChildWindows(hwnd, on_child, None)
        except pywintypes.error:
            pass
        found.append({"class": win32gui.GetClassName(hwnd), "title": win32gui.GetWindowText(hwnd), "texts": texts})
        return True

    try:
        win32gui.EnumWindows(on_top, None)
    except pywintypes.error:
        pass
    return found


def full_build(app) -> str:
    """Four-part build of WINWORD.EXE (Application.Build omits the revision number)."""
    try:
        import win32api
        info = win32api.GetFileVersionInfo(os.path.join(str(app.Path), "WINWORD.EXE"), "\\")
        ms, ls = info["FileVersionMS"], info["FileVersionLS"]
        return f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:  # fall back to the three-part build
        return str(app.Build)


def process_started(pid: int) -> str | None:
    """Creation time of a process, or None. Windows reuses PIDs; PID and creation time name one process."""
    try:
        handle = win32api.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        return win32process.GetProcessTimes(handle)["CreationTime"].isoformat()
    except pywintypes.error:
        return None


def kill(pid: int, started: str | None) -> bool:
    """Terminate the process with this PID and creation time. Any other process with the PID, for example
    a Word the user opened since, is left alone."""
    if started is None:
        return False
    try:
        handle = win32api.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION | PROCESS_TERMINATE, False, pid)
        # The open handle keeps the PID from being reused between the check and the kill.
        if win32process.GetProcessTimes(handle)["CreationTime"].isoformat() != started:
            return False
        win32api.TerminateProcess(handle, 1)
        return True
    except pywintypes.error:
        return False


class Watchdog(threading.Thread):
    """Kills Word when a job runs past its deadline or Word shows a dialog for too long."""

    def __init__(self, pid: int, started: str | None, deadline_s: float):
        super().__init__(daemon=True)
        self.pid, self.process_started = pid, started
        self.deadline = time.monotonic() + deadline_s
        self.stopped = threading.Event()
        self.fired: str | None = None  # "timeout" | "dialog"
        self.dialogs: list[dict] = []

    def run(self):
        dialog_since = None
        while not self.stopped.wait(0.5):
            windows = [w for w in visible_windows(self.pid)
                       if not PROGRESS_WINDOW.search(w["title"] + " " + " ".join(w["texts"]))]
            if windows:
                dialog_since = dialog_since or time.monotonic()
                if time.monotonic() - dialog_since >= DIALOG_GRACE_S:
                    self._fire("dialog", windows)
                    return
            else:
                dialog_since = None
            if time.monotonic() >= self.deadline:
                self._fire("timeout", visible_windows(self.pid))
                return

    def _fire(self, reason, windows):
        self.fired, self.dialogs = reason, windows
        log.warning("watchdog %s: killing WINWORD %s; windows=%s", reason, self.pid, windows)
        kill(self.pid, self.process_started)

    def stop(self):
        self.stopped.set()


class WordSession:
    def __init__(self):
        self.app = None
        self.pid: int | None = None
        self.started: str | None = None
        self.on_start = None  # called with (pid, creation time) of every Word this session starts
        self.build: str | None = None
        self.jobs = 0
        self.app_settings: dict = {}

    # -- lifecycle -------------------------------------------------------
    def ensure(self) -> None:
        if self.app is not None:
            return
        before = word_pids()
        try:
            app = win32com.client.DispatchEx("Word.Application")
        except pywintypes.com_error as exc:
            raise WordJobError("environment", f"cannot start Word: {exc}") from exc
        new = word_pids() - before
        if len(new) != 1:
            # Either we attached to an existing Word or cannot tell which process is ours.
            raise WordJobError("environment", "could not identify a private WINWORD process",
                               {"new_pids": sorted(new)})
        pid = new.pop()
        started = process_started(pid)
        if started is None:  # without it the watchdog could not end this Word
            raise WordJobError("environment", "Word ended while starting", {"pid": pid})
        self.app, self.pid, self.started, self.jobs = app, pid, started, 0
        if self.on_start:
            self.on_start(self.pid, self.started)
        self.app_settings = self._configure(app)
        self.build = full_build(app)
        log.info("started Word %s pid=%s settings=%s", self.build, self.pid, self.app_settings)

    def _configure(self, app) -> dict:
        applied = {}

        def setp(obj, name, value, label):
            try:
                setattr(obj, name, value)
                applied[label] = value
            except pywintypes.com_error as exc:
                applied[label] = f"failed: {exc.args[1] if len(exc.args) > 1 else exc}"

        setp(app, "Visible", False, "Visible")
        setp(app, "DisplayAlerts", WD_ALERTS_NONE, "DisplayAlerts")
        setp(app, "ScreenUpdating", False, "ScreenUpdating")
        setp(app, "AutomationSecurity", MSO_AUTOMATION_SECURITY_FORCE_DISABLE, "AutomationSecurity")
        options = app.Options
        for name, value in [
            ("UpdateFieldsAtPrint", False), ("UpdateLinksAtPrint", False), ("UpdateLinksAtOpen", False),
            ("ConfirmConversions", False), ("SaveNormalPrompt", False), ("PrintHiddenText", False),
            ("PrintFieldCodes", False), ("PrintDrawingObjects", True), ("PrintXMLTag", False),
            ("PrintBackground", False), ("CheckGrammarAsYouType", False), ("CheckSpellingAsYouType", False),
        ]:
            setp(options, name, value, f"Options.{name}")
        return applied

    def close(self, killed: bool = False) -> None:
        app, pid, started = self.app, self.pid, self.started
        self.app = self.pid = self.started = None
        if app is not None and not killed:
            guard = Watchdog(pid, started, QUIT_S)  # Quit can hang on a dialog
            guard.start()
            try:
                app.Quit(WD_DO_NOT_SAVE_CHANGES)
            except Exception:  # a dead server raises AttributeError from late binding, not com_error
                pass
            finally:
                guard.stop()
                guard.join(timeout=5)
        if pid is not None:
            time.sleep(1)
            kill(pid, started)

    def reset(self, killed: bool = False) -> None:
        self.close(killed)
        pythoncom.CoFreeUnusedLibraries()

    # -- rendering -------------------------------------------------------
    def render(self, src: Path, pdf: Path, view: dict, deadline_s: float) -> dict:
        self.ensure()
        guard = Watchdog(self.pid, self.started, deadline_s)
        guard.start()
        doc = None
        stage = "open"
        try:
            try:
                doc = self.app.Documents.Open(
                    FileName=str(src), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
                    PasswordDocument="docloop-no-password", Revert=False, Visible=False,
                    OpenAndRepair=False, NoEncodingDialog=True,
                )
                stage = "view"
                view_settings = self._apply_view(doc, view)
                stage = "export"
                item = WD_EXPORT_DOCUMENT_WITH_MARKUP if view["revisions"] == "markup" else WD_EXPORT_DOCUMENT_CONTENT
                doc.ExportAsFixedFormat(
                    OutputFileName=str(pdf), ExportFormat=WD_EXPORT_FORMAT_PDF, OpenAfterExport=False,
                    OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT, Range=WD_EXPORT_ALL_DOCUMENT, Item=item,
                    IncludeDocProps=True, KeepIRM=True, CreateBookmarks=WD_EXPORT_CREATE_NO_BOOKMARKS,
                    DocStructureTags=False, BitmapMissingFonts=True, UseISO19005_1=False,
                )
            except (pywintypes.com_error, AttributeError) as exc:  # AttributeError: late binding on a dead server
                raise self._classify(exc, guard, stage) from exc
        finally:
            guard.stop()
            guard.join(timeout=5)
            if guard.fired:
                self.reset(killed=True)
            elif doc is not None:
                try:
                    doc.Close(WD_DO_NOT_SAVE_CHANGES)
                except Exception:
                    self.reset()
        if guard.fired:  # the call returned normally but the watchdog fired at the same moment
            raise self._classify(None, guard, stage)
        self.jobs += 1
        if self.jobs >= RECYCLE_AFTER_JOBS:
            self.reset()
        export = dict(EXPORT_SETTINGS)
        export["Item"] = "wdExportDocumentWithMarkup" if view["revisions"] == "markup" else "wdExportDocumentContent"
        return {"export": export, "view": view_settings, "application": self.app_settings}

    def _apply_view(self, doc, view: dict) -> dict:
        """Set the window's view as spec 03 section 4 prescribes and check that Word took it.

        Word applies view changes to an export only after the view is laid out again: without
        switching the view type away and back, an export uses the markup mode of the previous
        export (measured on 16.0.20625). View.ShowComments has no effect on export, so
        comments: false is honoured by deleting the comments from the in-memory copy.
        """
        v = doc.Windows(1).View
        v.Type = WD_PRINT_VIEW
        revisions = view["revisions"]
        want = {"Type": WD_PRINT_VIEW}
        settings = {"View.Type": "wdPrintView"}
        if revisions == "markup":
            inline = view.get("markup_mode", "inline") == "inline"
            want.update(Markup=WD_REVISIONS_MARKUP_ALL, View=WD_REVISIONS_VIEW_FINAL,
                        MarkupMode=WD_INLINE_REVISIONS if inline else WD_BALLOON_REVISIONS)
            v.ShowRevisionsAndComments = True
            settings.update({"RevisionsFilter.Markup": "wdRevisionsMarkupAll", "RevisionsFilter.View": "wdRevisionsViewFinal",
                             "MarkupMode": "wdInLineRevisions" if inline else "wdBalloonRevisions"})
            removed = 0
            if not view.get("comments"):
                removed = doc.Comments.Count
                if removed:
                    doc.DeleteAllComments()
            settings["comments"] = "shown" if view.get("comments") else f"removed from the in-memory copy ({removed})"
        else:
            original = revisions == "original"
            want.update(Markup=WD_REVISIONS_MARKUP_NONE, View=WD_REVISIONS_VIEW_ORIGINAL if original else WD_REVISIONS_VIEW_FINAL)
            settings.update({"RevisionsFilter.Markup": "wdRevisionsMarkupNone",
                             "RevisionsFilter.View": "wdRevisionsViewOriginal" if original else "wdRevisionsViewFinal"})
        v.RevisionsFilter.Markup = want["Markup"]
        v.RevisionsFilter.View = want["View"]
        if "MarkupMode" in want:
            v.MarkupMode = want["MarkupMode"]
        v.Type = WD_NORMAL_VIEW  # re-layout so the export uses these settings
        v.Type = WD_PRINT_VIEW
        got = {"Type": v.Type, "Markup": v.RevisionsFilter.Markup, "View": v.RevisionsFilter.View}
        if "MarkupMode" in want:
            got["MarkupMode"] = v.MarkupMode
        if got != want:
            raise WordJobError("internal", "Word did not take the requested view settings", {"wanted": want, "got": got})
        settings["view_relayout"] = "Type wdNormalView then wdPrintView"
        return settings

    def _classify(self, exc, guard: Watchdog, stage: str) -> WordJobError:
        if guard.fired == "dialog":
            return WordJobError("environment", f"Word showed a dialog during {stage}", {"stage": stage, "dialogs": guard.dialogs})
        if guard.fired == "timeout":
            return WordJobError("timeout", f"deadline exceeded during {stage}", {"stage": stage, "windows": guard.dialogs})
        if not isinstance(exc, pywintypes.com_error):
            self.reset()
            return WordJobError("internal", f"lost the Word instance during {stage}: {exc!r}", {"stage": stage})
        hresult = exc.args[0] if exc and exc.args else None
        detail = ""
        if exc and len(exc.args) > 2 and exc.args[2]:
            detail = str(exc.args[2][2] or "")
        details = {"stage": stage, "hresult": hresult, "word_message": detail}
        if hresult in RPC_GONE:
            self.reset()
            return WordJobError("internal", f"Word stopped responding during {stage}", details)
        if stage == "open":
            if "password" in detail.lower():
                return WordJobError("invalid_input", "document is password-protected", details)
            return WordJobError("invalid_input", f"Word could not open the document: {detail or exc}", details)
        return WordJobError("internal", f"Word failed during {stage}: {detail or exc}", details)
