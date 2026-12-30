"""Which process the worker may kill, with stand-ins for the Windows modules. Runs anywhere."""
from __future__ import annotations

import runpy
import sys
import tempfile
import time
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import word_win.common  # noqa: E402
from word_win import common  # noqa: E402

OURS, USERS = datetime(2026, 12, 30, 10, 0, 0, 1000), datetime(2026, 12, 30, 11, 0)


class ComError(Exception):
    pass


class FakeWindows:
    """Processes by PID (value: creation time) behind the win32 calls that word.py makes."""

    def __init__(self):
        self.processes: dict[int, datetime] = {}
        self.killed: list[int] = []
        self.win32api = SimpleNamespace(OpenProcess=self.open, TerminateProcess=self.terminate)
        self.win32process = SimpleNamespace(GetProcessTimes=lambda pid: {"CreationTime": self.processes[pid]},
                                            GetWindowThreadProcessId=lambda hwnd: (0, 0))

    def open(self, access, inherit, pid):
        if pid not in self.processes:
            raise ComError("no such process")
        return pid

    def terminate(self, pid, code):
        self.killed.append(pid)
        del self.processes[pid]

    def modules(self):
        client = Mock()
        return {"pythoncom": Mock(), "pywintypes": SimpleNamespace(com_error=ComError, error=ComError),
                "win32com": SimpleNamespace(client=client), "win32com.client": client, "win32gui": Mock(),
                "win32process": self.win32process, "win32api": self.win32api}


class WordProcessTest(unittest.TestCase):
    def setUp(self):
        self.windows = FakeWindows()
        self.enterContext(patch.dict(sys.modules, self.windows.modules()))
        self.word = runpy.run_module("word_win.word")
        self.app = Mock()
        self.next_pid = 111
        self.enterContext(patch.dict(self.word["WordSession"].ensure.__globals__, {
            "word_pids": lambda: set(self.windows.processes), "full_build": lambda app: "16.0.test"}))
        sys.modules["win32com.client"].DispatchEx.side_effect = self.start_word

    def start_word(self, name):
        self.windows.processes[self.next_pid] = OURS
        return self.app

    def worker(self, spool):
        stub = SimpleNamespace(**{n: self.word[n] for n in ("WordJobError", "WordSession", "kill", "word_pids")})
        with patch.dict(sys.modules, {"msvcrt": Mock(), "word_win.word": stub, "win32ts": None}):
            return runpy.run_module("word_win.worker")["Worker"](spool)

    def test_kill_needs_the_creation_time_too(self):
        self.windows.processes[5] = USERS
        self.assertFalse(self.word["kill"](5, OURS.isoformat()))
        self.assertFalse(self.word["kill"](5, None))
        self.assertFalse(self.word["kill"](6, OURS.isoformat()))
        self.assertEqual(self.windows.killed, [])
        self.assertTrue(self.word["kill"](5, USERS.isoformat()))

    def test_every_word_is_recorded_when_it_starts(self):
        with tempfile.TemporaryDirectory() as tmp:
            worker = self.worker(Path(tmp))
            for pid in (111, 222):  # the second one starts inside a job, after a reset
                self.next_pid = pid
                worker.session.ensure()
                self.assertEqual(worker.state["word_pid"], pid)
                self.assertEqual(common.read_json(Path(tmp) / "word.json"),
                                 {"pid": pid, "started": OURS.isoformat()})
                worker.session.app = None
                self.windows.processes.clear()

    def test_next_worker_kills_only_the_recorded_word(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.worker(Path(tmp)).session.ensure()
            self.windows.processes = {111: USERS}  # our Word is gone; the user's Word got its PID
            self.worker(Path(tmp)).reap_previous_word()
            self.assertEqual(self.windows.killed, [])
            self.windows.processes = {111: OURS, 333: USERS}
            self.worker(Path(tmp)).reap_previous_word()
            self.assertEqual(self.windows.killed, [111])
            (Path(tmp) / "word.json").write_text("[]")
            self.worker(Path(tmp)).reap_previous_word()

    def test_quit_that_hangs_is_ended_and_no_other_word(self):
        session = self.word["WordSession"]()
        session.ensure()
        self.windows.processes[999] = USERS

        def hang(save):
            end = time.monotonic() + 8  # so that a missing watchdog fails the test instead of hanging it
            while 111 in self.windows.processes and time.monotonic() < end:
                time.sleep(0.02)
            raise ComError("server died")

        self.app.Quit.side_effect = hang
        with patch.dict(session.close.__func__.__globals__, {"QUIT_S": 0.1}):
            start = time.monotonic()
            session.close()
        self.assertLess(time.monotonic() - start, 5)
        self.assertEqual((self.windows.killed, set(self.windows.processes)), ([111], {999}))

    def test_quit_that_works_kills_nothing(self):
        session = self.word["WordSession"]()
        session.ensure()
        self.app.Quit.side_effect = lambda save: self.windows.processes.clear()
        session.close()
        self.assertEqual(self.windows.killed, [])


if __name__ == "__main__":
    unittest.main()
