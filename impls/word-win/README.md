# word-win: the Word reference renderer

`word-win` implements [`renderer/1`](../../03-renderer.md) with Microsoft Word for Windows. It is the `reference` implementation: its output is ground truth for every candidate renderer.

## How it works

Word only works reliably inside the interactive desktop session, and Windows OpenSSH kills every process of a session when it disconnects. So `word-win` has two parts:

| Part | Runs in | Does |
|---|---|---|
| `word-win` (shim) | any session: SSH, coding agents, the iterator | validates the request against the spec schemas, queues a job, waits, writes `response.json` and the PDF |
| `word-win-worker` | the interactive desktop session, started at logon by the scheduled task `\docloop\word-worker` | owns a private, invisible Word instance and executes jobs one at a time |

They talk through a spool directory, `%LOCALAPPDATA%\docloop\word-win` (override with `DOCLOOP_WORD_SPOOL`): the shim drops `inbox/<id>.json`, the worker claims it, writes `jobs/<id>/result.json`, and the shim collects the result. `worker.json` is the worker's heartbeat; `worker.log` its log.

Safety and robustness:

- The worker starts its own Word with `DispatchEx` and checks that a new `WINWORD.EXE` appeared, so it never drives a Word the user has open.
- Documents are opened read-only, without updating links, with macros force-disabled and alerts off, after removing any Mark of the Web from the worker's copy.
- A watchdog kills Word when a job passes its deadline, or when Word shows a dialog for more than a few seconds. The dialog's title and text are returned in the error details, the job fails with `environment` or `timeout`, and Word is restarted for the next job.
- Word is recycled every 50 jobs.

Export settings follow spec 03 §4 and are recorded in each response's provenance (`host.export_settings`), together with the Word build and the fontset of the fonts installed on the machine.

Word quirks this worker handles (measured on 16.0.20625, details in spec 03 §4):

- View changes reach an export only after Word lays the view out again, so the worker switches to Draft and back to Print Layout and reads the settings back; otherwise an export uses the previous export's markup mode.
- `View.ShowComments` does not affect the export; `comments: false` deletes the comments from the unsaved, read-only copy.
- Word's tagged-PDF structure is not reproducible, so structure tags are off.
- Word writes the time and a random ID into every PDF; the worker fixes those fields in place (spec 03 §1.1), so repeat renders are byte-identical.

## Setup

On the Windows host, from this directory:

```powershell
uv sync
powershell -ExecutionPolicy Bypass -File install-task.ps1   # registers and starts \docloop\word-worker
.venv\Scripts\word-win.exe status                             # heartbeat: session, Word build, fontset
```

The user must be logged on to the desktop for the worker to run.

### Pinning the Word build

The reference host keeps Word at a fixed build (spec 07 §8): Office automatic updates are off through policy (`HKLM\SOFTWARE\Policies\Microsoft\office\16.0\common\officeupdate`: `enableautomaticupdates=0`, `hideenabledisableupdates=1`), Click-to-Run `UpdatesEnabled=False`, and the scheduled task `\Microsoft\Office\Office Automatic Updates 2.0` is disabled. Pinned since 2026-12-09: **16.0.20625.20174**.

Upgrading is a class R change: open a `kind/oracle` issue, then

1. re-enable updates (reverse the three settings above) and update Office;
2. disable updates again;
3. restart the `\docloop\word-worker` task, run the checks, re-render the references and invalidate the cache;
4. update the build named here and in the spec where it cites measurements.

## Use

```powershell
.venv\Scripts\word-win.exe describe
.venv\Scripts\word-win.exe run --request request.json --out out\
```

A minimal request:

```json
{
  "schema": "docloop.request/1",
  "id": "example",
  "interface": "renderer",
  "method": "render",
  "deadline_ms": 120000,
  "params": {
    "document": { "path": "report.docx" },
    "outputs": ["pdf"],
    "view": { "revisions": "markup", "markup_mode": "inline", "comments": false }
  }
}
```

## Checks

```powershell
uv run python tests/check_word_win.py                  # fixtures generated on the fly
uv run python tests/check_word_win.py --corpus C:\path\to\docx-folder
```

## Not yet implemented

- Layout IR (level 1 from Word's own line positions), PNG output, the `editor/1` interface.
- Fontset per render: the provenance currently records the fontset of all fonts installed on the machine, not only the fonts a document used.
