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

## Native DOC controls

The normal worker and the default renderer request still accept DOCX. To measure a
**project-authored** Word 97–2003 binary file, use a separate trial worker.
[External intake screening](../../08-corpus-intake.md#6-screening) still excludes
DOC. Never use this extension for submissions, downloads or unknown documents.
The binary preflight is a format and feature check, not a trust boundary.

From this directory on the interactive desktop, choose a **new** queue. Use
the same checkout for both commands. Example in PowerShell:

```powershell
$env:DOCLOOP_WORD_SPOOL = Join-Path $env:TEMP ("word-trial-" + [guid]::NewGuid().ToString('N'))
Start-Process .venv\Scripts\word-win-worker.exe -ArgumentList ('--doc-trial "' + $env:DOCLOOP_WORD_SPOOL + '"')
.venv\Scripts\word-win.exe status
```

Wait for a fresh, idle worker with `binary_doc: true`, a Word build and a
fontset. From SSH, the existing `tools/run-in-session.ps1` can run the same
worker in the desktop session. Its caller waits until the worker exits.
Set `DOCLOOP_WORD_SPOOL` for the shim in the other session too.

Use `word-win run` as above with these renderer parameters. Supply the
document's SHA-256 in `document.sha256` to pin a particular file.

```json
{
  "document": { "path": "control.doc" },
  "outputs": ["pdf"],
  "view": { "revisions": "final", "comments": false },
  "options": { "x-word-win.input_format": "doc" }
}
```

The shim validates a bounded snapshot and writes it as `input.doc`. The worker
checks the bytes and digest before opening its read-only copy and again after
export. It verifies macro and update settings, and requires Word to report binary format
(`Document.SaveFormat` 0). The host provenance includes `x-word-win.input_format`
and `x-word-win.save_format`. View, PDF export and normalization use the DOCX
code path. Keep these measurements separate from the official reference cache.

This supports a conservative subset of binary controls up to 20 MiB. Templates,
password protection, fields, command and association tables, VBA, embedded
storage and unknown streams are excluded. Other Word files may also fail
preflight or be refused by Word.

**Expect files saved by Word itself to be refused.** All 15 public DOCs in a local
sample whose metadata names Microsoft Word carry both a command table and an
associations table, and the preflight rejects either one. The controls accepted so
far were written by project tools, so results describe those files and not
Word-authored DOCs.

The queue tolerates short sharing violations on the worker's heartbeat, the DOC
snapshot, the result and the exported PDF (up to four 50 ms waits). These retries
never start another export. A DOC or PDF that stays locked is reported as
`environment`, not as a bad document.
If publication fails, the worker logs the failure and tries to leave an error
receipt in the same job directory. If the directory is unwritable, the caller
can only time out. Inspect the job ID and worker log before repeating a job.

For a repeatability check on named controls, use a fresh output directory.
It retains requests, responses, both PDFs and a summary. Finish the worker
when the queue is empty. A trial also exits after 30 idle minutes.

The two exports run back to back, so a match shows short-term repeatability only.
Word has produced different PDFs for the same input, build and fontset in separate
batches when it substituted fonts, and most of those inputs passed the immediate
repeat. Before using a PDF as a reference, repeat the check in a separate batch
with a new worker and compare the two `summary.json` files. Keep both PDFs and
exclude the input if they differ.

```powershell
uv run --locked python tests/check_doc_trial.py --out trial-results control.doc edited.doc
New-Item -ItemType File -Path (Join-Path $env:DOCLOOP_WORD_SPOOL 'finish')
Remove-Item Env:DOCLOOP_WORD_SPOOL
```

The normal scheduled worker needs no changes. A legacy worker cannot accept
binary jobs. To run the portable input and spool tests without desktop Word:

```sh
uv run --locked python -B -m unittest discover -s tests -v
```

## Checks

```powershell
uv run python tests/check_word_win.py                  # fixtures generated on the fly
uv run python tests/check_word_win.py --corpus C:\path\to\docx-folder
```

## Not yet implemented

- Layout IR (level 1 from Word's own line positions), PNG output, the `editor/1` interface.
- Fontset per render: the provenance currently records the fontset of all fonts installed on the machine, not only the fonts a document used.
