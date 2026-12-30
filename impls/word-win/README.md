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
- Word is recycled every 50 jobs, and when the fonts change. A `Quit` that hangs is ended after 20 s, or earlier when a dialog shows.
- `word.json` records the PID and creation time of the worker's Word as soon as it starts. The worker, and the next worker's clean-up, end a process only if both match, so a Word the user opened later under the same PID is safe.

Export settings follow spec 03 §4 and are recorded in each response's provenance (`host.export_settings`), together with the Word build and the fontset (see [Fonts](#fonts)).

Word quirks this worker handles (measured on 16.0.20625, details in spec 03 §4):

- View changes reach an export only after Word lays the view out again, so the worker switches to Draft and back to Print Layout and reads the settings back; otherwise an export uses the previous export's markup mode.
- `View.ShowComments` does not affect the export; `comments: false` deletes the comments from the unsaved, read-only copy.
- Word's tagged-PDF structure is not reproducible, so structure tags are off.
- Word writes the time and a random ID into every PDF; the worker fixes those fields in place (spec 03 §1.1), so repeat renders are byte-identical.

## Fonts

The fontset ID follows [01 §6](../../01-protocol.md#6-fontsets) and covers every `.ttf`, `.ttc`, `.otf` and `.otc` file in:

- `%WINDIR%\Fonts`;
- `%LOCALAPPDATA%\Microsoft\Windows\Fonts`;
- `%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts` and its family folders, where Word puts fonts it downloads by itself when a document needs one that is not installed.

Word draws the export that needs a missing font with a substitute and downloads the font in the background. On the reference host (16.0.20625.20174) exports that started up to about 5 s before the font file appeared still used the substitute. The worker therefore:

1. compares the names, sizes and times of the font files before and after every export. It hashes files only when something changed. A new time alone is no change when the content is the same;
2. discards the PDF when the fonts changed, waits until they have been unchanged for 10 s, starts a new Word, and exports again. After 3 discarded exports, or when a font file stays locked or keeps changing, the job fails with `environment` and `details.reason: "fonts_unsettled"`, without a PDF. A successful repeat carries the warning `x-word-win.fonts_changed`;
3. waits 10 s for a late download after an export that used a font name, embedded face or script not seen before under this fontset. Later exports with nothing new do not wait;
4. checks the fonts between jobs too, so that `word-win status` shows the current fontset, and starts a new Word before the next export when they changed.

So an accepted PDF was made by a Word process that started with exactly the fonts of its ID, and those fonts were still the same after the export. What this does not cover:

- A download that takes longer than the wait, or that the wait was skipped for. The PDF's ID is still true (the font was not there), but the PDF shows the substitute and the next status has a new ID. The change is written to `worker.log` with the time since the last export.
- A slow document. A repeated export gets only the time that is left (45 s more than the job's deadline for everything), so a document that nearly needs its whole deadline can fail with `timeout` after a download. Run it again.
- A font file replaced by another of the same size and time.
- A change of Word's output that leaves no trace in these folders, for example another choice of fallback font.
- The fonts inside the Office installation (`root\vfs\Fonts\private`). They change only with the Word build, which is recorded.

Each response lists the fonts of its PDF in `provenance."x-word-win.embedded_fonts"`: name, whether it is embedded, and the font's revision and version string, which Word keeps in the embedded subset. A substitution shows up there, and so do two fonts of the same name with different versions.

A consumer that caches by fontset must take the ID from the response, not from an earlier `status`: the fonts can change during the render.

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
4. update the build named here and in the spec where it cites measurements;
5. check that Word still downloads fonts into `FontCache\4\CloudFonts`, the only version of that folder the fontset covers.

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

Anywhere, without Word:

```sh
uv run python -m unittest discover -s tests -p "test_*.py"
```

On the Windows host, with the worker running:

```powershell
uv run python tests/check_word_win.py                  # fixtures generated on the fly
uv run python tests/check_word_win.py --corpus C:\path\to\docx-folder
```

## Not yet implemented

- Layout IR (level 1 from Word's own line positions), PNG output, the `editor/1` interface.
- Fontset per render: the fontset covers all fonts installed on the machine, not only the files a document used. The provenance names the used fonts, but not their files.
