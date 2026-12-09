# 01 · Protocol

## 1. Implementation manifest

Each implementation provides `docloop.impl.json` (schema: [schemas/impl.schema.json](schemas/impl.schema.json)).

```json
{
  "schema": "docloop.impl/1",
  "id": "loupe-vlm",
  "version": "0.1.0",
  "role": "candidate",
  "implements": { "comparator": "1" },
  "entry": {
    "run":   ["python", "-m", "loupe_vlm", "run"],
    "serve": ["python", "-m", "loupe_vlm", "serve"]
  },
  "capabilities": {
    "comparator": {
      "modes": ["render"],
      "inputs": ["render_bundle"],
      "metrics": ["page_count_delta", "visual_region_count"],
      "outputs": ["report.json", "index.html"]
    }
  },
  "determinism": { "deterministic": false, "seeded": true },
  "requirements": {
    "platforms": ["windows-arm64"],
    "gpu": "optional",
    "network": false,
    "models": [{ "name": "example-vl-2b", "sha256": "…" }]
  },
  "license": "Apache-2.0",
  "owners": ["@example-owner"]
}
```

- `id`: lowercase letters, digits and hyphens, unique in the registry. An ID names a long-lived technical approach, not a single experiment (see branch conventions in [06](06-loop.md)).
- `role`: `candidate` or `reference`. Only reference output is treated as ground truth.
- `implements`: map from interface name to major version.
- `capabilities`: per interface; fields are defined in each interface document.
- `determinism`: whether identical input yields byte-identical output. Non-deterministic implementations MUST accept `seed`.
- `owners`: GitHub handles of the people who review and merge changes to this implementation ([07 §2](07-collaboration.md#2-roles)). OPTIONAL in the schema, REQUIRED for an entry in the registry.
- `entry`: argument vectors, executed directly without a shell. Relative executables and paths are resolved against the directory that holds the manifest.

## 2. Invocation

### 2.1 Batch (REQUIRED)

```sh
<entry.run> describe                                  # print the manifest JSON on stdout
<entry.run> run --request request.json --out <dir>    # execute one request
```

- `run` writes the response to `<dir>/response.json`. Other artifacts (PDF, images, reports) go in the same directory and are referenced from the response by relative path.
- The caller creates `<dir>` and guarantees it is empty. An implementation MUST NOT write outside `<dir>` (temporary files under the system temp directory excepted).
- Exit codes:

| Code | Meaning |
|---|---|
| 0 | `status` is `ok` or `partial` |
| 1 | Internal error |
| 2 | Invalid request (schema violation, missing input file) |
| 3 | Valid request beyond this implementation's capabilities |
| 4 | Timeout |

On a non-zero exit, the implementation SHOULD still write a `response.json` carrying `error`.

### 2.2 Resident service (OPTIONAL)

`<entry.serve>` speaks JSON-RPC 2.0 on stdin/stdout, one message per line. Method names equal the request `method` (`describe`, `render`, `inspect`, `apply`, `compare`); `params` is the request envelope. Use it when start-up is expensive: a warm Word instance, a loaded vision model.

### 2.3 Out-of-process and out-of-session implementations

When an implementation must run somewhere the caller cannot run it directly (another machine, or the interactive desktop session in the case of Word), a local **shim** wraps it. The shim offers exactly the same `describe` / `run` / `serve` as a local implementation and handles file transfer, dispatch and artifact retrieval internally. The caller never needs to know where the work happens.

## 3. Request and response envelopes

Schemas: `Request` and `Response` in [schemas/common.schema.json](schemas/common.schema.json).

```json
{
  "schema": "docloop.request/1",
  "id": "c0a3…",
  "interface": "renderer",
  "method": "render",
  "deadline_ms": 120000,
  "seed": 0,
  "params": { "…": "see each interface" }
}
```

```json
{
  "schema": "docloop.response/1",
  "id": "c0a3…",
  "status": "ok",
  "result": { "…": "see each interface" },
  "warnings": [],
  "error": null,
  "provenance": {
    "impl": "press-rs",
    "version": "0.3.1",
    "commit": "9f2c1e0…",
    "interface": "renderer/1",
    "host": { "platform": "windows-arm64" },
    "fontset": "sha256:…",
    "inputs": { "document": "sha256:…" },
    "started_at": "2026-12-09T03:12:00Z",
    "duration_ms": 842
  }
}
```

- `status`: `ok`; `partial` (usable but incomplete output, for example unsupported objects skipped); `error`.
- File references carry `sha256` wherever the producer knows it.

## 4. Errors

```json
{ "code": "unsupported_feature", "message": "…", "details": { "feature": "w:framePr" } }
```

| code | Meaning |
|---|---|
| `invalid_request` | The request does not match the schema |
| `invalid_input` | An input file is corrupt or not of the declared format |
| `unsupported_feature` | A document feature cannot be handled and cannot be degraded |
| `unsupported_op` | An edit operation is outside this implementation's capabilities |
| `target_not_found` | An anchor or selector does not resolve |
| `ambiguous_target` | A selector matches several targets and no `occurrence` was given |
| `expectation_failed` | An edit operation's `expect` check failed |
| `timeout` | `deadline_ms` exceeded |
| `environment` | Environment problem: missing font, reference application dialog, missing model file, no interactive session |
| `internal` | Any other internal failure |

## 5. Warnings and feature reports

Warnings are structured; the iterator uses them to measure feature coverage. **An implementation MUST report what it does not support instead of silently skipping it.**

```json
{
  "code": "unsupported_feature",
  "feature": "w:framePr",
  "count": 3,
  "first_anchor": { "story": "word/document.xml", "path": "/body/p[41]", "offset": 0 },
  "message": "frame properties ignored; laid out as a normal paragraph"
}
```

`feature` uses OOXML qualified names (`w:framePr`, `wp:anchor`, `w:docGrid`, `w:compat/w:doNotExpandShiftReturn`, `w:ins`). This is the feature vocabulary shared by all implementations. Implementation-specific concepts use `x-<impl-id>.<name>`.

## 6. Fontsets

Fonts are the largest single source of rendering differences. Two renderers are only comparable when they use the same font files.

- A **fontset** is a set of font files. Its ID is `sha256:` followed by the SHA-256 of the files' SHA-256 hex digests, sorted ascending and joined with `\n`.
- A fontset manifest (`Fontset` in [schemas/common.schema.json](schemas/common.schema.json)) lists each file's name, SHA-256, family names and PostScript names.
- A render request names a fontset directory in `params.fontset`. A candidate renderer MUST use only fonts from that directory and MUST NOT fall back to system fonts. When a font is missing it reports an `environment` warning naming the substitution.
- The reference renderer (Word) uses the system fonts. Its shim records which font files took part in each render, computes that fontset's ID and writes it into provenance. A candidate result counts towards the gate only when its fontset ID matches the reference's.
- Fonts under restrictive licenses stay on the local machine; repositories keep only the manifest.

## 7. Determinism

- An implementation that declares `deterministic: true` MUST produce byte-identical artifacts in `result` for identical input, fontset and commit (time fields in provenance excepted). The conformance suite checks this by repeated runs. Formats that embed times or random identifiers must have them fixed; for PDF see [03 §1.1](03-renderer.md#11-reproducible-pdf-output).
- An implementation that declares `deterministic: false` MUST accept `seed` and SHOULD be stable for a fixed seed. The iterator runs it several times and judges distributions, not single results.

## 8. Platform rules

- **Encoding.** All JSON is UTF-8. Producers MUST NOT write a byte-order mark; consumers SHOULD tolerate one. (Windows PowerShell 5.1 writes UTF-16 or BOM-prefixed UTF-8 by default; PowerShell-based implementations must set the encoding explicitly.)
- **Paths.** Paths in requests and responses MAY use `/` or `\` as separator. Relative paths are relative to the directory containing the request file (for inputs) or to `--out` (for outputs). Consumers MUST NOT assume case sensitivity.
- **Platform tags.** `windows-arm64` (required), `windows-x64`, `linux-x64`, `linux-arm64`, `macos-arm64`.
- **Sessions.** An implementation that needs the interactive desktop (Word, anything that opens a window) MUST be reachable through a shim from non-interactive sessions such as SSH and coding agents, and MUST fail with `environment` rather than hang when no interactive session is available.

## Open questions

- Whether the resident service must multiplex concurrent requests, or one request per process at a time is enough.
- The transport between the Word shim and the in-session worker (named pipe vs. loopback HTTP vs. a spool directory).
