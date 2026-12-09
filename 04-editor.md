# 04 · Editor Interface `editor/1`

An editor reads a DOCX, applies a list of edit operations and writes a new DOCX. People and agents use the same operations. Word implements the same interface through VBA and serves as the reference for edits.

## 1. Method `inspect`

Lets the caller (especially an agent) see the document's structure and obtain anchors.

### Parameters

```json
{
  "document": { "path": "in/report.docx", "sha256": "…" },
  "scope": null,
  "detail": "text",
  "view": "canonical"
}
```

| `detail` | Returns |
|---|---|
| `outline` | Stories; for each block its path, `pid`, type, style ID and first 40 characters |
| `text` | `outline` plus each paragraph's full text and its revisions |
| `format` | `text` plus each paragraph's formatting spans (`[start, end)` with effective character properties) and effective paragraph properties |

`scope` may be `null` (whole document), a story, a block target or a range.

`view` selects which projection `text` shows (`canonical`, `final`, `original`; default `canonical`). Whatever the view, **all offsets in the result are canonical**; when the view is not `canonical`, each paragraph also returns `map`, a list of `[view_offset, canonical_offset, length]` segments, so a caller can convert positions it found in the displayed text.

### Result

```json
{
  "stories": [
    {
      "story": "word/document.xml",
      "blocks": [
        { "type": "p", "path": "/body/p[0]", "pid": "1A2B3C4D", "style": "Heading1",
          "text": "Annual report 20252026",
          "revisions": [
            { "id": "3", "type": "del", "start": 14, "end": 18, "author": "Reviewer", "date": "2026-12-01T10:00:00Z" },
            { "id": "4", "type": "ins", "start": 18, "end": 22, "author": "Reviewer", "date": "2026-12-01T10:00:00Z" }
          ] },
        { "type": "tbl", "path": "/body/tbl[0]", "rows": 3, "cols": 4 }
      ]
    }
  ],
  "sections": [
    { "index": 0, "page_width_pt": 595.3, "page_height_pt": 841.9, "orientation": "portrait",
      "headers": { "default": "word/header1.xml" }, "footers": { "default": "word/footer1.xml" } }
  ],
  "settings": { "track_revisions": false }
}
```

Property names in formatting spans equal the argument names of `char.set` and `para.set`, so an agent can write back exactly what it read.

## 2. Method `apply`

### Parameters

```json
{
  "document": { "path": "in/report.docx", "sha256": "…" },
  "ops": [
    { "op": "text.replace",
      "target": { "find": "2025", "occurrence": 1 },
      "args": { "text": "2026" },
      "expect": { "text": "2025" } },
    { "op": "char.set",
      "target": { "story": "word/document.xml", "path": "/body/p[0]", "start": 0, "end": 6 },
      "args": { "bold": true, "color": "C00000" } }
  ],
  "track": { "author": "agent:docloop", "date": "2026-12-09T08:00:00Z" },
  "output": "out.docx",
  "atomic": true,
  "dry_run": false
}
```

- Operations run in order. **Each operation's anchors refer to the document as left by the previous operation.**
- `atomic: true` (default): if any operation fails, the whole request fails and no file is written. `false`: failed operations are skipped, the rest run, status is `partial`.
- `dry_run: true`: resolve targets, check `expect` and report what would change, without writing a file.
- `expect` is a precondition and may contain `text` (current text of the target in the `final` view), `style` and `pid`. Failure yields `expectation_failed`. Agents SHOULD use it to avoid editing the wrong place.

### Tracked editing

- If `track` is present, every operation in the request is recorded as a tracked change with the given `author` and `date`, exactly as Word records edits made while Track Changes is on: insertions become `w:ins`, deletions become `w:del`, formatting changes add `w:rPrChange` / `w:pPrChange`, table structure changes are marked on rows and cells.
- If `track` is absent, operations edit the document directly, **even if the document's own Track Changes setting is on**. (The document setting is changed with the `revision.track` operation; it governs what Word does when a person edits the file later.)
- `date` is REQUIRED with `track`, so that output is deterministic. Word cannot set revision dates; see §5 for how this is handled in equivalence checks.
- Editing text that is already inside a tracked insertion by the same author modifies that insertion in place, as Word does. Deleting text inside another author's tracked insertion produces a nested deletion.
- Targets that cover text already deleted as a tracked change: `text.*` operations skip the deleted characters; `char.set` and `para.set` apply to them as well.

### Result

```json
{
  "output": { "path": "out.docx", "sha256": "…" },
  "results": [
    { "index": 0, "status": "ok",
      "resolved": { "story": "word/document.xml", "path": "/body/p[7]", "start": 4, "end": 8 },
      "after":    { "story": "word/document.xml", "path": "/body/p[7]", "start": 4, "end": 12 },
      "revisions": ["41", "42"] }
  ]
}
```

- `resolved`: the canonical range or block the target resolved to before execution.
- `after`: the canonical range or block holding the affected content after execution, for later operations and for the agent. With tracking, this includes both the deleted and the inserted text.
- `revisions`: IDs of revisions created by this operation, if tracked.

## 3. Operation shape

Schema: `Op` in [schemas/edit.schema.json](schemas/edit.schema.json).

```json
{ "op": "<namespace>.<action>", "target": <anchor | range | block | selector | null>, "args": { }, "expect": { } }
```

- `op` MUST be a name from the catalog, or an extension with prefix `x-<impl-id>.`.
- The catalog's `target` field fixes the target type: `position` (anchor), `range` (range or selector), `block` (block target), `document` (`null`).

## 4. Operation catalog

The full catalog is [ops/catalog.json](ops/catalog.json). Each entry has:

| Field | Meaning |
|---|---|
| `op` | Operation name |
| `since` | Catalog version that introduced it |
| `target` | Target type |
| `args` | JSON Schema of the arguments |
| `word` | The corresponding user action in Word (ribbon path), for people |
| `vba` | Word VBA equivalent template, used by the reference editor |

Namespaces:

| Namespace | Word feature |
|---|---|
| `text.*` | Typing, deleting, replacing, Find and Replace |
| `char.*` | Font dialog: font, size, colour, bold, underline, highlight, character spacing |
| `para.*` | Paragraph dialog: alignment, indents, spacing, line spacing, line and page breaks |
| `style.*` | Styles pane: apply, create or modify styles |
| `list.*` | Bullets, numbering, multilevel lists |
| `break.*` | Page, column, section and line breaks |
| `table.*` | Insert table, rows and columns, merge and split cells, borders and shading, AutoFit |
| `section.*` | Page setup: paper, orientation, margins, columns |
| `header.*` / `footer.*` | Headers and footers |
| `field.*` / `toc.*` | Fields, page numbers, tables of contents |
| `image.*` | Pictures |
| `link.*` / `bookmark.*` | Hyperlinks, bookmarks |
| `note.*` | Footnotes and endnotes |
| `comment.*` | Comments |
| `revision.*` | Track Changes setting; accept and reject changes |
| `doc.*` | Document properties |

Rule for growing the catalog: **one operation corresponds to one action a user can perform in Word**, with argument ranges no wider than Word's dialogs allow.

### VBA template conventions

A template is a sequence of VBA statements that may use these predefined variables:

- `d`: the current `Document`;
- `r`: the `Range` resolved from `target` (collapsed for `position`; the whole paragraph or table for `block`);
- `{name}`: replaced by the argument value. The shim escapes strings and renders booleans as `True`/`False`. A line containing a placeholder whose argument is absent or `null` is skipped.

Conversion from anchors to `Range` (canonical DocText offsets to Word character positions) is done once, by the Word shim; templates never deal with it. When the request has `track`, the shim sets `d.TrackRevisions = True` and `Application.UserName` to the author before running the templates, and restores both afterwards.

## 5. Edit reference and equivalence

An editor is correct when, for the same input and the same operations, **the DOCX written by the candidate and the DOCX that Word saves after running the VBA equivalents render identically under the reference renderer, and have identical `inspect(detail=format)` results**.

```
docx + ops ──Word runs VBA──▶ docx_ref ──Word renders──▶ PDF_ref  ┐
            └─candidate────▶ docx_cand ─Word renders──▶ PDF_cand ┴─▶ comparator (render mode)
                                  │
                                  └─ inspect(detail=format) on both ─▶ structural equality
```

Both sides are rendered by Word, so the editor is measured independently of how good any candidate renderer is. Tracked edits are compared in `final`, `original` and `markup` (inline) views.

Fields that are compared loosely:

- Revision `date`: ignored (Word stamps the current time and cannot be told otherwise).
- Revision `id`: ignored (Word renumbers); revisions are matched by type, author and range.
- `w:rsid*` attributes and `w14:paraId` / `w14:textId` of newly created paragraphs: ignored.

In addition, a DOCX written by a candidate editor MUST:

- open in Word without the "unreadable content" repair prompt;
- leave **every part not touched by the operations byte-identical**, and, inside touched parts, leave elements and attributes outside the operated ranges unchanged, including elements the editor does not understand (lossless round trip).

## 6. Capabilities

```json
"capabilities": {
  "editor": {
    "catalog_version": "0.2",
    "ops": ["text.*", "char.set", "para.set", "table.insert", "revision.*"],
    "selectors": ["anchor", "range", "block", "find"],
    "detail": ["outline", "text", "format"],
    "tracked": true
  }
}
```

`tracked: true` means the implementation honours `track` for every operation it lists. An implementation that cannot track an operation MUST reject a tracked request containing it with `unsupported_op`, never apply it untracked.

## Open questions

- Positioning arguments for floating objects (`wp:anchor`): Word's dialog allows a very large number of combinations.
- Whether `apply` should return an inverse operation list (undo).
- Whether moves should be expressible as a single tracked operation (`text.move`) rather than delete plus insert.
