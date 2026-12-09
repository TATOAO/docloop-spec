# 03 · Renderer Interface `renderer/1`

A renderer lays out a DOCX into pages. Word, a LibreOffice wrapper and a from-scratch engine are all renderers.

## 1. Method `render`

### Parameters

```json
{
  "document": { "path": "in/report.docx", "sha256": "…" },
  "fontset": { "path": "fonts/win11-2026-12", "id": "sha256:…" },
  "view": { "revisions": "markup", "markup_mode": "inline", "comments": false },
  "outputs": ["pdf", "layout", "png"],
  "layout_level": 2,
  "dpi": 96,
  "pages": null,
  "options": {}
}
```

| Field | Meaning |
|---|---|
| `document` | Input DOCX |
| `fontset` | Fontset directory and ID ([01 §6](01-protocol.md#6-fontsets)). OPTIONAL in the schema: a candidate renderer MUST reject a request without it (`invalid_request`); a reference renderer uses the fonts installed with it, records the fontset it actually used, and warns when a given ID differs |
| `view` | How tracked changes and comments are shown (§2). Default: `{ "revisions": "final", "comments": false }` |
| `outputs` | Requested artifacts. `pdf` is REQUIRED; `layout` and `png` according to declared capabilities |
| `layout_level` | Desired layout IR level; the implementation does its best within its capabilities and states the actual level in the result |
| `dpi` | Resolution of `png` |
| `pages` | `null` for all pages, otherwise an array of page indexes. An implementation that must lay out the whole document to know a page's content may do so and emit only the requested pages |
| `options` | Implementation-specific options; keys MUST carry the `x-<impl-id>.` prefix |

### Result

```json
{
  "pdf": { "path": "document.pdf", "sha256": "…" },
  "layout": { "path": "layout.json", "sha256": "…", "level": 2 },
  "png": [{ "page": 0, "path": "pages/0000.png", "sha256": "…" }],
  "page_count": 12,
  "view": { "revisions": "markup", "markup_mode": "inline", "comments": false }
}
```

`result.view` echoes the view actually rendered.

### 1.1 Reproducible PDF output

Every renderer MUST write PDFs whose volatile metadata is fixed, so that a deterministic renderer can produce byte-identical files ([01 §7](01-protocol.md#7-determinism)):

- `/CreationDate` and `/ModDate` in the document information dictionary, and the XMP `xmp:CreateDate`, `xmp:ModifyDate` and `xmp:MetadataDate`, are 2000-01-01T00:00:00+00:00;
- the trailer `/ID` and the XMP `xmpMM:DocumentID` / `xmpMM:InstanceID` are derived from the file's content (for example from the SHA-256 of the file with these fields zeroed), never from time or randomness.

A renderer that post-processes another program's PDF (as the Word reference does) SHOULD change only these fields, in place, so that every other byte stays as the program wrote it.

Output directory:

```
<out>/
  response.json
  document.pdf
  layout.json
  pages/0000.png …
```

## 2. Revision and comment views

| `view.revisions` | What is laid out |
|---|---|
| `final` | The `final` projection: deletions removed, insertions shown as plain text, no change marks |
| `original` | The `original` projection: insertions removed, deletions shown as plain text, no change marks |
| `markup` | Canonical text with change marks: insertions underlined and coloured, deletions struck through and coloured, change bars in the margin |

| `view.markup_mode` (only with `markup`) | Meaning |
|---|---|
| `inline` | Deletions and formatting changes are shown in the text flow. Without comments there is no markup pane and page geometry is unchanged |
| `balloons` | Deletions and formatting changes are shown as balloons in a markup pane in the margin, as Word's "All Markup" with balloons |

`view.comments` (only with `markup`; ignored, and echoed as `false`, otherwise): whether comments are shown. Shown comments are always balloons in the markup pane, in both modes.

Whenever there is a markup pane (`balloons`, or `inline` with comments shown), Word scales the page body down to make room: on Word 16.0.20625 with A4 and 1-inch margins, to about 75 %, moving the left text edge from 72 pt to 54 pt. Geometry therefore differs between views, and a comparator compares a candidate only with a reference rendered in the same view.

Markup colours: the reference renders with Word's default "By author" colouring. How Word assigns colours to authors is not yet characterised (see open questions); until it is, comparators treat markup colour differences as `visual.region` with low severity, and the conformance suite records Word's observed assignments.

Capability levels: `final` is REQUIRED. `markup` with `inline` is REQUIRED for `renderer/1` conformance of implementations that declare `revisions: true`. `original` and `balloons` are OPTIONAL.

## 3. Layout IR (`layout.json`)

Schema: [schemas/layout.schema.json](schemas/layout.schema.json).

The layout IR is the main currency between renderers and comparators. PDF is for people; the layout IR is for machines. It has four levels; **each level includes everything of the level below**:

| Level | Content | Enables | Typical source |
|---|---|---|---|
| 0 | PDF only, no `layout.json` | pixel and vision-model comparison | any renderer |
| 1 | Page sizes; per page, lines with box, baseline, text and **start/end anchors** | page count, page breaks, line breaks | Word (probing lines via its object model); candidate engines |
| 2 | Per line, glyphs: characters, position, advance, font, size | glyph displacement | candidate engines; or extracted from PDF and aligned |
| 3 | Per glyph, its source anchor; non-text objects (images, table borders, shading, change bars, balloons) with box and source | root cause down to a specific run or object | candidate engines |

```json
{
  "schema": "docloop.layout/1",
  "level": 3,
  "unit": "pt",
  "origin": "top-left",
  "document_sha256": "…",
  "view": { "revisions": "markup", "markup_mode": "inline", "comments": false },
  "fonts": {
    "f0": { "family": "SimSun", "postscript": "SimSun", "file_sha256": "…" }
  },
  "pages": [
    {
      "index": 0,
      "width": 595.3,
      "height": 841.9,
      "section": 0,
      "lines": [
        {
          "bbox": [90.0, 72.0, 505.3, 87.6],
          "baseline": 84.1,
          "text": "Chapter 1 General",
          "start": { "story": "word/document.xml", "path": "/body/p[0]", "offset": 0 },
          "end":   { "story": "word/document.xml", "path": "/body/p[0]", "offset": 17 },
          "glyphs": [
            { "c": "C", "x": 90.0, "y": 84.1, "w": 8.9, "font": "f0", "size": 15.75,
              "src": { "story": "word/document.xml", "path": "/body/p[0]", "offset": 0 } }
          ]
        }
      ],
      "objects": [
        { "kind": "image", "bbox": [90, 120, 300, 260],
          "src": { "story": "word/document.xml", "path": "/body/p[2]", "offset": 0 } },
        { "kind": "change_bar", "bbox": [60, 300, 61, 316] }
      ]
    }
  ]
}
```

Rules:

- A line's `start` / `end` are canonical anchors, `end` exclusive. When a paragraph wraps onto several lines, the `end` of one line equals the `start` of the next.
- In `final` and `original` views, a line's anchors still use canonical offsets; characters that the view hides are simply absent from `text` and `glyphs`. Consequently a line may span a canonical range wider than its visible text.
- A glyph's `c` is the character sequence it represents (a ligature may be several characters). `x` is the pen position, `y` the baseline, `w` the advance. In `markup` view, glyphs of revised text carry `rev` with the revision `id` and `type`.
- Lines from headers, footers and notes are listed on their page's `lines`, distinguished by the anchor's `story`. Balloon text lines carry `"region": "markup_pane"`.
- Hidden text produces no lines or glyphs.
- `objects.kind`: `image`, `shape`, `chart`, `table_border`, `shading`, `underline`, `strikethrough`, `field_shading`, `change_bar`, `balloon`, `comment_mark`; extensible.

## 4. Additional obligations of a reference renderer

A renderer with `role: reference` (Word) MUST also:

- Pin and record its program build (for example `Microsoft Word 16.0.20625.20174`, Windows ARM64) in provenance `host.reference_build`. A change of build is a change of ground truth; the iterator invalidates its cache.
- Fix its export settings and record them in provenance `host.export_settings`. Recommended Word settings:
  - `ExportAsFixedFormat`: `OptimizeFor=wdExportOptimizeForPrint`, `DocStructureTags=False`, `BitmapMissingFonts=True`; `Item=wdExportDocumentContent` for `final` / `original`, `Item=wdExportDocumentWithMarkup` for `markup`. Structure tags are off because Word's tagging is not reproducible: the same document exported twice in one Word instance was tagged once with a table header row and once without;
  - open documents read-only, without updating links, with `DisplayAlerts=wdAlertsNone`, after removing the Mark of the Web so Protected View does not intervene;
  - `Options.UpdateFieldsAtPrint = False`, `Options.UpdateLinksAtPrint = False` (so dates, TOCs etc. are not rewritten during export);
  - `View.Type = wdPrintView`;
  - for `final` / `original`: `View.RevisionsFilter.Markup = wdRevisionsMarkupNone` and `View.RevisionsFilter.View = wdRevisionsViewFinal` / `wdRevisionsViewOriginal`;
  - for `markup`: `View.RevisionsFilter.Markup = wdRevisionsMarkupAll`, `View.RevisionsFilter.View = wdRevisionsViewFinal`, `View.MarkupMode = wdInLineRevisions` (inline) or `wdBalloonRevisions` (balloons); author colours left at "By author". `View.ShowComments` does not affect the export, so `comments: false` is implemented by deleting all comments from the unsaved, read-only copy before exporting;
  - after changing view settings, set `View.Type` to `wdNormalView` and back to `wdPrintView`, then read the settings back. Without this re-layout Word exports with the markup mode and revisions view of the *previous* export (measured on 16.0.20625);
  - fix the PDF metadata as in §1.1.
- Produce level-1 layout IR from Word's own layout, not by reverse-engineering the PDF: walk lines via `Range.Information(wdActiveEndAdjustedPageNumber)`, `wdVerticalPositionRelativeToPage`, `wdHorizontalPositionRelativeToPage`, and convert Word character positions to canonical DocText anchors ([02 §3.2](02-doctext.md#32-character-mapping)).
- Run Word only inside the interactive console session, as a resident worker started at logon. Callers in SSH or agent sessions reach it through the shim ([01 §2.3](01-protocol.md#23-out-of-process-and-out-of-session-implementations)). The worker MUST enforce a per-job timeout, kill and restart Word after a timeout or crash, and report `environment` when no interactive session exists.

## 5. Capabilities

```json
"capabilities": {
  "renderer": {
    "outputs": ["pdf", "layout", "png"],
    "max_layout_level": 3,
    "views": { "revisions": ["final", "markup"], "markup_modes": ["inline"], "comments": true },
    "features": { "supported": ["w:tbl", "w:numPr", "w:ins", "w:del"], "unsupported": ["w:framePr", "wp:anchor"] }
  }
}
```

`features` is informational; run-time warnings ([01 §5](01-protocol.md#5-warnings-and-feature-reports)) are authoritative.

## Open questions

- Whether "PDF → layout IR" extraction should become its own interface so comparators can share extractors.
- How glyph `c` is reported when a PDF lacks ToUnicode data.
- Whether to require `balloons` before `renderer/1` reaches 1.0.
- How Word assigns "By author" colours (order of first appearance, author list in `people.xml`, or session order); to be measured on the reference and then made normative.
