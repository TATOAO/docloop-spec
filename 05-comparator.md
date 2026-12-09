# 05 · Comparator Interface `comparator/1`

A comparator answers two questions: **where** two sides differ, and **how much**. It is a product in its own right (comparing two DOCX files) and the loss function of the iteration loop. Pure geometry, OCR, small vision models, or combinations of them, are all valid ways to implement it.

## 1. Method `compare`

### Parameters

```json
{
  "mode": "render",
  "left":  { "kind": "render_bundle", "pdf": { "path": "ref/document.pdf", "sha256": "…" },
             "layout": { "path": "ref/layout.json", "sha256": "…" }, "document": { "path": "in.docx", "sha256": "…" } },
  "right": { "kind": "render_bundle", "pdf": { "path": "cand/document.pdf", "sha256": "…" },
             "layout": { "path": "cand/layout.json", "sha256": "…" } },
  "metrics": ["page_count_delta", "page_break_agreement", "line_break_agreement", "glyph_offset_pt"],
  "outputs": ["report.json", "index.html"],
  "tolerance": { "position_pt": 0.5 },
  "options": {}
}
```

| `mode` | Inputs | Purpose |
|---|---|---|
| `render` | Two render bundles (PDF, optional layout IR, optional source DOCX) | Rendering fidelity; visual differences |
| `content` | Two DOCX files | Content and formatting differences, "what changed between these documents"; can produce a redline DOCX |

- By convention the left side is the baseline (reference, older version) and the right side is compared against it.
- **A comparator never calls a renderer.** When rendering is needed, the caller (iterator or product CLI) renders first and hands the bundles over. The comparator's input is therefore fixed, and its results can be cached and audited.
- Both bundles in `render` mode MUST have been rendered with the same `view` (see [03 §2](03-renderer.md#2-revision-and-comment-views)); the comparator returns `invalid_request` otherwise.
- When `document` and `layout` are present, the comparator SHOULD use them to locate differences by DocText anchor; otherwise it falls back to page coordinates only.

### Redline output (`content` mode)

When `outputs` contains `redline.docx`, the comparator writes a copy of the **right** document in which every difference from the left is expressed as tracked changes, as Word's Compare does:

```json
"redline": { "author": "docloop-compare", "date": "2026-12-09T08:00:00Z", "granularity": "word", "base": "right" }
```

- Text differences become `w:ins` / `w:del`; formatting differences become `w:rPrChange` / `w:pPrChange`; table structure differences are marked on rows and cells.
- `granularity`: `word` (default; whole words, as Word's Compare does by default) or `char`.
- `base`: `right` (default; the redline's `final` view equals the right document) or `left`.
- Revisions already present in either input are first accepted (each side is compared in its `final` view) unless `options["x-…"]` says otherwise. Comparing documents whose tracked changes themselves differ is reported by `revision.*` diff kinds, not by the redline.
- Word's `Application.CompareDocuments` is the reference for redline output; the conformance suite compares a candidate redline with Word's in all three views.

### Result

```json
{
  "report": { "path": "report.json", "sha256": "…" },
  "html": { "path": "index.html", "sha256": "…" },
  "redline": { "path": "redline.docx", "sha256": "…" }
}
```

## 2. Diff report (`report.json`)

Schema: `Report` in [schemas/diff.schema.json](schemas/diff.schema.json).

```json
{
  "schema": "docloop.diff/1",
  "mode": "render",
  "view": { "revisions": "final", "comments": false },
  "left":  { "sha256": "…", "page_count": 12 },
  "right": { "sha256": "…", "page_count": 13 },
  "metrics": {
    "page_count_delta": { "value": 1 },
    "line_break_agreement": { "value": 0.912, "n": 418 },
    "glyph_offset_pt": { "value": 0.21, "p95": 1.8, "max": 14.0, "n": 15022 }
  },
  "first_divergence": "d0",
  "diffs": [
    {
      "id": "d0",
      "kind": "layout.line_break",
      "level": 2,
      "severity": 0.6,
      "confidence": 1.0,
      "root_cause": true,
      "left":  { "page": 2, "bbox": [90, 300, 505, 316], "anchor": { "story": "word/document.xml", "path": "/body/p[31]", "offset": 58 } },
      "right": { "page": 2, "bbox": [90, 300, 505, 316], "anchor": { "story": "word/document.xml", "path": "/body/p[31]", "offset": 57 } },
      "message": "line starts one character earlier",
      "features": ["w:jc", "x-loupe-geom.cjk-punct-compress"]
    },
    {
      "id": "d1",
      "kind": "layout.page_break",
      "level": 1,
      "severity": 0.9,
      "confidence": 1.0,
      "root_cause": false,
      "caused_by": "d0"
    }
  ]
}
```

### Diff fields

| Field | Meaning |
|---|---|
| `kind` | Diff kind, see below |
| `level` | 0 page count, 1 page breaks, 2 line breaks, 3 glyph positions, 4 visual (matching the layout IR levels) |
| `severity` | 0–1, larger is worse. Each comparator defines its own formula, but it MUST be monotonic: a larger difference of the same kind never gets a lower value |
| `confidence` | 0–1. 1 when an algorithm decides with certainty; a model's judgement MUST report its real confidence |
| `root_cause` / `caused_by` | In document flow order, the first divergence is a root cause; differences inferred to be its knock-on effects point back with `caused_by` |
| `left` / `right` | Location on each side: `page`, `bbox`, optional `anchor` or `range`, optional `text`. For differences present on one side only (insertions, deletions) the other side MAY be `null` or an insertion point |
| `features` | Document features (OOXML qualified names) suspected to be involved, for clustering by the iterator |
| `evidence` | Optional implementation-specific evidence: crop paths, raw model output, intermediate values |

### Diff kinds

| kind | Mode |
|---|---|
| `content.insert` / `content.delete` / `content.replace` / `content.move` | content, render |
| `format.char` / `format.para` / `format.style` | content |
| `structure.table` / `structure.section` / `structure.object` | content |
| `revision.insert` / `revision.delete` / `revision.change` | content: the sets of tracked changes differ (one side has a revision the other lacks, or the same revision differs in type, author or range) |
| `comment.insert` / `comment.delete` / `comment.change` | content |
| `layout.page_count` / `layout.page_break` / `layout.line_break` / `layout.position` | render |
| `visual.region` | render: a region difference found by pixels or a vision model that fits none of the above |

Extensions use `x-<impl-id>.<name>`.

## 3. Standard metrics

Metric names form a global vocabulary. The iterator aggregates results of different comparators by name, so **a metric name has the same definition in every implementation**. Comparators declare which metrics they compute; none is required to compute all.

| Metric | Definition | Requires |
|---|---|---|
| `page_count_delta` | right page count − left page count | PDF |
| `page_break_agreement` | Fraction of left pages whose first line's start anchor is also the start anchor of some page's first line on the right | layout IR ≥ 1 on both sides |
| `line_break_agreement` | Fraction of left lines (main story only) whose start anchor is also the start anchor of some line on the right | layout IR ≥ 1 on both sides |
| `first_divergence_rank` | Index of the line holding the first root-cause difference in left document flow, divided by the number of left lines; 1 when there is no difference. Closer to 1 is better | layout IR ≥ 1 on both sides |
| `glyph_offset_pt` | After aligning by DocText, the Euclidean distance between the pen positions of the same character on both sides. `value` is the mean; also report `p95`, `max` | layout IR ≥ 2 on both sides, or extractable from PDF |
| `text_cer` | Character error rate of visible text (edit distance ÷ left character count) | PDF |
| `pixel_diff_ratio` | Share of pixels at the requested `dpi` whose grey-level difference exceeds the threshold | PDF |
| `ssim_min` | Minimum per-page SSIM | PDF |
| `visual_region_count` | Number of `visual.region` diffs | any |
| `revision_agreement` | Fraction of left revisions matched on the right by type, author and canonical range | content mode |

Adding a standard metric requires a change to this specification. Implementation-specific metrics use `x-<impl-id>.<name>`; by default the iterator does not use them for gating.

## 4. Model-assisted comparators

Allowed, and encouraged as a complement to pure algorithms. Requirements:

- with `determinism.deterministic: false`, accept `seed`;
- fill in `confidence` honestly for every diff;
- pin model files by SHA-256 in `requirements.models`; a new model is a new version;
- when computing standard metrics, models may only be used to locate and classify; **the metric values themselves MUST be reproducible by a deterministic algorithm**. A model's own findings are reported as `visual.region` diffs and `x-` metrics.

## 5. Validating a comparator

A comparator is a measuring instrument and must not be calibrated against the thing it measures. Every comparator version must pass:

- **Self-comparison**: a bundle compared with itself gives ideal values for every standard metric and an empty `diffs`.
- **Perturbation**: known perturbations injected into a reference bundle (glyph shifts of 0.25–5 pt, one character replaced, the last character of a line pushed to the next, two pages swapped, an image removed, a revision mark recoloured) MUST be detected, with `root_cause` pointing at the injected location.
- **Noise floor**: differences between repeated reference renders of the same document (and, where available, between reference builds) calibrate the lower bound of each metric's tolerance.

These samples and their expected results belong to the conformance suite, maintained independently of the corpus and the loop. **A change made by the iterator to a renderer or editor MUST NOT also change the version of the judge comparator used by the gate.**

## 6. Capabilities

```json
"capabilities": {
  "comparator": {
    "modes": ["render", "content"],
    "inputs": ["render_bundle", "docx"],
    "min_layout_level": 0,
    "metrics": ["page_count_delta", "line_break_agreement", "pixel_diff_ratio", "revision_agreement"],
    "outputs": ["report.json", "index.html", "redline.docx"]
  }
}
```

## Open questions

- How results of several comparators are merged into one report (ensembles). For now the iterator calls each separately and records each separately; merging is not specified at the interface.
- Author and timestamp conventions for redlines produced inside the loop versus for end users.
