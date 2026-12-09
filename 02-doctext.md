# 02 · DocText and Coordinates

Every component must be able to point at the same character: the editor says "insert here", the renderer says "this glyph came from here", the comparator says "the difference is here". This document defines that shared addressing.

## 1. Stories

The text of a DOCX lives in several independent streams. Each stream is a **story**, identified by its part name, plus an in-part ID where needed:

| Story | Form |
|---|---|
| Main document | `word/document.xml` |
| Headers, footers | `word/header1.xml`, `word/footer2.xml` (by part name, not by section) |
| Footnotes, endnotes | `word/footnotes.xml#3`, `word/endnotes.xml#1` (`#` followed by `w:id`) |
| Comments | `word/comments.xml#7` |

Text boxes (`w:txbxContent`) are not separate stories; they are reached by path inside their host story (below).

## 2. Block paths

Blocks are paragraphs (`w:p`) and tables (`w:tbl`). A block path is an XPath-like path from the story root. **Indexes are 0-based and count only same-named siblings**:

```
/body/p[3]                          4th paragraph of the body
/body/tbl[0]/tr[1]/tc[2]/p[0]       1st paragraph of cell (row 2, col 3) of the 1st table
/body/sdt[0]/p[1]                   2nd paragraph inside the 1st block-level content control
/body/p[5]/txbx[0]/p[0]             1st paragraph of the 1st text box anchored in the 6th paragraph
/p[0]                               headers, notes etc. hold paragraphs directly at the root
```

- Allowed steps: `body`, `p`, `tbl`, `tr`, `tc`, `sdt`, `txbx`.
- `txbx[i]` counts text boxes in the paragraph in order of appearance, whether they come from `w:drawing` or `w:pict`.
- Paragraphs and table rows deleted as tracked changes still occupy their index (paths are computed in the canonical view, §3).
- When a paragraph carries a `w14:paraId` that is unique in its story, anchors also give it as `pid`. **`pid` takes precedence over `path`**: paths shift after edits, `pid` does not. If they disagree, `pid` wins and a warning is issued.

## 3. DocText: the canonical text of a paragraph

Every paragraph has a canonical text called its DocText. Offsets are positions in DocText. The rules follow Word's `Range.Text` conventions as closely as possible so that the reference implementation's shim needs only a small conversion.

### 3.1 Canonical view and projections

DocText is defined in the **canonical view**: it contains everything that is part of the paragraph's text stream, **including text inside tracked deletions** (`w:del` / `w:delText`, `w:moveFrom`) and text inside tracked insertions (`w:ins`, `w:moveTo`), in document order. All offsets, in every interface, are canonical offsets.

Three **projections** are derived from it:

| View | Contains | Typical use |
|---|---|---|
| `canonical` | all text, deleted and inserted | addressing; never shown to people on its own |
| `final` | canonical minus deleted text | "what the document says after accepting all changes"; default for `find` |
| `original` | canonical minus inserted text | "what the document said before the changes" |

A projection is a subsequence of the canonical text, so every character seen in a projection has a canonical offset. Implementations convert projection positions back to canonical offsets before reporting them. For a document without tracked changes, all three views are identical and the distinction costs nothing.

Revisions are reported alongside the text (see the `revisions` field in [04](04-editor.md)) as canonical ranges:

```json
{ "id": "12", "type": "del", "start": 4, "end": 9, "author": "Reviewer", "date": "2026-12-01T10:00:00Z" }
```

Revision `type`: `ins`, `del`, `move_from`, `move_to`, `format` (run properties change, `w:rPrChange`), `para_format` (`w:pPrChange`), `para_mark_ins` / `para_mark_del` (the paragraph mark itself was inserted or deleted). Table-level revisions (row insert/delete, cell changes) are reported on the table block. Revision `id` is the `w:id` in the file; it is only stable within one file version (Word renumbers on save).

A paragraph whose mark is deleted joins the following paragraph in the `final` view. In v1, `find` does not match across such a join.

### 3.2 Character mapping

| OOXML | DocText character |
|---|---|
| `w:t`, `w:delText` | its text |
| `w:tab` (inside a run) | U+0009 |
| `w:br` (default, i.e. textWrapping) | U+000B |
| `w:br w:type="page"` | U+000C |
| `w:br w:type="column"` | U+000E |
| `w:cr` | U+000B |
| `w:noBreakHyphen` | U+001E |
| `w:softHyphen` | U+001F |
| `w:sym` | the code point given by `w:char` (usually private use area); the font is an attribute, not text |
| `w:footnoteReference` / `w:endnoteReference` | U+0002 |
| `w:drawing`, `w:pict`, `w:object` (any inline or floating object) | U+FFFC |
| Field code (`w:instrText`, `w:delInstrText`, `w:fldSimple/@w:instr`) | **not included** |
| Field result (between `separate` and `end`; child runs of `w:fldSimple`) | included |
| `w:fldChar` itself | not included |
| Hidden text (`w:vanish`) | included (it is in the document; whether to show it is the renderer's business) |
| Paragraph mark | **not included**. An offset equal to the DocText length means end of paragraph, before the mark |

Two differences from Word:

- Word's `Range.Start/End` count field codes and field marker characters; DocText does not.
- Word counts UTF-16 code units; DocText counts **Unicode scalar values** (code points). Common CJK characters are unaffected; supplementary-plane characters and most emoji differ by one.

The Word shim performs both conversions, and also maps between Word's revision display state and the canonical view. Other implementations need not care.

### 3.3 Offsets

An offset is a 0-based code point index into the canonical DocText. Ranges are half-open: `[start, end)`.

## 4. Anchors, ranges, selectors

Schema: `Anchor`, `Range`, `FindSelector` in [schemas/common.schema.json](schemas/common.schema.json).

An **anchor** is a position:

```json
{ "story": "word/document.xml", "path": "/body/p[3]", "pid": "1A2B3C4D", "offset": 12 }
```

A **range** is two anchors and may span paragraphs:

```json
{ "start": { "story": "word/document.xml", "path": "/body/p[3]", "offset": 12 },
  "end":   { "story": "word/document.xml", "path": "/body/p[5]", "offset": 0 } }
```

A range within one paragraph has a shorthand:

```json
{ "story": "word/document.xml", "path": "/body/p[3]", "start": 12, "end": 18 }
```

A **block target** points at a whole paragraph or table (for paragraph formatting and table operations):

```json
{ "story": "word/document.xml", "path": "/body/tbl[0]" }
```

A **find selector** serves callers that do not know the exact position. Implementations resolve it to a canonical range before acting:

```json
{ "find": "quarterly report", "occurrence": 2, "match_case": true, "view": "final",
  "within": { "story": "word/document.xml", "path": "/body/tbl[0]" } }
```

- `occurrence` is 1-based. If omitted and there are several matches, the result is `ambiguous_target`.
- `find` is a literal match over the chosen projection (`view`, default `final`). It may span runs, but not paragraphs.
- `within` is optional and may be a story, a block or a range.

## 5. Page coordinates

- Unit: pt (1/72 inch).
- Origin: **top-left corner of the page**, x to the right, y downwards.
- Bounding box: `[x0, y0, x1, y1]` with `x0 < x1`, `y0 < y1`.
- Pages: 0-based `page` index; add 1 only for display.
- Rasters: rendered at the requested `dpi`; pixel = pt × dpi / 72.

Readers of PDF coordinates (origin bottom-left) convert them into this system.

## Open questions

- Whether `w:sdt` should be transparent (absent from paths). Transparency makes paths more stable but makes content-control operations harder to address.
- Headers and footers shared by several sections: whether to add a "section + kind" alias for agents.
- Moves (`w:moveFrom` / `w:moveTo`) are addressed as two separate ranges; whether they need a pairing ID in anchors.
