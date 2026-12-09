# DocLoop Interface Specification (draft v0.2)

This specification defines **boundaries, not internals**.

Editors/renderers, comparators and iterators may each have several competing implementations: a layout engine written from scratch in Rust, a baseline that wraps LibreOffice, a purely geometric comparator, a comparator assisted by small vision models, and real Microsoft Word. The specification does not care which language, architecture or models an implementation uses. It only requires that every implementation speak the same language at the interface, so that the iterator can put any of them into the same loop, score it, swap it and retire it.

The key words MUST, MUST NOT, SHOULD and MAY are used as in RFC 2119.

## Projects

| Repository | Role |
|---|---|
| [docloop-spec](https://github.com/TATOAO/docloop-spec) | This specification, the Word reference implementation and the conformance suite |
| [docloop-press](https://github.com/TATOAO/docloop-press) | DOCX editor and renderer for people and agents |
| [docloop-loupe](https://github.com/TATOAO/docloop-loupe) | Comparator: page-by-page and content differences, down to the character |
| [docloop-ratchet](https://github.com/TATOAO/docloop-ratchet) | Iteration loop: improves implementations against Word, one gated change at a time |

## Design principles

1. **A protocol, not a framework.** Interfaces are JSON and files across a process boundary. No shared library is required. Any executable that reads and writes JSON can be an implementation.
2. **Word is just another implementation.** Microsoft Word for Windows implements the renderer and editor interfaces with `role: reference`, through the same protocol as every candidate. There is no side channel between reference and candidates.
3. **One coordinate system.** Every component points at document content the same way (DocText anchors, see [02](02-doctext.md)) and at page positions the same way (pt, top-left origin). This is what makes different implementations comparable.
4. **Declared capabilities, not assumed ones.** Implementations declare what they support (layout IR level, edit operations, metrics, revision views). They MAY leave things out, but MUST declare it honestly and MUST report it when they meet it at run time.
5. **Reproducible and traceable.** Every output carries provenance: implementation ID, commit, fontset hash, input hashes. Non-deterministic implementations (for example, those containing models) MUST say so and MUST accept a seed.
6. **A black-box conformance suite is the only admission ticket.** Whether an implementation conforms is decided by the conformance suite, regardless of how it works inside.

## Reference platform

- The canonical reference is **Microsoft Word for Windows** (Microsoft 365 channel), at a pinned build. Word for Mac is not a reference.
- The reference host is a **Windows 11 ARM64** machine (`windows-arm64`) with Word at a pinned build. Official evaluations run there; contributors may develop anywhere and work against published references ([07 §8](07-collaboration.md#8-the-reference-host)). Implementations MAY support other platforms but MUST run on `windows-arm64`.
- Word only works reliably in an interactive desktop session. SSH sessions and coding agents run outside that session, so the Word reference is exposed through a resident worker in the interactive session (see [03 §4](03-renderer.md#4-additional-obligations-of-a-reference-renderer)).

## Documents

| Document | Contents |
|---|---|
| [01-protocol.md](01-protocol.md) | Implementation manifest, invocation, request/response envelope, errors, warnings, provenance, fontsets, platform rules |
| [02-doctext.md](02-doctext.md) | DocText canonical text, revisions and views, anchors, ranges, selectors, page coordinates |
| [03-renderer.md](03-renderer.md) | Renderer interface, render bundle, layout IR levels, revision markup rendering |
| [04-editor.md](04-editor.md) | Editor interface: inspect / apply, operations, tracked editing, Word equivalents |
| [05-comparator.md](05-comparator.md) | Comparator interface, diff report, redline output, standard metrics, model-assisted comparators |
| [06-loop.md](06-loop.md) | Corpus manifest, implementation registry, branch and tag conventions, run and gate records |
| [07-collaboration.md](07-collaboration.md) | Roles, task claiming and handover, change classes and evidence, rules for coding agents, review and merge |
| [08-corpus-intake.md](08-corpus-intake.md) | How documents enter the corpus: channels, consent, screening of untrusted files, triage, scrubbing, retention, public data layout |
| [schemas/](schemas/) | JSON Schemas (Draft 2020-12) for all of the above |
| [ops/catalog.json](ops/catalog.json) | Edit operation catalog with Word VBA equivalents |
| [examples/](examples/) | Valid and invalid instances used by the checker |

## Three interfaces, many implementations

```
              ┌──────────── implementation registry (06) ────────────┐
              │                                                       │
 renderer/1 ──┤ word-win (reference) · lo-bridge · press-rs · …
 editor/1   ──┤ word-win (reference) · press-rs · …
 comparator/1─┤ loupe-geom · loupe-vlm · loupe-ocr · …
              │                                                       │
              └─────────── the iterator calls only through interfaces ┘
```

One implementation MAY implement several interfaces (for example `press-rs` as both renderer and editor) and declares each in its manifest.

## Versioning

- The specification uses semantic versioning. It is `0.x` now; incompatible changes are allowed until `1.0`.
- Each interface has its own major version: `renderer/1`, `editor/1`, `comparator/1`. Every JSON document carries a `schema` field, for example `"schema": "docloop.layout/1"`.
- The operation catalog (`ops/catalog.json`) is versioned separately and is append-only. Retired operations are marked `deprecated`, never removed.
- Extensions: any object MAY carry fields starting with `x-`; any enumerated value MAY be extended with values of the form `x-<impl-id>.<name>`. Consumers MUST ignore `x-` content they do not understand.

## Out of scope for now

- **PDF editing** (annotations, page operations, redaction, forms). It will become a separate `pdf-editor/1` interface after the DOCX pipeline is stable.
- **Incremental rendering** for an interactive editor.

## Checking

```sh
python tools/check.py
```

The checker verifies that every schema is valid, that every valid example in `examples/` passes and every invalid one is rejected, and that every operation in the catalog has a valid argument schema and a VBA template that only uses declared arguments and helpers. Run it after any change. It needs `jsonschema` 4.18 or later.

## Contributing

People and coding agents are both welcome. Read [CONTRIBUTING.md](CONTRIBUTING.md); agents start at [AGENTS.md](AGENTS.md). The rules are in [07-collaboration.md](07-collaboration.md).

## Reference implementation

[`impls/word-win`](impls/word-win) is the reference renderer: `renderer/1` backed by Microsoft Word for Windows. It lives here, next to the specification, because its behaviour is the ground truth that the specification describes; candidate implementations live in their own repositories.

## Open questions

Each document ends with its own open questions.

## License

Apache License 2.0. See [LICENSE](LICENSE).

If you redistribute this specification, its tools or a work derived from them, including in a commercial product, Apache-2.0 section 4(d) requires you to include the attribution in [NOTICE](NOTICE) in your documentation or wherever your third-party notices appear. If you use it in research or a publication, please cite it using [CITATION.cff](CITATION.cff).
