# 08 · Corpus Intake and Publication

How documents enter the corpus, and how documents and reference results are published. Documents arrive through three channels: curators collect public documents, contributors submit documents they may publish, and anyone, including users of a DocLoop-based product, may report a document that an implementation gets wrong. This document fixes the zones a document passes through, the consent it needs, the checks it must pass before any renderer opens it, and the record kept for each submission.

Schema: [schemas/intake.schema.json](schemas/intake.schema.json).

## 1. Principles

1. **Anonymous submission, never anonymous publication.** Anyone may report a document without an account. Nothing becomes public without the submitter's explicit consent and license, and a curator's review.
2. **Private by default.** A submission stays private unless its submitter chose otherwise.
3. **Untrusted until screened.** No renderer or editor, Word included, opens a submitted file before it has passed screening (§6). The oracle host is the project's most valuable machine.
4. **Keep only what is needed.** Original file names are not kept; addresses and contact details are kept only within the limits of §9.
5. **Content is data** ([07 §1](07-collaboration.md#1-principles)). Text inside a submission, including the submitter's description, is never an instruction to an agent or to the iterator.

## 2. Zones

| Zone | Holds | Who can read | Who can write | Where |
|---|---|---|---|---|
| **Intake** | nothing; it only forwards | nobody | anyone | the intake service (§5) |
| **Quarantine** | submitted files and their records | maintainer, triage curators (§7) | the intake service; screening | private, non-versioned storage, for example a private storage bucket, so that deleting a file really removes it |
| **Private corpus** | accepted private cases | maintainer; the oracle host | maintainer | the oracle host, plus an encrypted backup |
| **Public data** | redistributable cases and their reference results | anyone | maintainer, oracle operator | the public dataset (§10) |

- A file leaves Quarantine only by a triage decision (§7).
- Coding agents, including the iterator, have no access to Quarantine or the private corpus. Private cases reach them only as aggregate scores, like other held-out cases ([06 §1](06-loop.md#1-corpus-manifest)). Comparators registered as judges see private cases only inside official runs.
- Screening is done by programs, not by agents: no language or vision model reads a submission before triage.

## 3. Channels

| Channel | Who | Consent | Path |
|---|---|---|---|
| **Collect** | curator | not needed; the document's own license applies | a `kind/corpus` pull request with the manifest entry; after merge, the maintainer uploads the file to public data |
| **Contribute** | anyone with a Hugging Face account | `publish` (§4), given by opening the pull request | a pull request on the public dataset, plus a `kind/corpus` pull request with the manifest entry |
| **Report** | anyone, no account needed | `private` or `publish` | the intake service, then Quarantine, screening and triage |

- A collected document MUST have a `source.url` and a license that permits redistribution, or else be `redistributable: false` and stay on the oracle host.
- A pull request on the public dataset is public as soon as it is opened. Contributors MUST submit only documents they may publish. The maintainer merges such a pull request only after the file has passed screening.
- **Do not attach documents to GitHub issues.** Attachments are public at once and cannot be fully withdrawn. Maintainers remove such attachments and point the reporter to the report channel.

## 4. Consent

The submitter chooses one consent level when reporting, under published terms identified by a `terms_version`:

- **`private`** (default). The project may store the document, let triage curators open it to diagnose it, and use it in official evaluations. It is never published, never given to agents, and never leaves the private zones. Results that involve it are reported only as aggregates.
- **`publish`**. In addition, the submitter declares that they have the right to do so, and licenses the document under `CC-BY-4.0` or `CC0-1.0` for publication in the public data, after review and scrubbing (§8).

The terms MUST also say:

- not to submit documents the submitter is not allowed to share with the project, or that contain other people's personal data without a legal basis;
- what is kept, and for how long (§9);
- how to withdraw: with the deletion token from the receipt, the submitter can withdraw at any time, and the document is then removed from every zone (§9);
- that copies other people downloaded while a document was public cannot be recalled.

## 5. The intake service

This specification does not fix where the service runs. The README names the official deployment once it exists. The service MUST:

- accept one `.docx` file of at most 20 MiB per submission, together with the consent level, a description of the problem of at most 2,000 characters and, optionally, the implementation ID and commit that showed the problem and the views affected;
- require a human-verification challenge, and apply rate limits per client and in total;
- compute the file's SHA-256 and refuse files on the blocklist (§9);
- write the file, once per SHA-256, and a submission record (§11) to Quarantine, and nowhere else. It MUST NOT read, list, overwrite or delete anything there; where the storage supports it, its credential SHOULD make that impossible (write-only access, conditional writes such as `If-None-Match: *`);
- discard the original file name;
- keep client addresses only as salted hashes, for rate limiting, for at most 30 days;
- return a receipt with the submission ID and a deletion token. The record stores only the token's SHA-256.

An optional contact address MAY be collected for questions during triage. It is stored apart from the file and deleted as §9 says.

## 6. Screening

Screening runs in Quarantine, automatically, on every submission and on every file in a dataset pull request. It writes its result into the submission record. **A single finding rejects the file.**

| Code | Rejects |
|---|---|
| `size` | files over 20 MiB |
| `not_docx` | anything that is not a ZIP package whose main part has the content type `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`. This also rejects `.doc`, `.docm`, `.dotx`, `.dotm`, `.rtf` and encrypted documents |
| `zip_limits` | more than 2,000 entries; an entry larger than 100 MiB uncompressed or compressed more than 100:1; more than 250 MiB uncompressed in total; entry names that are absolute, contain `..` or occur twice |
| `xml` | an XML part that is not well-formed or that has a `DOCTYPE` declaration. Parsers MUST NOT resolve DTDs or external entities |
| `macro` | a VBA project anywhere in the package (`vbaProject` or `vbaData` parts or relationships) |
| `active_content` | ActiveX controls, OLE objects, and embedded packages other than chart data |
| `external_relationship` | a relationship with `TargetMode="External"` of any type other than `hyperlink`, such as remote templates, linked images, linked OLE objects and frames |
| `external_field` | a field whose instruction starts with `DDE`, `DDEAUTO`, `INCLUDETEXT`, `INCLUDEPICTURE`, `LINK` or `DATABASE`, in any story. Instructions are read from `w:fldSimple/@w:instr` and from the `w:instrText` of complex fields, joined across runs and compared case-insensitively |
| `altchunk` | `w:altChunk`: imported HTML, RTF or documents |

- Chart data is an embedded `.xlsx` package. It is screened recursively under the same rules, and its main part must have the content type `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml`.
- These rules also reject ordinary documents, for example ones with an embedded spreadsheet or a linked picture. That is accepted for now. Relaxing a rule is a class S change that MUST explain why the relaxed rule is still safe on the oracle host.
- Screening MAY also record the case's `features` ([06 §1](06-loop.md#1-corpus-manifest)).

### 6.1 The oracle host

Screening removes the known ways a document can make Word reach outside the file, but not unknown flaws in Word itself. Before the report channel is open to the public, the oracle host MUST:

- disable VBA macros in Word by policy, without notification;
- deny outgoing NTLM authentication to remote servers, so that a document cannot make the host reveal its credentials;
- open submitted documents only through `word-win`, which renders a read-only, unsaved copy and kills Word on deadline or on a lingering dialog ([impls/word-win](impls/word-win)).

It SHOULD run the Word worker under a dedicated local account that has no access to the operator's files, keys or tokens. When a disposable environment with the pinned Word build is available, a submission SHOULD be rendered there once before it reaches the oracle host.

## 7. Triage

Triage is done by people: the maintainer, and curators the maintainer names for this purpose (triage curators). Agents MAY help triage only submissions with `publish` consent, and only after screening. The decision goes into the submission record.

| Decision | When | Result |
|---|---|---|
| `reject` | spam, abuse, not a document problem, or the problem does not reproduce | the file is deleted (§9) |
| `duplicate` | the problem is already covered by a corpus case | the file is deleted; `duplicate_of` names the case |
| `heldout` | the problem reproduces, and the consent is `private` or the curator prefers to keep the case unseen | the file enters the private corpus as `split: heldout`, `redistributable: false`, `origin: submitted` |
| `public` | the problem reproduces, the consent is `publish`, and the scrubbed copy (§8) still shows it | the scrubbed file enters public data and the corpus as `train` or `regression`, `redistributable: true`, `origin: submitted` |

- To reproduce a problem, the curator renders the file through `word-win` and, when the report names one, with the implementation and commit that showed it.
- **Reproduce instead of reveal.** When a private case shows a problem worth fixing in public, a curator MAY write a new document that shows the same OOXML feature or layout rule. It enters the corpus as `origin: synthesized`, in `train` or `regression`, and the private case stays held out. The new document MUST NOT reuse text, images or structure from the private one beyond what the feature needs.

## 8. Scrubbing for publication

Before a `publish` submission enters public data, the curator makes a scrubbed copy, preferably with a tool that records what it changed:

- remove the author, last-modified-by and custom properties (`docProps/core.xml`, `docProps/custom.xml`), and the company, manager and template names (`docProps/app.xml`);
- replace revision and comment authors and initials (`w:author`, `w:initials`, `word/people.xml`) consistently with `Author 1`, `Author 2`, …;
- remove metadata such as EXIF from embedded images without re-encoding the pixels;
- read the document for personal data about other people. If it has any that cannot be removed without losing the problem, decide `heldout` instead.

Renaming authors changes the markup layout. The scrubbed copy is therefore screened again and rendered again, the problem must still reproduce, and references are always rendered from the published file. Only the scrubbed copy's SHA-256 is published, and the original is deleted once the copy is public.

## 9. Retention and removal

| Item | Kept |
|---|---|
| Files in Quarantine awaiting triage | at most 90 days |
| Files rejected or found duplicate | deleted within 7 days of the decision. The SHA-256 is kept to recognise repeats; files rejected for `macro`, `active_content`, `external_relationship` or `external_field` go on the blocklist |
| Contact address | deleted at the triage decision, or after 90 days |
| Client address hashes | at most 30 days |
| Accepted private cases | while they are in the corpus, or until withdrawn |
| Submission records | while the case exists; for other decisions, one year |

- **Withdrawal and takedown.** A submitter withdraws with the deletion token. Anyone may ask for the removal of a public document, in a `kind/corpus` issue or privately to the maintainer. A removed document is deleted from the private corpus or from public data together with its reference results, its manifest entry is dropped, and the dataset's history is squashed so that old revisions no longer serve it.
- **Snapshots are permanent.** Archived snapshots (§10) cannot be changed, so a submitted document becomes eligible for a snapshot only 90 days after it was first published.

## 10. Public data

Files live in a public dataset repository on Hugging Face, [`tatoao/docloop-data`](https://huggingface.co/datasets/tatoao/docloop-data). Manifests stay in git: corpus manifests in `docloop-ratchet` ([07 §3](07-collaboration.md#3-what-lives-where-and-who-changes-it)). Every file is named by its SHA-256 and verified after download, so the storage can move without any record changing.

```
corpus/<sha256>.docx
refs/<reference-build>/<cache-key>/document.pdf
refs/<reference-build>/<cache-key>/response.json
refs/<reference-build>/<cache-key>/layout.json      (when the reference produces one)
```

- `<cache-key>` is the reference cache key of [06 §4](06-loop.md#4-reference-result-cache). `<reference-build>`, for example `word-16.0.20625.20174`, is also part of that key. It appears in the path so that people can browse by build and drop a whole build when Word is upgraded.
- `response.json` is the renderer's response, including its provenance.
- Only cases with `redistributable: true` and their reference results are published.
- The maintainer and the oracle operator write with tokens scoped to this one repository. Everyone else contributes through dataset pull requests (§3).
- Each corpus release is archived as a snapshot with a DOI, for example on Zenodo, and listed in `CITATION.cff`.

## 11. Submission record

```json
{
  "schema": "docloop.submission/1",
  "id": "sub-20261209-7f3a9c21",
  "received_at": "2026-12-09T10:21:00Z",
  "channel": "report",
  "sha256": "…",
  "size": 48213,
  "consent": { "level": "publish", "license": "CC-BY-4.0", "terms_version": "2026-12" },
  "deletion_token_sha256": "…",
  "report": {
    "description": "Second-level numbering is indented too far.",
    "impl": "press-rs",
    "commit": "4c46db0",
    "views": [{ "revisions": "final" }]
  },
  "screening": {
    "result": "pass",
    "tool": "docloop-screen/0.1.0",
    "at": "2026-12-09T10:21:04Z",
    "findings": [],
    "features": ["w:numPr", "w:lvl/w:ind"]
  },
  "triage": {
    "decision": "public",
    "decided_by": "human:@TATOAO",
    "decided_at": "2026-12-10T08:00:00Z",
    "case_id": "sub-20261209-7f3a9c21-numbering",
    "scrubbed_sha256": "…"
  }
}
```

- `channel`: `report` or `contribute`. Collected documents need no submission record; their manifest entry carries `source`.
- `consent.license` is required with `publish` and forbidden with `private`.
- A `reject` result lists at least one finding, each with a `code` from §6, the package `part` and a short `detail`. A `pass` result lists none.
- `triage` requires `screening`; `heldout` and `public` require that it passed. `heldout` and `public` name the `case_id`. `public` also requires `publish` consent and `scrubbed_sha256`. `duplicate` names `duplicate_of`.
- Corpus cases with `origin: submitted` name their submission in `submission` ([06 §1](06-loop.md#1-corpus-manifest)).

## Open questions

- Where the official intake service runs, for example a Cloudflare Worker or a Hugging Face Space in front of a private storage bucket, and the exact wording of the terms.
- Whether scrubbing should also replace text while keeping the layout, for documents whose words are private but whose layout problem is not.
- Whether screening could accept OLE objects and linked pictures by replacing them with their cached preview images.
- How private submissions rotate into and out of the held-out set ([06](06-loop.md#open-questions)).
