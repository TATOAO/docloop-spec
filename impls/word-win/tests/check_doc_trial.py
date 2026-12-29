"""Export explicitly selected project controls twice through a trial word-win worker."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

from pypdf import PdfReader

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from word_win import cli, common  # noqa: E402


def export(source: Path, out: Path, state: dict) -> dict:
    digest = common.sha256_file(source)
    request = {
        "schema": "docloop.request/1", "interface": "renderer", "method": "render",
        "id": common.new_job_id(), "deadline_ms": 120_000,
        "params": {
            "document": {"path": str(source.resolve()), "sha256": digest},
            "outputs": ["pdf"], "view": {"revisions": "final", "comments": False},
            "options": {"x-word-win.input_format": "doc"},
        },
    }
    out.mkdir()
    path = out / "request.json"
    common.write_json_atomic(path, request)
    pdfs = []
    for name in ("first", "repeat"):
        dest = out / name
        code = cli.run(path, dest)
        resp = common.read_json(dest / "response.json")
        errors = cli.schema_errors("common.schema.json#/$defs/Response", resp)
        if errors or code or resp["status"] != "ok" or resp["id"] != request["id"]:
            raise ValueError(f"export failed: {errors or resp.get('error') or resp['warnings']}")
        result = resp["result"]
        errors = cli.schema_errors("render.schema.json#/$defs/RenderResult", result)
        if errors:
            raise ValueError(errors)
        provenance = resp["provenance"]
        host = provenance["host"]
        if (host.get("x-word-win.input_format") != "doc" or host.get("x-word-win.save_format") != 0
                or host.get("reference_build") != "Microsoft Word " + state["word_build"]
                or provenance.get("fontset") != state["fontset"]
                or provenance["inputs"]["document"] != "sha256:" + digest
                or result["view"] != request["params"]["view"]):
            raise ValueError("input, Word build, fontset or view changed")
        pdf = dest / "document.pdf"
        if (common.sha256_file(pdf) != result["pdf"]["sha256"]
                or len(PdfReader(str(pdf)).pages) != result["page_count"]):
            raise ValueError("PDF digest or page count mismatch")
        pdfs.append(result)
    if pdfs[0] != pdfs[1] or common.sha256_file(source) != digest:
        raise ValueError("render not reproducible or source changed")
    return {"input": digest, "pages": pdfs[0]["page_count"], "pdf": pdfs[0]["pdf"]["sha256"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("controls", type=Path, nargs="+", help="project-authored binary DOC files only")
    args = parser.parse_args()
    state = cli.worker_state()
    if not (state and state["fresh"] and state.get("binary_doc") and state.get("word_build") and state.get("fontset")):
        parser.error("set DOCLOOP_WORD_SPOOL to the active --doc-trial queue")
    if len({p.stem.casefold() for p in args.controls}) != len(args.controls):
        parser.error("use distinct control names")
    args.out.mkdir(parents=True, exist_ok=False)
    records = {}
    for path in args.controls:
        try:
            record = export(path, args.out / path.stem, state)
        except Exception as exc:
            record = {"error": str(exc)}
        records[path.stem] = record
        print(path.name, record, flush=True)
        common.write_json_atomic(args.out / "summary.json", records)
    return int(any("error" in r for r in records.values()))


if __name__ == "__main__":
    sys.exit(main())
