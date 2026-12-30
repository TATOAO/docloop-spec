"""Integration checks for word-win. Needs the worker running in the interactive session.

  uv run python tests/check_word_win.py [--corpus DIR]

Exits non-zero if any check fails. --corpus renders every .docx in DIR as an extra smoke test.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from pypdf import PdfReader

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from word_win import cli, common  # noqa: E402
from fixtures import make_all  # noqa: E402

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> bool:
    RESULTS.append((name, ok, detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}  {detail}", flush=True)
    return ok


def render(work: Path, name: str, document: Path, **params) -> tuple[int, dict, Path, float]:
    out = work / name
    request = {"schema": "docloop.request/1", "id": name, "interface": "renderer", "method": "render",
               "deadline_ms": params.pop("deadline_ms", 120_000),
               "params": {"document": {"path": str(document)}, "outputs": params.pop("outputs", ["pdf"]), **params}}
    req = work / f"{name}.request.json"
    common.write_json_atomic(req, request)
    t0 = time.monotonic()
    proc = subprocess.run([sys.executable, "-m", "word_win.cli", "run", "--request", str(req), "--out", str(out)],
                          cwd=common.IMPL_DIR, capture_output=True, text=True)
    elapsed = time.monotonic() - t0
    response = common.read_json(out / "response.json")
    errors = cli.schema_errors("common.schema.json#/$defs/Response", response)
    if response.get("status") in ("ok", "partial"):
        errors += cli.schema_errors("render.schema.json#/$defs/RenderResult", response["result"])
    check(f"{name}: response matches schema", not errors, "; ".join(errors[:3]))
    return proc.returncode, response, out, elapsed


def pdf_text(path: Path) -> str:
    return re.sub(r"\s+", " ", " ".join(page.extract_text() or "" for page in PdfReader(str(path)).pages))


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser()
    parser.add_argument("--corpus", type=Path)
    args = parser.parse_args()

    manifest = cli.manifest()
    errors = cli.schema_errors("impl.schema.json", manifest)
    check("manifest matches impl schema", not errors, "; ".join(errors[:3]))
    state = cli.worker_state()
    if not check("worker is running", bool(state and state["fresh"]), json.dumps(state)[:200] if state else "no heartbeat"):
        return 1
    print(f"      worker session={state.get('session_id')} word={state.get('word_build')} fontset={state.get('fontset')}")

    work = Path(tempfile.mkdtemp(prefix="word-win-check-"))
    fx = make_all(work / "fixtures")

    code, resp, out, secs = render(work, "plain-final", fx["plain"])
    if check("plain renders", code == 0 and resp["status"] == "ok", f"{secs:.1f}s exit={code} {resp.get('error')}"):
        text = pdf_text(out / "document.pdf")
        check("plain text present", all(s in text for s in ["DocLoop plain fixture", "quick brown fox", "A1", "B2"]), text[:120])
        check("plain CJK text present", "中文段落" in text, text[:160])
        check("provenance has Word build and fontset",
              resp["provenance"]["host"].get("reference_build", "").startswith("Microsoft Word 16.")
              and resp["provenance"].get("fontset", "").startswith("sha256:"),
              f"{resp['provenance']['host'].get('reference_build')} {resp['provenance'].get('fontset', '')[:20]}")
        fonts = resp["provenance"].get("x-word-win.embedded_fonts") or []
        check("provenance lists the embedded fonts with their versions",
              bool(fonts) and all(f["embedded"] and f.get("version") for f in fonts), str(fonts)[:300])

    code2, resp2, out2, _ = render(work, "plain-final-again", fx["plain"])
    if code == 0 and code2 == 0:
        a, b = (out / "document.pdf").read_bytes(), (out2 / "document.pdf").read_bytes()
        same = a == b
        detail = "byte-identical" if same else f"{len(a)} vs {len(b)} bytes; differing keys: {pdf_volatile_diff(a, b)}"
        check("repeat render is byte-identical (determinism)", same, detail)
        check("volatile PDF metadata normalized", b"D:20000101000000" in a and "pdf_date" in str(resp["provenance"]["host"]),
              str(resp["provenance"]["host"].get("export_settings")))

    expectations = {
        "final": (["Annual report 2026"], ["2025"]),
        "original": (["Annual report 2025"], ["2026"]),
        "markup": (["2025", "2026"], []),
    }
    for revisions, (present, absent) in expectations.items():
        view = {"revisions": revisions, "comments": False}
        if revisions == "markup":
            view["markup_mode"] = "inline"
        code, resp, out, secs = render(work, f"revisions-{revisions}", fx["revisions"], view=view)
        if check(f"revisions {revisions} renders", code == 0, f"{secs:.1f}s {resp.get('error')}"):
            text = pdf_text(out / "document.pdf")
            ok = all(s in text for s in present) and not any(s in text for s in absent)
            check(f"revisions {revisions} shows the right text", ok, text[:160])
            check(f"revisions {revisions} echoes view", resp["result"]["view"]["revisions"] == revisions)

    # Measured on Word 16.0.20625: a markup pane (balloons, or any comment) scales the page body to
    # about 75 %, so "Annual" moves from x=72 / 12 pt to x=54 / 9 pt. Balloons move "2025" into the pane.
    layouts = {}
    for mode in ("inline", "balloons"):
        for comments in (False, True):
            name = f"markup-{mode}-{'comments' if comments else 'nocomments'}"
            view = {"revisions": "markup", "markup_mode": mode, "comments": comments}
            code, resp, out, secs = render(work, name, fx["revisions"], view=view)
            if check(f"{name} renders", code == 0, f"{secs:.1f}s {resp.get('error')}"):
                layouts[name] = positions(out / "document.pdf", ["Annual", "2025", "Check the year"])
                print(f"      [observe] {name}: {layouts[name]}")
    expect = {
        "markup-inline-nocomments": lambda L: L["Annual"] == (72, 12) and "Check the year" not in L and L["2025"][0] < 300,
        "markup-inline-comments": lambda L: L["Annual"] == (54, 9) and "Check the year" in L and L["2025"][0] < 300,
        "markup-balloons-nocomments": lambda L: L["Annual"][1] == 9 and "Check the year" not in L and L["2025"][0] > 300,
        "markup-balloons-comments": lambda L: L["Annual"][1] == 9 and "Check the year" in L and L["2025"][0] > 300,
    }
    for name, rule in expect.items():
        if name in layouts:
            try:
                ok = rule(layouts[name])
            except KeyError:
                ok = False
            check(f"{name} has the expected layout", ok, str(layouts[name]))

    motw = work / "fixtures" / "downloaded.docx"
    motw.write_bytes(fx["plain"].read_bytes())
    with open(f"{motw}:Zone.Identifier", "w", encoding="utf-8") as ads:
        ads.write("[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.invalid/downloaded.docx\r\n")
    code, resp, out, secs = render(work, "mark-of-the-web", motw)
    check("file with Mark of the Web renders", code == 0 and resp["status"] == "ok", f"{secs:.1f}s {resp.get('error')}")

    code, resp, out, secs = render(work, "pages-subset", fx["revisions"], pages=[0])
    check("pages subset renders", code == 0 and len(PdfReader(str(out / "document.pdf")).pages) == 1, f"{secs:.1f}s")

    code, resp, out, secs = render(work, "not-a-zip", fx["not_zip"])
    check("non-DOCX input rejected before Word", code == 2 and resp["error"]["code"] == "invalid_input", f"{secs:.1f}s {resp['error']}")

    code, resp, out, secs = render(work, "corrupt", fx["corrupt"], deadline_ms=60_000)
    err = resp.get("error") or {}
    check("corrupt DOCX fails cleanly (no hang)", code != 0 and secs < 75 and err.get("code") in ("invalid_input", "environment", "timeout"),
          f"{secs:.1f}s code={err.get('code')} msg={err.get('message')} dialogs={json.dumps((err.get('details') or {}).get('dialogs'), ensure_ascii=False)[:300]}")

    code, resp, out, secs = render(work, "plain-after-failure", fx["plain"])
    check("worker recovers after a failure", code == 0 and resp["status"] == "ok", f"{secs:.1f}s {resp.get('error')}")

    big = sorted(args.corpus.glob("*.docx"))[0] if args.corpus and any(args.corpus.glob("*.docx")) else fx["plain"]
    code, resp, out, secs = render(work, "deadline", big, deadline_ms=300 if big == fx["plain"] else 3000)
    err = resp.get("error") or {}
    check("job past its deadline is killed and reported", code == 4 and err.get("code") == "timeout" and secs < 30,
          f"{secs:.1f}s exit={code} {err.get('message')}")
    code, resp, out, secs = render(work, "plain-after-timeout", fx["plain"])
    check("worker recovers after killing Word", code == 0 and resp["status"] == "ok", f"{secs:.1f}s {resp.get('error')}")

    req = work / "sha-mismatch.request.json"
    common.write_json_atomic(req, {"schema": "docloop.request/1", "id": "sha-mismatch", "interface": "renderer",
                                   "method": "render", "params": {"document": {"path": str(fx["plain"]), "sha256": "0" * 64},
                                                                  "outputs": ["pdf"]}})
    proc = subprocess.run([sys.executable, "-m", "word_win.cli", "run", "--request", str(req), "--out", str(work / "sha-mismatch")],
                          cwd=common.IMPL_DIR, capture_output=True, text=True)
    err = common.read_json(work / "sha-mismatch" / "response.json").get("error") or {}
    check("sha256 mismatch rejected", proc.returncode == 2 and err.get("code") == "invalid_input", f"exit={proc.returncode}")

    if args.corpus:
        for docx in sorted(args.corpus.glob("*.docx")):
            code, resp, out, secs = render(work, f"corpus-{docx.stem}", docx, deadline_ms=300_000)
            pages = resp["result"]["page_count"] if resp.get("result") else None
            if check(f"corpus {docx.name} renders", code == 0, f"{secs:.1f}s pages={pages} {resp.get('error')}"):
                code2, _, out2, secs2 = render(work, f"corpus-{docx.stem}-again", docx, deadline_ms=300_000)
                a, b = (out / "document.pdf").read_bytes(), (out2 / "document.pdf").read_bytes()
                check(f"corpus {docx.name} repeat is byte-identical", code2 == 0 and a == b,
                      f"{secs2:.1f}s " + ("" if a == b else str(pdf_volatile_diff(a, b))))

    failed = [r for r in RESULTS if not r[1]]
    print(f"\n{len(RESULTS) - len(failed)}/{len(RESULTS)} checks passed; artifacts in {work}")
    return 1 if failed else 0


def positions(path: Path, needles: list[str]) -> dict:
    """First occurrence of each needle: (x, font size) in points, rounded."""
    found: dict = {}

    def visit(text, cm, tm, font, size):
        for needle in needles:
            if needle in text and needle not in found:
                found[needle] = (round(tm[4] * cm[0] + cm[4]), round(size * tm[0] * cm[0]))
    for page in PdfReader(str(path)).pages:
        page.extract_text(visitor_text=visit)
    return found


def page_size(path: Path) -> str:
    box = PdfReader(str(path)).pages[0].mediabox
    return f"{float(box.width):.1f}x{float(box.height):.1f}pt"


def pdf_volatile_diff(a: bytes, b: bytes) -> list[str]:
    keys = set()
    for key in (rb"/CreationDate", rb"/ModDate", rb"/ID", rb"xmp:CreateDate", rb"xmp:ModifyDate", rb"xmpMM:DocumentID", rb"xmpMM:InstanceID"):
        if re.findall(re.escape(key) + rb".{0,80}", a) != re.findall(re.escape(key) + rb".{0,80}", b):
            keys.add(key.decode())
    strip = lambda data: re.sub(rb"(/CreationDate|/ModDate)\s*\([^)]*\)|/ID\s*\[[^\]]*\]|<xmp[^>]*Date>[^<]*<|<xmpMM:(Document|Instance)ID>[^<]*<", b"", data)
    if strip(a) != strip(b):
        keys.add("other bytes (likely compressed streams)")
    return sorted(keys)


if __name__ == "__main__":
    sys.exit(main())
