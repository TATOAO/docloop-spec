"""word-win: DocLoop renderer/1 entry point (spec 01 section 2). Hands jobs to the worker.

  word-win describe
  word-win run --request request.json --out <dir>
  word-win status
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import time
import uuid
import zipfile
from contextlib import suppress
from functools import partial
from pathlib import Path

from jsonschema import Draft202012Validator
from referencing import Registry, Resource

from . import binary, common

EXIT = {"invalid_request": 2, "invalid_input": 2, "unsupported_feature": 3, "unsupported_op": 3, "timeout": 4}
BASE = "https://docloop.invalid/schemas/"


class Failure(Exception):
    def __init__(self, code: str, message: str, details: dict | None = None):
        super().__init__(message)
        self.code, self.message, self.details = code, message, details or {}


def manifest() -> dict:
    return common.read_json(common.IMPL_DIR / "docloop.impl.json")


def validator(ref: str) -> Draft202012Validator:
    resources = [(BASE + p.name, Resource.from_contents(common.read_json(p))) for p in common.SCHEMA_DIR.glob("*.json")]
    return Draft202012Validator({"$ref": BASE + ref}, registry=Registry().with_resources(resources))


def schema_errors(ref: str, instance) -> list[str]:
    return [f"{'/'.join(map(str, e.absolute_path)) or '<root>'}: {e.message}" for e in validator(ref).iter_errors(instance)]


def repo_commit() -> tuple[str | None, bool]:
    try:
        head = subprocess.run(["git", "-C", str(common.REPO_ROOT), "rev-parse", "HEAD"], capture_output=True, text=True, timeout=10)
        dirty = subprocess.run(["git", "-C", str(common.REPO_ROOT), "status", "--porcelain", "--", "impls/word-win"],
                               capture_output=True, text=True, timeout=10)
        return (head.stdout.strip() or None), bool(dirty.stdout.strip())
    except (OSError, subprocess.SubprocessError):
        return None, False


def worker_state() -> dict | None:
    path = common.spool_dir(create=False) / "worker.json"
    try:
        state = common.retry_permission(partial(common.read_json, path))
    except (OSError, ValueError):
        return None
    state["fresh"] = time.time() - state.get("updated_epoch", 0) < common.HEARTBEAT_STALE_S
    return state


def check_docx(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as package:
            names = set(package.namelist())
    except (zipfile.BadZipFile, OSError) as exc:
        raise Failure("invalid_input", f"not a DOCX (ZIP) file: {exc}")
    if "[Content_Types].xml" not in names or not any(n.startswith("word/") for n in names):
        raise Failure("invalid_input", "ZIP file is not a WordprocessingML package")


def wait_for_result(job_dir: Path, give_up: float) -> dict:
    # A worker unable to publish result.json can still signal a failed job.
    # Never resubmit a ticket on a sharing violation: Word may have finished.
    while True:
        for name in ("result.json", "result.error.json"):
            try:
                result = common.retry_permission(partial(common.read_json, job_dir / name), until=give_up)
            except FileNotFoundError:
                continue
            except (OSError, ValueError) as exc:
                raise Failure("environment", f"cannot read Word worker result: {exc}", {"job": job_dir.name}) from exc
            if not isinstance(result, dict) or result.get("status") not in ("ok", "error"):
                raise Failure("internal", "invalid worker result", {"job": job_dir.name})
            if name == "result.error.json" or result["status"] == "error":
                error = result.get("error")
                if (result["status"] != "error" or not isinstance(error, dict)
                        or not {"code", "message"} <= error.keys()):
                    raise Failure("internal", "invalid worker error receipt", {"job": job_dir.name})
            return result
        if time.monotonic() >= give_up:
            (job_dir / "cancel").touch()
            raise Failure("timeout", "no result from the Word worker in time", {"job": job_dir.name})
        time.sleep(0.2)


def render(request: dict, request_dir: Path, out: Path, warnings: list) -> tuple[dict, dict]:
    params = request["params"]
    errors = schema_errors("render.schema.json#/$defs/RenderParams", params)
    if errors:
        raise Failure("invalid_request", "params do not match renderer/1", {"errors": errors[:20]})
    doc = Path(params["document"]["path"])
    doc = doc if doc.is_absolute() else request_dir / doc
    if not doc.is_file():
        raise Failure("invalid_input", f"document not found: {params['document']['path']}")
    fmt = params.get("options", {}).get("x-word-win.input_format", "docx")
    if fmt not in ("docx", "doc"):
        raise Failure("invalid_request", "x-word-win.input_format must be 'docx' or 'doc'")
    if fmt == "doc":
        try:
            snapshot, digest = binary.read_doc(doc)
        except binary.BinaryError as exc:
            raise Failure(exc.code, exc.message) from exc
    else:
        digest = common.sha256_file(doc)
    if params["document"].get("sha256") and params["document"]["sha256"] != digest:
        raise Failure("invalid_input", "document sha256 does not match the request", {"actual": digest})
    if fmt == "docx":
        check_docx(doc)
    for output in params["outputs"]:
        if output != "pdf":
            warnings.append({"code": "unsupported_feature", "feature": f"x-word-win.output.{output}",
                             "message": f"output '{output}' is not implemented yet; only pdf is produced"})

    state = worker_state()
    if not state or not state["fresh"]:
        raise Failure("environment", "the Word worker is not running in the interactive session",
                      {"hint": "start the scheduled task \\docloop\\word-worker or log on to the desktop"})
    if fmt == "doc" and state.get("binary_doc") is not True:
        raise Failure("environment", "This worker has not enabled the binary DOC extension")

    spool = common.spool_dir()
    job_id = common.new_job_id()
    job_dir = spool / "jobs" / job_id
    job_dir.mkdir(parents=True)
    deadline_ms = request.get("deadline_ms", common.DEFAULT_DEADLINE_MS)
    ticket = {"id": job_id, "method": "render", "params": params, "deadline_ms": deadline_ms}
    if fmt == "doc":
        # Queue the exact bytes that passed preflight, even if the source changes.
        (job_dir / "input.doc").write_bytes(snapshot)
        ticket.update(input_format=fmt, input_sha256=digest)
    else:
        shutil.copyfile(doc, job_dir / "input.docx")
    common.write_json_atomic(spool / "inbox" / f"{job_id}.json", ticket)
    give_up = time.monotonic() + deadline_ms / 1000 * 2 + 60  # deadline counts from the start of the job
    result = wait_for_result(job_dir, give_up)
    warnings.extend(result.get("warnings", []))
    worker_info = {"build": result.get("word_build"), "fontset": result.get("fontset"),
                   "settings": result.get("settings"), "job": job_id}
    if result["status"] != "ok":
        error = result["error"]
        raise Failure(error["code"], error["message"], dict(error.get("details") or {}, job=job_id, **{"x-word": worker_info}))
    if fmt == "doc":
        if result.get("input_format") != fmt or result.get("input_sha256") != digest:
            raise Failure("internal", "The worker did not confirm the binary DOC input", {"job": job_id})
        worker_info["input_format"] = fmt
    expected = (params.get("fontset") or {}).get("id")
    if expected and expected != result.get("fontset"):
        warnings.append({"code": "environment", "message": "requested fontset differs from the fonts installed with Word",
                         "details": {"requested": expected, "actual": result.get("fontset")}})
    try:
        common.retry_permission(partial(shutil.copyfile, job_dir / "document.pdf", out / "document.pdf"))
    except OSError as exc:
        # Keep the job directory: it still holds the finished export.
        with suppress(OSError):
            (out / "document.pdf").unlink(missing_ok=True)
        raise Failure("environment", f"cannot copy the exported PDF: {exc}", {"job": job_id, "x-word": worker_info}) from exc
    shutil.rmtree(job_dir, ignore_errors=True)
    rendered = {"pdf": {"path": "document.pdf", "sha256": common.sha256_file(out / "document.pdf")},
                "page_count": result["page_count"], "view": result["view"]}
    return rendered, dict(worker_info, document=digest)


def run(request_path: Path, out: Path) -> int:
    started_iso, t0 = common.utcnow_iso(), time.monotonic()
    out.mkdir(parents=True, exist_ok=True)
    warnings: list = []
    request_id, result, status, error, info = "", None, "ok", None, {}
    try:
        try:
            request = common.read_json(request_path)
        except (OSError, ValueError) as exc:
            raise Failure("invalid_request", f"cannot read request: {exc}")
        request_id = str(request.get("id", "")) if isinstance(request, dict) else ""
        errors = schema_errors("common.schema.json#/$defs/Request", request)
        if errors:
            raise Failure("invalid_request", "request does not match docloop.request/1", {"errors": errors[:20]})
        if (request["interface"], request["method"]) != ("renderer", "render"):
            raise Failure("unsupported_op", f"word-win does not implement {request['interface']}.{request['method']} yet")
        result, info = render(request, request_path.resolve().parent, out, warnings)
        if any(w["code"] == "unsupported_feature" for w in warnings):
            status = "partial"
    except Failure as exc:
        status, error = "error", {"code": exc.code, "message": exc.message, "details": exc.details}
        info = (exc.details or {}).get("x-word", {})
    commit, dirty = repo_commit()
    provenance = {
        "impl": common.IMPL_ID, "version": common.VERSION, "interface": "renderer/1",
        "host": {"platform": "windows-arm64",
                 "reference_build": f"Microsoft Word {info['build']}" if info.get("build") else None,
                 "export_settings": (info.get("settings") or {}).get("export"),
                 "x-word-win.input_format": info.get("input_format"),
                 "x-word-win.save_format": (info.get("settings") or {}).get("save_format"),
                 "x-word-win.view_settings": (info.get("settings") or {}).get("view"),
                 "x-word-win.application_settings": (info.get("settings") or {}).get("application"),
                 "x-word-win.pdf_normalization": (info.get("settings") or {}).get("pdf_normalization")},
        "started_at": started_iso, "duration_ms": int((time.monotonic() - t0) * 1000),
    }
    provenance["host"] = {k: v for k, v in provenance["host"].items() if v is not None}
    if commit:
        provenance["commit"] = commit
    if dirty:
        provenance["x-word-win.dirty"] = True
    if info.get("fontset"):
        provenance["fontset"] = info["fontset"]
    if info.get("document"):
        provenance["inputs"] = {"document": "sha256:" + info["document"]}
    response = {"schema": "docloop.response/1", "id": request_id, "status": status, "result": result,
                "warnings": warnings, "error": error, "provenance": provenance}
    common.write_json_atomic(out / "response.json", response)
    if status == "error":
        return EXIT.get(error["code"], 1)
    return 0


def status() -> int:
    state = worker_state()
    print(json.dumps(state, ensure_ascii=False, indent=2) if state else '{"running": false}')
    return 0 if state and state["fresh"] else 1


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(prog="word-win")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("describe")
    run_p = sub.add_parser("run")
    run_p.add_argument("--request", required=True, type=Path)
    run_p.add_argument("--out", required=True, type=Path)
    sub.add_parser("status")
    args = parser.parse_args(argv)
    if args.command == "describe":
        sys.stdout.write(json.dumps(manifest(), ensure_ascii=False, indent=2) + "\n")
        return 0
    if args.command == "status":
        return status()
    return run(args.request, args.out)


if __name__ == "__main__":
    sys.exit(main())
