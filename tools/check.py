"""Validate the spec: schemas are well-formed, examples conform, op catalog is consistent."""
import json, re, sys
from pathlib import Path
from jsonschema import Draft202012Validator
from referencing import Registry, Resource

ROOT = Path(__file__).resolve().parents[1]
BASE = "https://docloop.invalid/schemas/"
schemas = {p.name: json.loads(p.read_text()) for p in (ROOT / "schemas").glob("*.json")}
registry = Registry().with_resources((BASE + n, Resource.from_contents(s)) for n, s in schemas.items())
failures = 0

def fail(msg):
    global failures
    failures += 1
    print("FAIL", msg)

for name, schema in schemas.items():
    Draft202012Validator.check_schema(schema)

def validator(ref):
    return Draft202012Validator({"$ref": BASE + ref}, registry=registry)

# examples/<file>.json declares which schema it must satisfy, and whether it must pass.
for path in sorted((ROOT / "examples").glob("*.json")):
    doc = json.loads(path.read_text())
    errors = list(validator(doc["$schema_ref"]).iter_errors(doc["instance"]))
    if doc.get("valid", True) and errors:
        fail(f"{path.name}: " + "; ".join(f"{list(e.absolute_path)}: {e.message}" for e in errors[:5]))
    elif not doc.get("valid", True) and not errors:
        fail(f"{path.name}: expected to be rejected but passed")
    else:
        print("ok  ", path.name)

catalog = json.loads((ROOT / "ops" / "catalog.json").read_text())
helpers = {k.split("(")[0] for k in catalog["vba_helpers"]}
builtin_calls = {"Not"}
op_pattern = re.compile(r"^[a-z]+(\.[a-z_]+)+$")
seen = set()
for entry in catalog["ops"]:
    op = entry["op"]
    if not op_pattern.match(op): fail(f"bad op name {op}")
    if op in seen: fail(f"duplicate op {op}")
    seen.add(op)
    if entry["target"] not in {"position", "range", "block", "document"}: fail(f"{op}: bad target")
    resolved = json.loads(json.dumps(entry["args"]).replace('"#/types/', '"#/$defs/'))
    resolved["$defs"] = catalog["types"]
    Draft202012Validator.check_schema(resolved)
    props = set(entry["args"].get("properties", {}))
    for placeholder in re.findall(r"\{([a-z_.]+)\}", entry["vba"]):
        if placeholder.split(".")[0] not in props: fail(f"{op}: placeholder {{{placeholder}}} is not an argument")
    for call in re.findall(r"\b([A-Z][A-Za-z]+)\s*[\( ]", entry["vba"]):
        if call[0].isupper() and call not in helpers and call not in builtin_calls and not call.startswith(("With", "End", "Application")):
            # Word object model members are accessed via '.', top-level calls must be helpers
            line = next(l for l in entry["vba"].splitlines() if call in l)
            if re.match(rf"^\s*{call}\b", line) or re.search(rf"[=,(]\s*{call}\(", line):
                fail(f"{op}: helper {call} not declared in vba_helpers")
print(f"{len(schemas)} schemas, {len(seen)} ops, {failures} failure(s)")
sys.exit(1 if failures else 0)
