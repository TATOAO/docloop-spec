"""Validate a JSON document against a DocLoop schema.

  python tools/validate.py <schema-ref> <file.json> [<file.json> ...]

<schema-ref> is a schema file name with an optional JSON pointer, for example
  impl.schema.json
  common.schema.json#/$defs/Response
  render.schema.json#/$defs/RenderParams
Exit status 0 when every file is valid, 1 otherwise. Needs jsonschema 4.18 or later.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from jsonschema import Draft202012Validator
from referencing import Registry, Resource

BASE = "https://docloop.invalid/schemas/"
SCHEMAS = Path(__file__).resolve().parent.parent / "schemas"


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(__doc__.strip(), file=sys.stderr)
        return 2
    ref, files = argv[0], argv[1:]
    registry = Registry().with_resources(
        (BASE + p.name, Resource.from_contents(json.loads(p.read_text(encoding="utf-8-sig"))))
        for p in SCHEMAS.glob("*.json"))
    validator = Draft202012Validator({"$ref": BASE + ref}, registry=registry)
    failed = 0
    for name in files:
        try:
            instance = json.loads(Path(name).read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            print(f"{name}: cannot read: {exc}")
            failed += 1
            continue
        errors = sorted(validator.iter_errors(instance), key=lambda e: list(e.absolute_path))
        if errors:
            failed += 1
            for e in errors[:20]:
                print(f"{name}: {'/'.join(map(str, e.absolute_path)) or '<root>'}: {e.message}")
        else:
            print(f"{name}: valid")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
