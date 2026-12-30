"""The fonts in a PDF, with the version Word copied from the font file.

Word embeds subsets, so the file hash of the font is not in the PDF. But a subset keeps the
version of the original (the head table's fontRevision and the version string of the name table),
which tells two fonts of the same name apart.
"""
from __future__ import annotations

import re
import struct
from pathlib import Path

from pypdf import PdfReader

SUBSET = re.compile(r"^/?(?:[A-Z]{6}\+)?")


def read(path: Path) -> tuple[list[dict], str | None]:
    """The distinct fonts of a PDF as {name, embedded, revision?, version?}, and a problem or None."""
    fonts, problem = {}, None
    try:
        reader = PdfReader(str(path))
        for number in range(1, int(reader.trailer["/Size"])):
            obj = reader.get_object(number)
            if not isinstance(obj, dict) or obj.get("/Type") != "/FontDescriptor":
                continue
            font = {"name": SUBSET.sub("", str(obj.get("/FontName", ""))),
                    "embedded": any(k in obj for k in ("/FontFile", "/FontFile2", "/FontFile3"))}
            if "/FontFile2" in obj:
                font.update(sfnt_version(obj["/FontFile2"].get_object().get_data()))
            fonts[tuple(font.items())] = font
    except Exception as exc:  # the record is extra information; it must not cost a good export
        problem = f"could not read every font of the PDF: {exc!r}"
    return sorted(fonts.values(), key=lambda f: (f["name"], str(f))), problem


def sfnt_version(data: bytes) -> dict:
    """fontRevision and version string of a TrueType font, as far as they can be read."""
    found: dict = {}
    try:
        count = struct.unpack_from(">H", data, 4)[0]
        tables = {}
        for i in range(count):
            tag, _, offset, _ = struct.unpack_from(">4sIII", data, 12 + 16 * i)
            tables[tag] = offset
        if b"head" in tables:
            found["revision"] = round(struct.unpack_from(">i", data, tables[b"head"] + 4)[0] / 65536, 4)
        if b"name" in tables:
            base = tables[b"name"]
            _, records, strings = struct.unpack_from(">HHH", data, base)
            for i in range(records):
                platform, _, _, name_id, length, at = struct.unpack_from(">HHHHHH", data, base + 6 + 12 * i)
                if name_id == 5 and platform in (0, 1, 3):
                    raw = data[base + strings + at:base + strings + at + length]
                    text = raw.decode("mac_roman" if platform == 1 else "utf-16-be", "replace").strip("\0 ")
                    if text:
                        found["version"] = text
                        break
    except struct.error:
        pass
    return found
