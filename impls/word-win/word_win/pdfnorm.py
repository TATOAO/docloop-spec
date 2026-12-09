"""Make a PDF reproducible by fixing its volatile metadata in place (spec 03 section 1.1).

Every replacement has the same length as the original, so cross-reference offsets stay valid
and every other byte Word wrote is left untouched:

- /CreationDate, /ModDate and XMP dates: every digit replaced from "20000101000000…" and
  the time zone set to +00:00, giving 2000-01-01T00:00:00+00:00;
- the trailer /ID and XMP xmpMM:DocumentID / InstanceID: derived from the SHA-256 of the
  file after the step above (so they still identify the content).
"""
from __future__ import annotations

import hashlib
import re

FIXED_DIGITS = b"20000101" + b"0" * 64

PDF_DATE = re.compile(rb"(/(?:CreationDate|ModDate)\s*\()(D:[0-9+\-Z']+)(\))")
XMP_DATE = re.compile(rb"(xmp:(?:CreateDate|ModifyDate|MetadataDate)(?:>|=\"|='))([0-9T:+\-.Z]+)")
XMP_UUID = re.compile(rb"(xmpMM:(?:DocumentID|InstanceID)(?:>|=\"|='))(uuid:)?([0-9A-Fa-f\-]{36})")
TRAILER_ID = re.compile(rb"(/ID\s*\[\s*<)([0-9A-Fa-f]+)(>\s*<)([0-9A-Fa-f]+)(>\s*\])")


def _fixed_date(value: bytes) -> bytes:
    out, i = bytearray(), 0
    for byte in value:
        if 0x30 <= byte <= 0x39:
            out.append(FIXED_DIGITS[i]); i += 1
        elif byte == ord("-") and i > 8:  # a negative time zone offset becomes +
            out.append(ord("+"))
        else:
            out.append(byte)
    return bytes(out)


def _hex_like(template: bytes, digest: str) -> bytes:
    pool = iter((digest * 4).upper() if template.upper() == template else (digest * 4))
    return bytes(b if b == ord("-") else ord(next(pool)) for b in template)


def normalize(data: bytes) -> tuple[bytes, list[str]]:
    """Return the normalized bytes and the kinds of fields that were fixed."""
    fixed: list[str] = []

    def count(kind, pattern, repl, buf):
        new, n = pattern.subn(repl, buf)
        if n:
            fixed.append(f"{kind}x{n}")
        return new

    data = count("pdf_date", PDF_DATE, lambda m: m[1] + _fixed_date(m[2]) + m[3], data)
    data = count("xmp_date", XMP_DATE, lambda m: m[1] + _fixed_date(m[2]), data)
    data = XMP_UUID.sub(lambda m: m[1] + (m[2] or b"") + b"0" * 8 + b"-" + b"0" * 4 + b"-" + b"0" * 4 + b"-" + b"0" * 4 + b"-" + b"0" * 12, data)
    data = TRAILER_ID.sub(lambda m: m[1] + b"0" * len(m[2]) + m[3] + b"0" * len(m[4]) + m[5], data)
    digest = hashlib.sha256(data).hexdigest()
    data = count("xmp_uuid", XMP_UUID, lambda m: m[1] + (m[2] or b"") + _hex_like(m[3], digest), data)
    data = count("trailer_id", TRAILER_ID,
                 lambda m: m[1] + _hex_like(m[2], digest) + m[3] + _hex_like(m[4], digest) + m[5], data)
    return data, fixed
