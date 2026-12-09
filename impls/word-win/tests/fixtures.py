"""Small hand-written DOCX fixtures, generated so the repository carries no third-party documents."""
from __future__ import annotations

import zipfile
from pathlib import Path

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
CT_DOC = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
SECT = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'


def p(text: str) -> str:
    return f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def package(path: Path, body: str, comments: str | None = None, document_xml: str | None = None) -> Path:
    overrides = f'<Override PartName="/word/document.xml" ContentType="{CT_DOC}"/>'
    doc_rels = ""
    if comments is not None:
        overrides += f'<Override PartName="/word/comments.xml" ContentType="{CT_COMMENTS}"/>'
        doc_rels = f'<Relationship Id="rId1" Type="{REL_COMMENTS}" Target="comments.xml"/>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>' + overrides + '</Types>')
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL_DOC}" Target="word/document.xml"/></Relationships>')
        z.writestr("word/_rels/document.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + doc_rels + '</Relationships>')
        z.writestr("word/document.xml", document_xml or
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}{SECT}</w:body></w:document>')
        if comments is not None:
            z.writestr("word/comments.xml",
                       f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {W}>{comments}</w:comments>')
    return path


def make_all(directory: Path) -> dict[str, Path]:
    directory.mkdir(parents=True, exist_ok=True)
    cell = lambda t: f'<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>{p(t)}</w:tc>'
    table = ('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>'
             '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>'
             '<w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>'
             '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
             f'<w:tr>{cell("A1")}{cell("B1")}</w:tr><w:tr>{cell("A2")}{cell("B2")}</w:tr></w:tbl>')
    plain = package(directory / "plain.docx",
                    p("DocLoop plain fixture") + p("The quick brown fox jumps over the lazy dog.")
                    + '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimSun"/></w:rPr><w:t>中文段落：排版测试，标点挤压。</w:t></w:r></w:p>'
                    + table + p("End of fixture."))
    revisions = package(
        directory / "revisions.docx",
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t xml:space="preserve">Annual report </w:t></w:r><w:commentRangeEnd w:id="0"/>'
        '<w:r><w:commentReference w:id="0"/></w:r>'
        '<w:del w:id="1" w:author="Reviewer" w:date="2026-12-01T10:00:00Z"><w:r><w:delText>2025</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="Reviewer" w:date="2026-12-01T10:00:00Z"><w:r><w:t>2026</w:t></w:r></w:ins></w:p>'
        + p("Second paragraph without changes."),
        comments='<w:comment w:id="0" w:author="Reviewer" w:date="2026-12-01T10:00:00Z" w:initials="R">'
                 + p("Check the year") + '</w:comment>')
    corrupt = package(directory / "corrupt.docx", "",
                      document_xml=f'<?xml version="1.0" encoding="UTF-8"?><w:document {W}><w:body><w:p><w:r><w:t>broken')
    not_zip = directory / "not-a-docx.docx"
    not_zip.write_text("this is plain text, not a DOCX package", encoding="utf-8")
    return {"plain": plain, "revisions": revisions, "corrupt": corrupt, "not_zip": not_zip}
