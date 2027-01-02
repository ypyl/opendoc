"""Generate the Phase 98 legacy notes and comments fixture.

Builds a deterministic OOXML document with a footnote, an endnote and a comment
story, then exports it through the local LibreOffice 26.8.3.1 MS Word 97
filter. Run from the repository root:

    python fixtures/phase-98/generate.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WD_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FIXED_TIME = (2026, 12, 31, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    raise SystemExit("LibreOffice (soffice) is not installed or not on PATH")


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(content: str) -> str:
    return f"<w:p>{content}</w:p>"


def build_body() -> str:
    footnote_ref = (
        '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
        '<w:footnoteReference w:id="1"/></w:r>'
    )
    endnote_ref = (
        '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr>'
        '<w:endnoteReference w:id="1"/></w:r>'
    )
    comment = (
        '<w:commentRangeStart w:id="0"/>'
        + run("Commented body text.")
        + '<w:commentRangeEnd w:id="0"/>'
        '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
        '<w:commentReference w:id="0"/></w:r>'
    )
    return (
        para(run("Body before") + footnote_ref + run(" body after note."))
        + para(comment)
        + para(run("Body before endnote") + endnote_ref + run(" body after endnote."))
        + para(run("Final body paragraph."))
    )


def build_styles() -> str:
    return (
        XML
        + f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
        '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/>'
        '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
        '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>'
        '</w:pPr></w:pPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style>'
        '<w:style w:type="character" w:styleId="FootnoteReference">'
        '<w:name w:val="footnote reference"/><w:rPr>'
        '<w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="EndnoteReference">'
        '<w:name w:val="endnote reference"/><w:rPr>'
        '<w:vertAlign w:val="superscript"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="CommentReference">'
        '<w:name w:val="annotation reference"/><w:rPr>'
        '<w:sz w:val="16"/></w:rPr></w:style></w:styles>'
    )


def build_footnotes() -> str:
    return (
        XML
        + f'<w:footnotes xmlns:w="{W}">'
        '<w:footnote w:id="1"><w:p><w:r>'
        '<w:t xml:space="preserve">Footnote text content.</w:t>'
        '</w:r></w:p></w:footnote></w:footnotes>'
    )


def build_endnotes() -> str:
    return (
        XML
        + f'<w:endnotes xmlns:w="{W}">'
        '<w:endnote w:id="1"><w:p><w:r>'
        '<w:t xml:space="preserve">Endnote text content.</w:t>'
        '</w:r></w:p></w:endnote></w:endnotes>'
    )


def build_comments() -> str:
    return (
        XML
        + f'<w:comments xmlns:w="{W}">'
        '<w:comment w:id="0" w:author="Reviewer" w:initials="R" '
        'w:date="2026-01-01T00:00:00Z"><w:p><w:r>'
        '<w:t>Comment text content.</w:t>'
        '</w:r></w:p></w:comment></w:comments>'
    )


def main() -> None:
    body = build_body()
    section = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
    content_types = (
        XML
        + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footnotes.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        '<Override PartName="/word/endnotes.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>'
        '<Override PartName="/word/comments.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        "</Types>"
    )
    package_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{WD_REL}/footnotes" Target="footnotes.xml"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/endnotes" Target="endnotes.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/comments" Target="comments.xml"/>'
        "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{section}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": build_styles(),
        "word/footnotes.xml": build_footnotes(),
        "word/endnotes.xml": build_endnotes(),
        "word/comments.xml": build_comments(),
    }
    soffice = find_soffice()
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-98-") as tmp:
        work = Path(tmp)
        source = work / "legacy-notes-comments.docx"
        with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as package:
            for name in sorted(parts):
                info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                package.writestr(info, parts[name].encode("utf-8"))
        profile = work / "profile"
        result = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--convert-to",
                "doc",
                "--outdir",
                str(HERE),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=300,
        )
        if result.returncode != 0:
            raise SystemExit(result.stderr or result.stdout)
    path = HERE / "legacy-notes-comments.doc"
    print(f"legacy-notes-comments.doc  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
