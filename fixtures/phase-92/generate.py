"""Generate the Phase 92 .docx continuous-sections fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-92/generate.py
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WD_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FIXED_TIME = (2026, 12, 30, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

STYLES = (
    XML + f'<w:styles xmlns:w="{W}">'
    "<w:docDefaults>"
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    "</w:styles>"
)


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str, ppr: str = "") -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{run(text)}</w:p>"


def page_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def total_pages_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def sect(
    break_type: str,
    *,
    landscape: bool = False,
    margins: tuple[int, int, int, int] = (1440, 1440, 1440, 1440),
    header_ref: str | None = None,
    footer_ref: str | None = None,
) -> str:
    refs = ""
    if header_ref:
        refs += f'<w:headerReference w:type="default" r:id="{header_ref}"/>'
    if footer_ref:
        refs += f'<w:footerReference w:type="default" r:id="{footer_ref}"/>'
    top, right, bottom, left = margins
    width, height = (15840, 12240) if landscape else (12240, 15840)
    return (
        f"<w:sectPr>{refs}"
        f'<w:type w:val="{break_type}"/>'
        f'<w:pgSz w:w="{width}" w:h="{height}"/>'
        f'<w:pgMar w:top="{top}" w:right="{right}" w:bottom="{bottom}" w:left="{left}" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )


def main() -> None:
    header_one = (
        XML + f'<w:hdr xmlns:w="{W}"><w:p>{run("First section header")}</w:p></w:hdr>'
    )
    footer_one = (
        XML + f'<w:ftr xmlns:w="{W}">'
        f"<w:p>{run('Section footer page ')}{page_field()}{run(' of ')}{total_pages_field()}</w:p>"
        "</w:ftr>"
    )
    header_three = (
        XML + f'<w:hdr xmlns:w="{W}"><w:p>{run("Third section header")}</w:p></w:hdr>'
    )

    section_one_break = sect(
        "nextPage",
        header_ref="rId3",
        footer_ref="rId4",
    )
    body = (
        para("Section one first.")
        + para("Section one second.")
        + para("Section one last.", section_one_break)
    )
    section_two_break = sect("continuous")
    body += (
        para("Section two first.")
        + para("Section two second.")
        + para("Section two last.", section_two_break)
    )
    body += para("Section three first.") + para("Section three second.")
    body += sect(
        "nextPage",
        landscape=True,
        margins=(1080, 1440, 1080, 1800),
        header_ref="rId5",
    )
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}</w:body></w:document>"
    )
    content_types = (
        XML + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/header1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/header2.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/footer1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )
    package_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{WD_REL}/settings" Target="settings.xml"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/header" Target="header2.xml"/>'
        "</Relationships>"
    )
    settings = (
        XML + f'<w:settings xmlns:w="{W}"><w:defaultTabStop w:val="720"/></w:settings>'
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
        "word/settings.xml": settings,
        "word/header1.xml": header_one,
        "word/header2.xml": header_three,
        "word/footer1.xml": footer_one,
    }
    path = HERE / "continuous-sections.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"continuous-sections.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
