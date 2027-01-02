"""Generate the Phase 26 .docx text page-number-format fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-26/generate.py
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
FIXED_TIME = (2026, 12, 27, 0, 0, 0)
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

GEOMETRY = (
    '<w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
    'w:header="708" w:footer="708" w:gutter="0"/>'
)


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(runs: str, ppr: str = "") -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{runs}</w:p>"


def page_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>5</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def part_xml(root: str, content: str) -> str:
    return XML + f'<w:{root} xmlns:w="{W}" xmlns:r="{R}">{content}</w:{root}>'


def story(label: str) -> str:
    return para(run(f"{label} - Page ") + page_field(), '<w:jc w:val="center"/>')


def section_one_sect() -> str:
    return (
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId3"/>'
        '<w:footerReference w:type="default" r:id="rId4"/>'
        '<w:type w:val="nextPage"/>'
        '<w:pgNumType w:fmt="ordinal" w:start="5"/>' + GEOMETRY + "</w:sectPr>"
    )


def section_two_sect() -> str:
    return (
        "<w:sectPr>"
        '<w:type w:val="nextPage"/>'
        '<w:pgNumType w:fmt="cardinalText"/>' + GEOMETRY + "</w:sectPr>"
    )


def section_three_sect() -> str:
    return (
        "<w:sectPr>"
        '<w:pgNumType w:fmt="ordinalText" w:start="5"/>' + GEOMETRY + "</w:sectPr>"
    )


def build_body() -> str:
    return (
        para(run("Format section one page."), section_one_sect())
        + para(run("Format section two page one."))
        + para(
            run("Format section two page two."),
            "<w:pageBreakBefore/>" + section_two_sect(),
        )
        + para(run("Format section three page one."))
        + para(run("Format section three page two."), "<w:pageBreakBefore/>")
    )


def main() -> None:
    body = build_body()
    final_sect = section_three_sect()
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
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{final_sect}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
        "word/header1.xml": part_xml("hdr", story("Header")),
        "word/footer1.xml": part_xml("ftr", story("Footer")),
    }
    path = HERE / "page-number-text-formats.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"page-number-text-formats.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
