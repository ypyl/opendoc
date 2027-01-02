"""Generate the Phase 83 .docx line-numbering fixtures in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-83/generate.py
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
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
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


def para(text: str, ppr: str = "") -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{run(text)}</w:p>"


def edge(side: str, color: str = "FF0000") -> str:
    return f'<w:{side} w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'


def cell(text: str) -> str:
    return f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{para(text)}</w:tc>'


def table() -> str:
    borders = "".join(
        edge(side) for side in ("top", "left", "bottom", "right", "insideH", "insideV")
    )
    margins = (
        "<w:tblCellMar>"
        '<w:top w:w="0" w:type="dxa"/>'
        '<w:left w:w="100" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/>'
        '<w:right w:w="100" w:type="dxa"/>'
        "</w:tblCellMar>"
    )
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="6000" w:type="dxa"/>'
        f"<w:tblBorders>{borders}</w:tblBorders>"
        f"{margins}"
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        f"<w:tr>{cell('Cell one.')}{cell('Cell two.')}</w:tr>"
        "</w:tbl>"
    )


def document_xml(body: str, ln: str) -> str:
    sect = f"<w:sectPr>{GEOMETRY}{ln}</w:sectPr>"
    return (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
    )


def write_docx(name: str, document: str) -> None:
    content_types = (
        XML + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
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
        "</Relationships>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    path = HERE / name
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for part in sorted(parts):
            info = zipfile.ZipInfo(part, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[part].encode("utf-8"))
    print(f"{name}  {path.stat().st_size} bytes")


def main() -> None:
    continuous_ln = '<w:lnNumType w:countBy="2" w:start="1" w:distance="720" w:restart="continuous"/>'
    continuous_body = (
        para("First numbered line.")
        + "<w:p/>"
        + para("Third numbered line.")
        + table()
        + para("After table line.")
        + para("Page two first.", "<w:pageBreakBefore/>")
        + para("Page two second.")
    )
    write_docx("line-numbering.docx", document_xml(continuous_body, continuous_ln))

    new_page_ln = (
        '<w:lnNumType w:countBy="2" w:start="1" w:distance="720" w:restart="newPage"/>'
    )
    new_page_body = (
        para("Page one first.")
        + para("Page one second.")
        + para("Page two first.", "<w:pageBreakBefore/>")
        + para("Page two second.")
    )
    write_docx("line-numbering-new-page.docx", document_xml(new_page_body, new_page_ln))


if __name__ == "__main__":
    main()
