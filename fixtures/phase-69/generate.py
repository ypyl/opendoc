"""Generate the Phase 69 .docx table-cell-content-controls fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-69/generate.py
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


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str) -> str:
    return f"<w:p>{run(text)}</w:p>"


def cell(text: str, width: int = 3000) -> str:
    return (
        f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{para(text)}</w:tc>'
    )


def sdt(content: str, alias: str, ident: int) -> str:
    return (
        "<w:sdt><w:sdtPr>"
        f'<w:alias w:val="{alias}"/>'
        f'<w:tag w:val="cell-{ident}"/>'
        f'<w:id w:val="{ident}"/>'
        "</w:sdtPr>"
        f"<w:sdtContent>{content}</w:sdtContent>"
        "</w:sdt>"
    )


def table(rows: str) -> str:
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="6000" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        f"{rows}</w:tbl>"
    )


def main() -> None:
    rows = (
        "<w:tr>"
        + cell("Row one A.")
        + cell("Row one B.")
        + "</w:tr>"
        + "<w:tr>"
        + sdt(cell("Controlled cell A."), "first", 1)
        + cell("Cell B.")
        + "</w:tr>"
        + "<w:tr>"
        + cell("Row three A.")
        + sdt(cell("Controlled cell B."), "second", 2)
        + "</w:tr>"
        + "<w:tr>"
        + sdt(sdt(cell("Nested controlled A."), "inner", 3), "outer", 4)
        + cell("Cell D.")
        + "</w:tr>"
    )
    body = para("Before cell controls.") + table(rows) + para("After cell controls.")
    sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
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
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    path = HERE / "table-cell-content-controls.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"table-cell-content-controls.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
