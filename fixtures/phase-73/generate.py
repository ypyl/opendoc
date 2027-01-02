"""Generate the Phase 73 .docx table-border-aliases fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-73/generate.py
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


def edge(side: str, color: str) -> str:
    return f'<w:{side} w:val="single" w:sz="12" w:space="0" w:color="{color}"/>'


def cell(text: str, borders: str = "") -> str:
    return (
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="3000" w:type="dxa"/>'
        f"{borders}"
        "</w:tcPr>"
        f"{para(text)}</w:tc>"
    )


def table(row_cells: str, borders: str = "") -> str:
    tbl_borders = f"<w:tblBorders>{borders}</w:tblBorders>" if borders else ""
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="6000" w:type="dxa"/>'
        f"{tbl_borders}"
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        f"<w:tr>{row_cells}</w:tr>"
        "</w:tbl>"
    )


def main() -> None:
    body = (
        para("Before table border aliases.")
        + table(
            cell("Alias table A.") + cell("Alias table B."),
            edge("start", "0000FF") + edge("end", "0000FF"),
        )
        + para("After alias table.")
        + table(
            cell("Control table A.") + cell("Control table B."),
            edge("left", "00AA00") + edge("right", "00AA00"),
        )
        + para("After control table.")
        + table(
            cell("Combined table A.") + cell("Combined table B."),
            edge("left", "FF0000")
            + edge("right", "FF0000")
            + edge("start", "0000FF")
            + edge("end", "0000FF"),
        )
        + para("After combined table.")
        + table(
            cell(
                "Alias cell A.",
                "<w:tcBorders>"
                + edge("start", "FF8800")
                + edge("end", "FF8800")
                + "</w:tcBorders>",
            )
            + cell("Cell B."),
        )
        + para("After alias cell.")
        + table(
            cell(
                "Combined cell A.",
                "<w:tcBorders>"
                + edge("left", "00AA00")
                + edge("right", "00AA00")
                + edge("start", "FF8800")
                + edge("end", "FF8800")
                + "</w:tcBorders>",
            )
            + cell("Cell D."),
        )
        + para("After table border aliases.")
    )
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
    path = HERE / "table-border-aliases.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"table-border-aliases.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
