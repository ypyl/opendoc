"""Generate the Phase 80 .docx cell-border-clearing fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-80/generate.py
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


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str) -> str:
    return f"<w:p>{run(text)}</w:p>"


def border(side: str, value: str = "single", color: str = "FF0000") -> str:
    return f'<w:{side} w:val="{value}" w:sz="12" w:space="0" w:color="{color}"/>'


def cell(text: str, override: str = "") -> str:
    borders = f"<w:tcBorders>{override}</w:tcBorders>" if override else ""
    return (
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="3000" w:type="dxa"/>'
        f"{borders}"
        "</w:tcPr>"
        f"{para(text)}</w:tc>"
    )


def table(rows: str, borders: bool = True) -> str:
    tbl_borders = ""
    if borders:
        tbl_borders = (
            "<w:tblBorders>"
            + border("top")
            + border("left")
            + border("bottom")
            + border("right")
            + border("insideH")
            + border("insideV")
            + "</w:tblBorders>"
        )
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="6000" w:type="dxa"/>'
        f"{tbl_borders}"
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        f"{rows}</w:tbl>"
    )


def main() -> None:
    clear_top_left = border("top", "nil") + border("left", "none")
    clear_bottom_right = border("bottom", "none") + border("right", "nil")
    body = (
        para("Before cell border clearing.")
        + table(
            "<w:tr>"
            + cell("Cleared A.", clear_top_left)
            + cell("Cell B.")
            + "</w:tr>"
            + "<w:tr>"
            + cell("Cell C.")
            + cell("Cleared D.", clear_bottom_right)
            + "</w:tr>"
        )
        + para("Between tables.")
        + table(
            "<w:tr>"
            + cell("Control A.")
            + cell("Control B.")
            + "</w:tr>"
            + "<w:tr>"
            + cell("Control C.")
            + cell("Control D.")
            + "</w:tr>"
        )
        + para("After cell border clearing.")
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
    path = HERE / "cell-border-clearing.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"cell-border-clearing.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
