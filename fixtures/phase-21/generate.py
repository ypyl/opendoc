"""Generate the Phase 21 .docx vertically merged split-row fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-21/generate.py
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


def build_table() -> str:
    split_paragraphs = "".join(para(f"Split line {line}.") for line in range(1, 57))
    row_one = (
        "<w:tr><w:trPr></w:trPr>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="3200" w:type="dxa"/>'
        '<w:vMerge w:val="restart"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>'
        "</w:tcPr>" + para("Merged top") + "</w:tc>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="4800" w:type="dxa"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>'
        "</w:tcPr>" + split_paragraphs + "</w:tc>"
        "</w:tr>"
    )
    row_two = (
        "<w:tr><w:trPr></w:trPr>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="3200" w:type="dxa"/>'
        "<w:vMerge/>"
        "</w:tcPr>" + para("") + "</w:tc>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="4800" w:type="dxa"/>'
        "</w:tcPr>" + para("Second right") + "</w:tc>"
        "</w:tr>"
    )
    row_three = (
        "<w:tr><w:trPr></w:trPr>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="3200" w:type="dxa"/>'
        "</w:tcPr>" + para("After merge left") + "</w:tc>"
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="4800" w:type="dxa"/>'
        "</w:tcPr>" + para("After merge right") + "</w:tc>"
        "</w:tr>"
    )
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="8000" w:type="dxa"/>'
        '<w:jc w:val="left"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
        "</w:tblBorders>"
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="4800"/></w:tblGrid>'
        + row_one
        + row_two
        + row_three
        + "</w:tbl>"
    )


def main() -> None:
    body = para("Before merge table.") + build_table() + para("After merge table.")
    sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1800" '
        'w:header="720" w:footer="720" w:gutter="0"/>'
        "</w:sectPr>"
    )
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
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
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    path = HERE / "vertical-merge-row-splitting.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"vertical-merge-row-splitting.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
