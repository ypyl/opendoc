"""Generate the Phase 18 .docx table row splitting fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-18/generate.py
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


def run(text: str, *, bold: bool = False) -> str:
    rpr = "<w:rPr><w:b/></w:rPr>" if bold else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str) -> str:
    return f"<w:p>{run(text)}</w:p>"


def cell(
    text: str, width: int, *, bold: bool = False, shading: str | None = None
) -> str:
    props = [f'<w:tcW w:w="{width}" w:type="dxa"/>']
    if shading:
        props.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    return (
        f"<w:tc><w:tcPr>{''.join(props)}</w:tcPr>"
        f"<w:p>{run(text, bold=bold)}</w:p></w:tc>"
    )


def cell_lines(lines: list[str], width: int, *, shading: str | None = None) -> str:
    props = [f'<w:tcW w:w="{width}" w:type="dxa"/>']
    if shading:
        props.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    paragraphs = "".join(f"<w:p>{run(line)}</w:p>" for line in lines)
    return f"<w:tc><w:tcPr>{''.join(props)}</w:tcPr>{paragraphs}</w:tc>"


def row(
    cells: list[str],
    *,
    header: bool = False,
    cant_split: bool = False,
    height: int | None = None,
    height_rule: str = "atLeast",
) -> str:
    props = []
    if cant_split:
        props.append("<w:cantSplit/>")
    if height is not None:
        props.append(f'<w:trHeight w:val="{height}" w:hRule="{height_rule}"/>')
    if header:
        props.append("<w:tblHeader/>")
    tr_pr = f"<w:trPr>{''.join(props)}</w:trPr>" if props else ""
    return f"<w:tr>{tr_pr}{''.join(cells)}</w:tr>"


def build_table() -> str:
    grid = [4800, 4560]
    split_lines = [f"Split cell line {index}." for index in range(1, 57)]
    whole_lines = [f"Whole cell line {index}." for index in range(1, 7)]
    rows = [
        row(
            [
                cell("Split header A", grid[0], bold=True, shading="D9E2F3"),
                cell("Split header B", grid[1], bold=True, shading="D9E2F3"),
            ],
            header=True,
        ),
        row(
            [cell("Exact short A", grid[0]), cell("Exact B", grid[1])],
            height=1200,
            height_rule="exact",
        ),
        row(
            [
                cell_lines(split_lines, grid[0], shading="D9E2F3"),
                cell_lines(["Split B"], grid[1], shading="FFF2CC"),
            ],
        ),
        row(
            [cell_lines(whole_lines, grid[0]), cell_lines(["Whole B"], grid[1])],
            cant_split=True,
        ),
    ]
    borders = (
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
        "</w:tblBorders>"
    )
    return (
        "<w:tbl><w:tblPr>"
        f'<w:tblW w:w="{sum(grid)}" w:type="dxa"/>{borders}'
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        f"<w:tblGrid>{''.join(f'<w:gridCol w:w="{width}"/>' for width in grid)}</w:tblGrid>"
        + "".join(rows)
        + "</w:tbl>"
    )


def main() -> None:
    body = para("Before split table.") + build_table() + para("After split table.")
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
    path = HERE / "table-row-splitting.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"table-row-splitting.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
