"""Generate the Phase 1 table fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make a
rerun write the same bytes. Run from the repository root:

    python fixtures/phase-1/generate.py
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
DOC_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
)
FIXED_TIME = (2026, 12, 19, 0, 0, 0)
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


def rpr(
    *,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    sz: int | None = None,
) -> str:
    inner = []
    if bold:
        inner.append("<w:b/>")
    if italic:
        inner.append("<w:i/>")
    if color:
        inner.append(f'<w:color w:val="{color}"/>')
    if sz:
        inner.append(f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>')
    return f"<w:rPr>{''.join(inner)}</w:rPr>" if inner else ""


def run(text: str, **fmt) -> str:
    return f'<w:r>{rpr(**fmt)}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(runs: str = "", *, jc: str | None = None, after: int | None = None) -> str:
    props = []
    if after is not None:
        props.append(f'<w:spacing w:after="{after}"/>')
    if jc:
        props.append(f'<w:jc w:val="{jc}"/>')
    ppr = f"<w:pPr>{''.join(props)}</w:pPr>" if props else ""
    return f"<w:p>{ppr}{runs}</w:p>"


def borders() -> str:
    return (
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
        '<w:insideV w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
        "</w:tblBorders>"
    )


GRID = [2200, 1100, 1800, 1900]
GRID_XML = "".join(f'<w:gridCol w:w="{width}"/>' for width in GRID)


def cell(
    text: str,
    width: int,
    *,
    bold: bool = False,
    shading: str | None = None,
    v_align: str | None = None,
    span: int = 0,
    v_merge: str | None = None,
    jc: str | None = None,
    margins: dict[str, int] | None = None,
) -> str:
    tcpr = [f'<w:tcW w:w="{width}" w:type="dxa"/>']
    if span:
        tcpr.append(f'<w:gridSpan w:val="{span}"/>')
    if v_merge == "restart":
        tcpr.append('<w:vMerge w:val="restart"/>')
    elif v_merge == "continue":
        tcpr.append("<w:vMerge/>")
    if shading:
        tcpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    if margins:
        tcpr.append(
            "<w:tcMar>"
            + "".join(
                f'<w:{side} w:w="{value}" w:type="dxa"/>'
                for side, value in margins.items()
            )
            + "</w:tcMar>"
        )
    if v_align:
        tcpr.append(f'<w:vAlign w:val="{v_align}"/>')
    return f"<w:tc><w:tcPr>{''.join(tcpr)}</w:tcPr>{para(run(text, bold=bold), jc=jc)}</w:tc>"


def row(cells: list[str], *, header: bool = False, height: int | None = None) -> str:
    trpr = ["<w:cantSplit/>"]
    if height is not None:
        trpr.append(f'<w:trHeight w:val="{height}" w:hRule="atLeast"/>')
    if header:
        trpr.append("<w:tblHeader/>")
    trpr_xml = f"<w:trPr>{''.join(trpr)}</w:trPr>" if trpr else ""
    return f"<w:tr>{trpr_xml}{''.join(cells)}</w:tr>"


def build_table() -> str:
    rows: list[str] = []
    rows.append(
        row(
            [
                cell("Item", GRID[0], bold=True, shading="D9E2F3", v_align="center"),
                cell(
                    "Qty",
                    GRID[1],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
                cell(
                    "Unit price",
                    GRID[2],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
                cell(
                    "Total",
                    GRID[3],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
            ],
            header=True,
        )
    )

    items = [
        ("A4 paper, 80 gsm", "10", "4.50", "45.00"),
        ("Blue ink cartridge, pack of 10", "2", "12.00", "24.00"),
        ("Foldback clips, 25 mm", "5", "3.20", "16.00"),
        ("Lever arch file, blue", "12", "2.75", "33.00"),
        ("Envelopes, DL window", "100", "0.15", "15.00"),
        ("Sticky notes, yellow", "8", "1.10", "8.80"),
        ("Board marker, black", "24", "0.95", "22.80"),
        ("Correction tape", "6", "1.40", "8.40"),
        ("Desk organiser, wire", "2", "8.90", "17.80"),
        ("Index dividers, 10 pack", "4", "2.10", "8.40"),
        ("Notebook, squared", "15", "1.80", "27.00"),
        ("Toner cartridge, black", "1", "58.00", "58.00"),
        ("Pencil, HB", "30", "0.35", "10.50"),
        ("Rubber bands, 100 g", "3", "1.25", "3.75"),
        ("Scissors, 21 cm", "2", "4.60", "9.20"),
        ("Stapler, full strip", "2", "6.50", "13.00"),
        ("Staples, 24/6", "10", "0.70", "7.00"),
        ("Tape dispenser", "3", "3.40", "10.20"),
        ("Whiteboard marker, red", "12", "1.05", "12.60"),
        ("Wipes, screen 100 pack", "4", "3.90", "15.60"),
        ("Label printer roll", "2", "11.50", "23.00"),
        ("Shredder bags, 50 pack", "1", "9.95", "9.95"),
    ]

    for index, (item, qty, price, total) in enumerate(items):
        if index == 4:
            # A vertical merge over two rows: the first column cell starts the
            # merge with a shaded note, the next row continues it empty.
            rows.append(
                row(
                    [
                        cell(
                            "Stock note: deliveries arrive on Tuesday and Friday; check the shelf.",
                            GRID[0],
                            v_merge="restart",
                            shading="FFF2CC",
                            v_align="center",
                        ),
                        cell(qty, GRID[1], jc="right"),
                        cell(price, GRID[2], jc="right"),
                        cell(total, GRID[3], jc="right"),
                    ]
                )
            )
            continue
        if index == 5:
            next_item, next_qty, next_price, next_total = items[index]
            rows.append(
                row(
                    [
                        cell("", GRID[0], v_merge="continue"),
                        cell(next_qty, GRID[1], jc="right"),
                        cell(next_price, GRID[2], jc="right"),
                        cell(next_total, GRID[3], jc="right"),
                    ]
                )
            )
            continue
        rows.append(
            row(
                [
                    cell(item, GRID[0]),
                    cell(qty, GRID[1], jc="right"),
                    cell(price, GRID[2], jc="right"),
                    cell(total, GRID[3], jc="right"),
                ]
            )
        )

    # A row with a stored minimum height and the three vertical alignments.
    rows.append(
        row(
            [
                cell("Top aligned", GRID[0], v_align="top"),
                cell("Centred", GRID[1], v_align="center"),
                cell("Bottom aligned", GRID[2], v_align="bottom"),
                cell("Default top", GRID[3]),
            ],
            height=720,
        )
    )

    # A cell spanning three columns, with its shading.
    rows.append(
        row(
            [
                cell(
                    "Subtotal for the spring order",
                    GRID[0] + GRID[1] + GRID[2],
                    span=3,
                    bold=True,
                    shading="F2F2F2",
                    jc="right",
                ),
                cell("389.05", GRID[3], bold=True, shading="F2F2F2", jc="right"),
            ]
        )
    )

    return (
        "<w:tbl><w:tblPr>"
        f'<w:tblW w:w="{sum(GRID)}" w:type="dxa"/>'
        + borders()
        + '<w:tblLayout w:type="fixed"/>'
        "<w:tblCellMar>"
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="110" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="110" w:type="dxa"/>'
        "</w:tblCellMar>"
        "</w:tblPr>"
        f"<w:tblGrid>{GRID_XML}</w:tblGrid>" + "".join(rows) + "</w:tbl>"
    )


def main() -> None:
    body = (
        para(run("A simple table follows this paragraph."))
        + build_table()
        + para(run("Text after the table."))
        + para(run("The table above spans two pages and repeats its header row."))
    )
    sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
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
        f'<Relationship Id="rId1" Type="{DOC_REL}" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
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
    path = HERE / "table-simple.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"table-simple.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
