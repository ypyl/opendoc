"""Generate the Phase 2 list fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make a
rerun write the same bytes. Run from the repository root:

    python fixtures/phase-2/generate.py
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
DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
NUM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
FIXED_TIME = (2026, 12, 19, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

STYLES = (
    XML
    + f'<w:styles xmlns:w="{W}">'
    "<w:docDefaults>"
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    "</w:styles>"
)


def rpr(*, bold: bool = False) -> str:
    return "<w:rPr><w:b/></w:rPr>" if bold else ""


def run(text: str, *, bold: bool = False) -> str:
    return f'<w:r>{rpr(bold=bold)}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str, ppr: str = "", *, bold: bool = False) -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{run(text, bold=bold)}</w:p>"


def list_para(text: str, num_id: int, ilvl: int = 0, *, bold: bool = False) -> str:
    return para(
        text,
        f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>',
        bold=bold,
    )


def lvl(
    ilvl: int,
    fmt: str,
    text: str,
    *,
    start: int = 1,
    left: int = 720,
    hanging: int = 360,
) -> str:
    return (
        f'<w:lvl w:ilvl="{ilvl}">'
        f'<w:start w:val="{start}"/>'
        f'<w:numFmt w:val="{fmt}"/>'
        '<w:suff w:val="tab"/>'
        f'<w:lvlText w:val="{escape(text)}"/>'
        '<w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="{left}" w:hanging="{hanging}"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>'
        "</w:lvl>"
    )


def abstract_num(abstract_id: int, levels: list[str]) -> str:
    return (
        f'<w:abstractNum w:abstractNumId="{abstract_id}">'
        '<w:multiLevelType w:val="hybridMultilevel"/>'
        + "".join(levels)
        + "</w:abstractNum>"
    )


def num(num_id: int, abstract_id: int, *, override: tuple[int, int] | None = None) -> str:
    override_xml = ""
    if override is not None:
        ilvl, start = override
        override_xml = (
            f'<w:lvlOverride w:ilvl="{ilvl}">'
            f'<w:startOverride w:val="{start}"/>'
            "</w:lvlOverride>"
        )
    return (
        f'<w:num w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abstract_id}"/>'
        + override_xml
        + "</w:num>"
    )


ABSTRACT_NUMS = [
    # 0: bullets
    abstract_num(
        0,
        [
            lvl(0, "bullet", "\u2022", left=720, hanging=360),
            lvl(1, "bullet", "\u2013", left=1440, hanging=360),
        ],
    ),
    # 1: decimal with a nested letter pattern
    abstract_num(
        1,
        [
            lvl(0, "decimal", "%1.", left=720, hanging=360),
            lvl(1, "lowerLetter", "%1.%2.", left=1440, hanging=720),
        ],
    ),
    # 2: plain decimal reused by two independent lists
    abstract_num(2, [lvl(0, "decimal", "%1.", left=720, hanging=360)]),
    # 3: decimal starting at 3
    abstract_num(3, [lvl(0, "decimal", "%1.", start=3, left=720, hanging=360)]),
    # 4: upper letters
    abstract_num(4, [lvl(0, "upperLetter", "%1.", left=720, hanging=360)]),
    # 5: lower Roman
    abstract_num(5, [lvl(0, "lowerRoman", "%1.", left=720, hanging=360)]),
    # 6: upper Roman
    abstract_num(6, [lvl(0, "upperRoman", "%1.", left=720, hanging=360)]),
    # 7: list receiving a start override through its num reference
    abstract_num(7, [lvl(0, "decimal", "%1.", left=720, hanging=360)]),
    # 8: long numbered list crossing a page
    abstract_num(8, [lvl(0, "decimal", "%1.", left=720, hanging=360)]),
    # 9: the second independent decimal list
    abstract_num(9, [lvl(0, "decimal", "%1.", left=720, hanging=360)]),
]

NUMS = [
    num(1, 0),
    num(2, 1),
    num(3, 2),
    num(4, 9),
    num(5, 3),
    num(6, 4),
    num(7, 5),
    num(8, 6),
    num(9, 7, override=(0, 5)),
    num(10, 8),
]


def build_body() -> str:
    parts: list[str] = []
    parts.append(para("Lists in an ordinary document."))
    parts.append(para("Bulleted list:", bold=True))
    parts.append(list_para("Wireless keyboards", 1, 0))
    parts.append(list_para("Compact layout", 1, 1))
    parts.append(list_para("Full-size layout", 1, 1))
    parts.append(list_para("Laser mice", 1, 0))
    parts.append(
        list_para(
            "Ergonomic vertical mice with a charging cradle that keeps the desk tidy and runs for several weeks on one charge",
            1,
            0,
        )
    )

    parts.append(para("Nested numbered steps:", bold=True))
    parts.append(list_para("Prepare the order", 2, 0))
    parts.append(list_para("Confirm the delivery address", 2, 1))
    parts.append(list_para("Choose a payment method", 2, 1))
    parts.append(list_para("Pack the parcel", 2, 0))
    parts.append(list_para("Add a packing slip", 2, 1))
    parts.append(list_para("Seal the box", 2, 1))

    parts.append(para("Separate lists:", bold=True))
    parts.append(list_para("First list item one", 3, 0))
    parts.append(list_para("First list item two", 3, 0))
    parts.append(list_para("Second list item one", 4, 0))
    parts.append(list_para("Second list item two", 4, 0))

    parts.append(para("Formats and starts:", bold=True))
    parts.append(list_para("Starts at three", 5, 0))
    parts.append(list_para("Next is four", 5, 0))
    parts.append(list_para("Upper letter first", 6, 0))
    parts.append(list_para("Upper letter second", 6, 0))
    parts.append(list_para("Upper letter third", 6, 0))
    parts.append(list_para("Lower Roman first", 7, 0))
    parts.append(list_para("Lower Roman second", 7, 0))
    parts.append(list_para("Lower Roman third", 7, 0))
    parts.append(list_para("Lower Roman fourth", 7, 0))
    parts.append(list_para("Upper Roman first", 8, 0))
    parts.append(list_para("Upper Roman second", 8, 0))
    parts.append(list_para("Override starts at five", 9, 0))
    parts.append(list_para("Override continues at six", 9, 0))

    parts.append(para("A list that crosses a page break:", bold=True))
    for index in range(1, 24):
        parts.append(list_para(f"Follow-up task number {index}", 10, 0))
    return "".join(parts)


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
    numbering = (
        XML
        + f'<w:numbering xmlns:w="{W}">'
        + "".join(ABSTRACT_NUMS)
        + "".join(NUMS)
        + "</w:numbering>"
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
        '<Override PartName="/word/numbering.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
        "</Types>"
    )
    package_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{DOC_REL}" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{NUM_REL}" Target="numbering.xml"/>'
        "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
        "word/numbering.xml": numbering,
    }
    path = HERE / "lists.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"lists.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
