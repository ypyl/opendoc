"""Generate the Phase 24 .docx list-text-format fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-24/generate.py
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

LISTS: list[tuple[str, int, list[str]]] = [
    ("ordinal", 1, ["First ordinal item", "Second ordinal item", "Third ordinal item"]),
    (
        "ordinal",
        11,
        ["Eleventh ordinal item", "Twelfth ordinal item", "Thirteenth ordinal item"],
    ),
    ("ordinal", 21, ["Twenty-first ordinal item", "Twenty-second ordinal item"]),
    (
        "ordinal",
        101,
        [
            "One hundred first ordinal item with enough words to wrap onto a "
            "second line at the stored list text indent."
        ],
    ),
    ("cardinalText", 1, ["One cardinal item", "Two cardinal item"]),
    ("cardinalText", 21, ["Twenty-one cardinal item"]),
    ("cardinalText", 101, ["One hundred one cardinal item"]),
    ("ordinalText", 1, ["First word item", "Second word item"]),
    ("ordinalText", 11, ["Eleventh word item"]),
    ("ordinalText", 21, ["Twenty-first word item"]),
    ("ordinalText", 100, ["One hundredth word item"]),
    ("ordinalText", 101, ["One hundred first word item"]),
]


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(text: str, ppr: str = "") -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{run(text)}</w:p>"


def list_para(text: str, num_id: int) -> str:
    return para(
        text,
        f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>',
    )


def lvl(fmt: str, start: int) -> str:
    return (
        '<w:lvl w:ilvl="0">'
        f'<w:start w:val="{start}"/>'
        f'<w:numFmt w:val="{fmt}"/>'
        '<w:lvlText w:val="%1"/>'
        '<w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>'
        "</w:lvl>"
    )


def build_numbering() -> str:
    abstracts = []
    nums = []
    for index, (fmt, start, _) in enumerate(LISTS):
        abstract_id = index
        num_id = index + 1
        abstracts.append(
            f'<w:abstractNum w:abstractNumId="{abstract_id}">'
            f'<w:multiLevelType w:val="singleLevel"/>{lvl(fmt, start)}</w:abstractNum>'
        )
        nums.append(
            f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/></w:num>'
        )
    return (
        XML
        + f'<w:numbering xmlns:w="{W}">'
        + "".join(abstracts + nums)
        + "</w:numbering>"
    )


def build_body() -> str:
    parts = [para("Before text-format lists.")]
    for index, (_, _, items) in enumerate(LISTS):
        num_id = index + 1
        for item in items:
            parts.append(list_para(item, num_id))
    parts.append(para("After text-format lists."))
    return "".join(parts)


def main() -> None:
    body = build_body()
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
        '<Override PartName="/word/numbering.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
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
        f'<Relationship Id="rId2" Type="{WD_REL}/numbering" Target="numbering.xml"/>'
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
        "word/numbering.xml": build_numbering(),
    }
    path = HERE / "list-text-formats.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"list-text-formats.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
