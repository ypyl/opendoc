"""Generate the Phase 74 .docx list-zero-formats fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-74/generate.py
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


def list_para(text: str, num_id: int) -> str:
    return (
        "<w:p><w:pPr><w:numPr>"
        '<w:ilvl w:val="0"/>'
        f'<w:numId w:val="{num_id}"/>'
        "</w:numPr></w:pPr>"
        f"{run(text)}</w:p>"
    )


def lvl(fmt: str, text: str) -> str:
    return (
        '<w:lvl w:ilvl="0">'
        '<w:start w:val="1"/>'
        f'<w:numFmt w:val="{fmt}"/>'
        '<w:suff w:val="space"/>'
        f'<w:lvlText w:val="{escape(text)}"/>'
        '<w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
        "</w:lvl>"
    )


def abstract_num(abstract_id: int, level: str) -> str:
    return (
        f'<w:abstractNum w:abstractNumId="{abstract_id}">'
        '<w:multiLevelType w:val="hybridMultilevel"/>'
        f"{level}</w:abstractNum>"
    )


def num(num_id: int, abstract_id: int, start_override: int | None = None) -> str:
    override = ""
    if start_override is not None:
        override = (
            '<w:lvlOverride w:ilvl="0">'
            f'<w:startOverride w:val="{start_override}"/>'
            "</w:lvlOverride>"
        )
    return (
        f'<w:num w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abstract_id}"/>'
        f"{override}</w:num>"
    )


def build_numbering() -> str:
    abstracts = (
        abstract_num(0, lvl("decimalZero", "%1."))
        + abstract_num(1, lvl("none", "%1."))
        + abstract_num(2, lvl("none", "%1"))
        + abstract_num(3, lvl("none", "Note %1:"))
    )
    nums = num(1, 0) + num(2, 1) + num(3, 2) + num(4, 3) + num(5, 0, start_override=9)
    return XML + f'<w:numbering xmlns:w="{W}">{abstracts}{nums}</w:numbering>'


def build_body() -> str:
    return (
        para("Before zero-format lists.")
        + list_para("Zero item one.", 1)
        + list_para("Zero item two.", 1)
        + list_para("Zero item three.", 1)
        + para("Between zero formats.")
        + list_para("None dot one.", 2)
        + list_para("None dot two.", 2)
        + list_para("None bare one.", 3)
        + list_para("None bare two.", 3)
        + list_para("None label one.", 4)
        + list_para("None label two.", 4)
        + para("Before override zero list.")
        + list_para("Override nine.", 5)
        + list_para("Override ten.", 5)
        + para("After zero-format lists.")
    )


def main() -> None:
    body = build_body()
    numbering = build_numbering()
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
        "word/numbering.xml": numbering,
    }
    path = HERE / "list-zero-formats.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"list-zero-formats.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
