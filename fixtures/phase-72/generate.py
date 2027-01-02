"""Generate the Phase 72 .docx line-unit-spacing fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make
a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-72/generate.py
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


def para(text: str, spacing: str) -> str:
    return f"<w:p><w:pPr><w:spacing {spacing}/></w:pPr>{run(text)}</w:p>"


def part_xml(root: str, content: str) -> str:
    return XML + f'<w:{root} xmlns:w="{W}" xmlns:r="{R}">{content}</w:{root}>'


def build_body() -> str:
    table = (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="5000" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
        "<w:tr><w:tc><w:tcPr>"
        '<w:tcW w:w="5000" w:type="dxa"/>'
        "</w:tcPr>"
        + para("Cell line one.", 'w:before="0" w:afterLines="100"')
        + para("Cell line two.", 'w:before="0" w:after="0"')
        + "</w:tc></w:tr></w:tbl>"
    )
    return (
        para("Before line-unit spacing.", 'w:before="0" w:after="0"')
        + para("After lines 100.", 'w:before="0" w:afterLines="100"')
        + para("Following after lines 100.", 'w:before="0" w:after="0"')
        + para("Before lines 100.", 'w:beforeLines="100" w:after="0"')
        + para("After lines 200.", 'w:before="0" w:afterLines="200"')
        + para("Following after lines 200.", 'w:before="0" w:after="0"')
        + para("Before lines 200.", 'w:beforeLines="200" w:after="0"')
        + para("Explicit before 480.", 'w:before="480" w:after="0"')
        + para(
            "Explicit before wins.",
            'w:before="480" w:beforeLines="100" w:after="0"',
        )
        + para("Explicit after 480.", 'w:before="0" w:after="480"')
        + para(
            "Explicit after wins.",
            'w:before="0" w:after="480" w:afterLines="100"',
        )
        + para("Following explicit after.", 'w:before="0" w:after="0"')
        + table
        + para("After line-unit spacing.", 'w:before="0" w:after="0"')
    )


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId3"/>'
        '<w:footerReference w:type="default" r:id="rId4"/>'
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
        '<Override PartName="/word/header1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/footer1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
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
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>'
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
        "word/header1.xml": part_xml(
            "hdr",
            para("Header first.", 'w:before="0" w:after="0"')
            + para("Header before lines.", 'w:beforeLines="100" w:after="0"'),
        ),
        "word/footer1.xml": part_xml(
            "ftr",
            para("Footer first.", 'w:before="0" w:afterLines="100"')
            + para("Footer second.", 'w:before="0" w:after="0"'),
        ),
    }
    path = HERE / "line-unit-spacing.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"line-unit-spacing.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
