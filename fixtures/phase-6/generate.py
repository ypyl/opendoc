"""Generate the Phase 6 multiple section fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make a
rerun write the same bytes. Run from the repository root:

    python fixtures/phase-6/generate.py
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

SETTINGS = XML + f'<w:settings xmlns:w="{W}"><w:evenAndOddHeaders/></w:settings>'


def run(text: str, *, bold: bool = False, italic: bool = False) -> str:
    rpr = []
    if bold:
        rpr.append("<w:b/>")
    if italic:
        rpr.append("<w:i/>")
    rpr_xml = f"<w:rPr>{''.join(rpr)}</w:rPr>" if rpr else ""
    return f'<w:r>{rpr_xml}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(runs: str, ppr: str = "") -> str:
    props = f"<w:pPr>{ppr}</w:pPr>" if ppr else ""
    return f"<w:p>{props}{runs}</w:p>"


def page_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def total_pages_field() -> str:
    return '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>5</w:t></w:r></w:fldSimple>'


def part_xml(root: str, content: str) -> str:
    return XML + f'<w:{root} xmlns:w="{W}" xmlns:r="{R}">{content}</w:{root}>'


def footer(prefix: str, align: str) -> str:
    return part_xml(
        "ftr",
        para(
            run(f"{prefix} - Page ") + page_field() + run(" of ") + total_pages_field(),
            f'<w:jc w:val="{align}"/>',
        ),
    )


def build_parts() -> dict[str, str]:
    return {
        "word/header1.xml": part_xml(
            "hdr", para(run("Section one header", bold=True), '<w:jc w:val="center"/>')
        ),
        "word/footer1.xml": footer("Section one footer", "center"),
        "word/header2.xml": part_xml("hdr", para(run("Section one even header", italic=True))),
        "word/footer2.xml": footer("Section one even footer", "left"),
        "word/header3.xml": part_xml("hdr", para(run("Section two default header", bold=True))),
        "word/footer3.xml": footer("Section two default footer", "center"),
        "word/header4.xml": part_xml("hdr", para(run("Section two first header", bold=True))),
        "word/footer4.xml": footer("Section two first footer", "left"),
        "word/header5.xml": part_xml(
            "hdr", para(run("Section two even header", italic=True), '<w:jc w:val="right"/>')
        ),
        "word/footer5.xml": footer("Section two even footer", "right"),
    }


def ref(kind: str, ref_type: str, rel_id: str) -> str:
    return f'<w:{kind}Reference w:type="{ref_type}" r:id="{rel_id}"/>'


def section_one_sect() -> str:
    return (
        "<w:sectPr>"
        + ref("header", "default", "rId3")
        + ref("header", "even", "rId5")
        + ref("footer", "default", "rId4")
        + ref("footer", "even", "rId6")
        + '<w:type w:val="nextPage"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="567" w:footer="850" w:gutter="0"/>'
        "</w:sectPr>"
    )


def section_two_sect() -> str:
    return (
        "<w:sectPr>"
        + ref("header", "default", "rId7")
        + ref("header", "first", "rId9")
        + ref("header", "even", "rId11")
        + ref("footer", "default", "rId8")
        + ref("footer", "first", "rId10")
        + ref("footer", "even", "rId12")
        + '<w:type w:val="nextPage"/>'
        '<w:pgSz w:w="16838" w:h="11906"/>'
        '<w:pgMar w:top="1080" w:right="1440" w:bottom="1080" w:left="1800" '
        'w:header="720" w:footer="1000" w:gutter="0"/>'
        "<w:titlePg/>"
        "</w:sectPr>"
    )


def build_body() -> str:
    return (
        para(run("Section one page one."))
        + para(run("Section one page two."), f"<w:pageBreakBefore/>{section_one_sect()}")
        + para(run("Section two page one."))
        + para(run("Section two page two."), f"<w:pageBreakBefore/>{section_two_sect()}")
        + para(run("Section three page one."))
    )


def main() -> None:
    body = build_body()
    final_sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="800" w:footer="950" w:gutter="0"/>'
        "</w:sectPr>"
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
        '<Override PartName="/word/settings.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        + "".join(
            f'<Override PartName="/word/header{index}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
            for index in range(1, 6)
        )
        + "".join(
            f'<Override PartName="/word/footer{index}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
            for index in range(1, 6)
        )
        + "</Types>"
    )
    package_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    rels = [
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>',
        f'<Relationship Id="rId2" Type="{WD_REL}/settings" Target="settings.xml"/>',
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>',
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>',
        f'<Relationship Id="rId5" Type="{WD_REL}/header" Target="header2.xml"/>',
        f'<Relationship Id="rId6" Type="{WD_REL}/footer" Target="footer2.xml"/>',
        f'<Relationship Id="rId7" Type="{WD_REL}/header" Target="header3.xml"/>',
        f'<Relationship Id="rId8" Type="{WD_REL}/footer" Target="footer3.xml"/>',
        f'<Relationship Id="rId9" Type="{WD_REL}/header" Target="header4.xml"/>',
        f'<Relationship Id="rId10" Type="{WD_REL}/footer" Target="footer4.xml"/>',
        f'<Relationship Id="rId11" Type="{WD_REL}/header" Target="header5.xml"/>',
        f'<Relationship Id="rId12" Type="{WD_REL}/footer" Target="footer5.xml"/>',
    ]
    document_rels = XML + f'<Relationships xmlns="{REL}">' + "".join(rels) + "</Relationships>"
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{final_sect}</w:body></w:document>"
    )
    parts: dict[str, str] = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
        "word/settings.xml": SETTINGS,
        **build_parts(),
    }
    path = HERE / "sections.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"sections.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
