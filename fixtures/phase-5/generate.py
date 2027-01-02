"""Generate the Phase 5 header/footer variant fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids and text make a
rerun write the same bytes. Run from the repository root:

    python fixtures/phase-5/generate.py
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


def page_field(complex_form: bool, result: str = "1") -> str:
    if not complex_form:
        return f'<w:fldSimple w:instr=" PAGE "><w:r><w:t>{result}</w:t></w:r></w:fldSimple>'
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def total_pages_field(complex_form: bool, result: str = "4") -> str:
    if not complex_form:
        return f'<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>{result}</w:t></w:r></w:fldSimple>'
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r><w:t>{result}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def part_xml(root: str, content: str) -> str:
    return XML + f'<w:{root} xmlns:w="{W}" xmlns:r="{R}">{content}</w:{root}>'


def build_parts() -> dict[str, str]:
    return {
        "word/header1.xml": part_xml(
            "hdr", para(run("Default header", bold=True), '<w:jc w:val="center"/>')
        ),
        "word/footer1.xml": part_xml(
            "ftr",
            para(
                run("Default footer - Page ")
                + page_field(False)
                + run(" of ")
                + total_pages_field(False),
                '<w:jc w:val="center"/>',
            ),
        ),
        "word/header2.xml": part_xml("hdr", para(run("First page header", bold=True))),
        "word/footer2.xml": part_xml(
            "ftr",
            para(
                run("First footer - Page ")
                + page_field(False)
                + run(" of ")
                + total_pages_field(True),
            ),
        ),
        "word/header3.xml": part_xml(
            "hdr", para(run("Even page header", italic=True), '<w:jc w:val="right"/>')
        ),
        "word/footer3.xml": part_xml(
            "ftr",
            para(
                run("Even footer - Page ")
                + page_field(True)
                + run(" of ")
                + total_pages_field(False),
                '<w:jc w:val="right"/>',
            ),
        ),
    }


def build_body() -> str:
    return "".join(
        para(
            run(f"Page {index} body."),
            '<w:pageBreakBefore/>' if index > 1 else "",
        )
        for index in range(1, 5)
    )


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId3"/>'
        '<w:headerReference w:type="first" r:id="rId5"/>'
        '<w:headerReference w:type="even" r:id="rId7"/>'
        '<w:footerReference w:type="default" r:id="rId4"/>'
        '<w:footerReference w:type="first" r:id="rId6"/>'
        '<w:footerReference w:type="even" r:id="rId8"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="567" w:footer="850" w:gutter="0"/>'
        "<w:titlePg/>"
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
        '<Override PartName="/word/header1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/header2.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/header3.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/footer1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/word/footer2.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/word/footer3.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    )
    package_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML
        + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/header" Target="header2.xml"/>'
        f'<Relationship Id="rId6" Type="{WD_REL}/footer" Target="footer2.xml"/>'
        f'<Relationship Id="rId7" Type="{WD_REL}/header" Target="header3.xml"/>'
        f'<Relationship Id="rId8" Type="{WD_REL}/footer" Target="footer3.xml"/>'
        f'<Relationship Id="rId9" Type="{WD_REL}/settings" Target="settings.xml"/>'
        "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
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
    path = HERE / "header-variants.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))
    print(f"header-variants.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
