"""Generate the Phase 14 .docx stored-result field fixture in this folder.

Only the Python standard library is used. Fixed timestamps, core properties
and text make a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-14/generate.py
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

CORE = (
    XML
    + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    "<dc:title>Fixture Report</dc:title>"
    "<dc:subject>Fixture Subject</dc:subject>"
    "<dc:creator>Fixture Author</dc:creator>"
    "<cp:lastModifiedBy>Fixture Author</cp:lastModifiedBy>"
    '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:modified>'
    "</cp:coreProperties>"
)


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def attr_escape(value: str) -> str:
    return escape(value, {'"': "&quot;"})


def complex_field(instruction: str, result_runs: str) -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {escape(instruction)} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + result_runs
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def simple_field(instruction: str, result_runs: str) -> str:
    return f'<w:fldSimple w:instr=" {attr_escape(instruction)} ">{result_runs}</w:fldSimple>'


def page_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def total_pages_field() -> str:
    return '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>2</w:t></w:r></w:fldSimple>'


def build_header() -> str:
    return (
        "<w:hdr "
        f'xmlns:w="{W}" xmlns:r="{R}">'
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/></w:pPr>'
        + run("Header field: ")
        + simple_field("TITLE", run("Fixture Report"))
        + run(" / ")
        + complex_field("AUTHOR", run("Fixture Author"))
        + "</w:p></w:hdr>"
    )


def build_footer() -> str:
    return (
        "<w:ftr "
        f'xmlns:w="{W}" xmlns:r="{R}">'
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/></w:pPr>'
        + run("Footer field: ")
        + complex_field("MERGEFIELD Region", run("North"))
        + run(" - Page ")
        + page_field()
        + run(" of ")
        + total_pages_field()
        + "</w:p></w:ftr>"
    )


def build_body() -> str:
    return (
        "<w:p>"
        + run("Body merge: ")
        + complex_field("MERGEFIELD Customer", run("Acme Corp"))
        + run(" / ")
        + simple_field("USERNAME", run("Fixture User"))
        + "</w:p>"
        "<w:p>"
        + run("Body variables: ")
        + complex_field("DOCVARIABLE Region", run("North"))
        + run(" / ")
        + complex_field("EMBED Package", run("Embedded result"))
        + run(" / ")
        + complex_field("CONTROL Button", run("Control result"))
        + "</w:p>"
        "<w:p>"
        + run("Body text fields: ")
        + simple_field('QUOTE "Quoted result"', run("Quoted result"))
        + run(" / ")
        + complex_field('IF 1 "Yes" "No"', run("Yes"))
        + "</w:p>"
        "<w:p>"
        + run("Body form field: ")
        + complex_field("FORMTEXT", run("Form value"))
        + "</w:p>"
        "<w:p>"
        "<w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page field: ")
        + complex_field("TITLE", run("Fixture Report"))
        + run(" / ")
        + simple_field("FILENAME", run("stored-result-fields.docx"))
        + "</w:p>"
        "<w:p>"
        + run("Second page number: ")
        + complex_field("PAGE", run("2"))
        + run(" of ")
        + simple_field("NUMPAGES", run("2"))
        + "</w:p>"
    )


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId2"/>'
        '<w:footerReference w:type="default" r:id="rId3"/>'
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
    content_types = (
        XML + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/docProps/core.xml" '
        'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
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
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
    )
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "docProps/core.xml": CORE,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
        "word/header1.xml": build_header(),
        "word/footer1.xml": build_footer(),
    }
    path = HERE / "stored-result-fields.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            data = parts[name]
            raw = data.encode("utf-8") if isinstance(data, str) else data
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, raw)
    print(f"stored-result-fields.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
