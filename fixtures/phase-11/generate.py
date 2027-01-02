"""Generate the Phase 11 legacy .doc fixtures in this folder.

The OOXML inputs are written with the Python standard library only. The local
LibreOffice 26.8.3.1 installation then exports them through its MS Word 97
filter to the committed `.doc` files. Fixed package timestamps, ids and text
make the inputs deterministic; rerunning on the same LibreOffice writes the
same `.doc` bytes. Run from the repository root:

    python fixtures/phase-11/generate.py
"""

from __future__ import annotations

import base64
import shutil
import struct
import subprocess
import tempfile
import zipfile
import zlib
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WD_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NUM_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
)
FIXED_TIME = (2026, 12, 20, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")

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

NUMBERING = (
    XML + f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
    '<w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/>'
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
    "</w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    "</w:numbering>"
)


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    raise SystemExit("LibreOffice (soffice) is not installed or not on PATH")


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def styled_run(text: str, rpr: str) -> str:
    return (
        f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
    )


LIST_NUMBERING = (
    XML + f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
    '<w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/>'
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>'
    "</w:lvl></w:abstractNum>"
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="2"/><w:numFmt w:val="decimal"/>'
    '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>'
    "</w:lvl></w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    "</w:numbering>"
)


def level_xml(
    ilvl: int,
    start: int,
    fmt: str,
    text: str,
    left: int,
    hanging: int,
    *,
    suffix: str = "tab",
    legal: bool = False,
) -> str:
    legal_xml = "<w:isLgl/>" if legal else ""
    suffix_xml = "" if suffix == "tab" else f'<w:suff w:val="{suffix}"/>'
    return (
        f'<w:lvl w:ilvl="{ilvl}"><w:start w:val="{start}"/>'
        f'<w:numFmt w:val="{fmt}"/>{legal_xml}{suffix_xml}'
        f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="{left}" w:hanging="{hanging}"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>'
        "</w:lvl>"
    )


LIST_LEVELS_NUMBERING = (
    XML + f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
    + level_xml(0, 1, "decimal", "%1.", 720, 360)
    + level_xml(1, 1, "lowerLetter", "%1.%2.", 1440, 720)
    + level_xml(2, 1, "lowerRoman", "%1.%2.%3.", 2160, 1080)
    + "</w:abstractNum>"
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>'
    + level_xml(0, 4, "upperRoman", "%1.", 720, 360)
    + level_xml(1, 1, "upperLetter", "%2)", 1080, 720)
    + "</w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    "</w:numbering>"
)


def list_levels_body() -> str:
    def item(text: str, num_id: int, ilvl: int) -> str:
        return (
            "<w:p><w:pPr><w:numPr>"
            f'<w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/>'
            "</w:numPr></w:pPr>" + run(text) + "</w:p>"
        )

    return (
        "<w:p>"
        + run("Before multilevel lists.")
        + "</w:p>"
        + "".join(
            [
                item("Top one", 1, 0),
                item("Sub one", 1, 1),
                item("Subsub one", 1, 2),
                item("Sub two", 1, 1),
                item("Top two", 1, 0),
                item("Sub three", 1, 1),
            ]
        )
        + "<w:p>"
        + run("Between the lists.")
        + "</w:p>"
        + "".join(
            [
                item("Roman four", 2, 0),
                item("Roman five", 2, 0),
                item("Sub letter A", 2, 1),
            ]
        )
        + "<w:p>"
        + run("After the lists.")
        + "</w:p>"
    )


LIST_LABELS_NUMBERING = (
    XML + f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
    + level_xml(0, 1, "lowerLetter", "%1.", 720, 360, suffix="space")
    + level_xml(1, 1, "lowerLetter", "%1.%2", 1440, 720, suffix="nothing")
    + "</w:abstractNum>"
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>'
    + level_xml(0, 1, "lowerLetter", "%1.", 720, 360)
    + level_xml(1, 1, "lowerLetter", "%1.%2.", 1440, 720, legal=True)
    + "</w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    "</w:numbering>"
)


def list_labels_body() -> str:
    def item(text: str, num_id: int, ilvl: int) -> str:
        return (
            "<w:p><w:pPr><w:numPr>"
            f'<w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/>'
            "</w:numPr></w:pPr>" + run(text) + "</w:p>"
        )

    space_wrap = (
        "Space suffix wraps onto following lines with words that fill the "
        "measure so the second line starts at the stored list text indent."
    )
    nothing_wrap = (
        "Nothing suffix wraps onto following lines with words that fill the "
        "measure so the second line starts at the stored list text indent."
    )
    return (
        "<w:p>"
        + run("Before label lists.")
        + "</w:p>"
        + item("Space suffix item", 1, 0)
        + item(space_wrap, 1, 0)
        + item("Nothing suffix item", 1, 1)
        + item(nothing_wrap, 1, 1)
        + "<w:p>"
        + run("Between label lists.")
        + "</w:p>"
        + item("Letter outer root", 2, 0)
        + item("Legal nested one", 2, 1)
        + item("Legal nested two", 2, 1)
        + item("Letter outer second", 2, 0)
        + item("Legal nested under second", 2, 1)
        + "<w:p>"
        + run("After label lists.")
        + "</w:p>"
    )


def page_field() -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def total_pages_field() -> str:
    return '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>3</w:t></w:r></w:fldSimple>'


def para_runs(runs: str, props: str = "") -> str:
    ppr = f"<w:pPr>{props}</w:pPr>" if props else ""
    return f"<w:p>{ppr}{runs}</w:p>"


def word_part(root: str, content: str, extra_namespaces: str = "") -> str:
    return (
        XML
        + f'<w:{root} xmlns:w="{W}" xmlns:r="{R}"{extra_namespaces}>{content}</w:{root}>'
    )


def header_footer_package(
    body: str,
    *,
    reference_order: list[tuple[str, str, str]],
    title_page: bool = False,
    even_and_odd: bool = False,
    header_distance: int = 567,
    footer_distance: int = 850,
    extra_document_namespaces: str = "",
    extra_parts: dict[str, str] | None = None,
    extra_content_defaults: str = "",
    with_numbering: bool = False,
    numbering_xml: str | None = None,
) -> dict[str, str]:
    part_map: dict[str, str] = {}
    rels: list[str] = []
    refs: list[str] = []
    overrides: list[str] = []
    next_id = 3
    kind_counts = {"header": 0, "footer": 0}
    for kind, variant, content in reference_order:
        kind_counts[kind] += 1
        filename = f"{kind}{kind_counts[kind]}.xml"
        root = "hdr" if kind == "header" else "ftr"
        part_map[f"word/{filename}"] = word_part(
            root, content, extra_document_namespaces
        )
        rel_id = f"rId{next_id}"
        next_id += 1
        rels.append(
            f'<Relationship Id="{rel_id}" Type="{WD_REL}/{kind}" Target="{filename}"/>'
        )
        refs.append(f'<w:{kind}Reference w:type="{variant}" r:id="{rel_id}"/>')
        overrides.append(
            f'<Override PartName="/word/{filename}" '
            f'ContentType="application/vnd.openxmlformats-officedocument.'
            f'wordprocessingml.{"header" if kind == "header" else "footer"}+xml"/>'
        )
    if extra_parts:
        part_map.update(extra_parts)
    return build_package(
        body,
        extra_parts=part_map,
        extra_content_types="".join(overrides),
        extra_document_rels="".join(rels),
        section_references="".join(refs),
        title_page=title_page,
        with_settings=even_and_odd,
        header_distance=header_distance,
        footer_distance=footer_distance,
        extra_content_defaults=extra_content_defaults,
        with_numbering=with_numbering,
        numbering_xml=numbering_xml,
    )


def build_package(
    body: str,
    *,
    with_numbering: bool = False,
    numbering_xml: str | None = None,
    extra_parts: dict[str, str] | None = None,
    extra_content_types: str = "",
    extra_document_rels: str = "",
    section_references: str = "",
    title_page: bool = False,
    with_settings: bool = False,
    header_distance: int = 720,
    footer_distance: int = 720,
    page_width: int = 12240,
    page_height: int = 15840,
    margin_top: int = 1440,
    margin_right: int = 1440,
    margin_bottom: int = 1440,
    margin_left: int = 1800,
    extra_content_defaults: str = "",
    extra_document_namespaces: str = "",
) -> dict[str, object]:
    content_types = (
        XML + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + extra_content_defaults
        + '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        + (
            '<Override PartName="/word/numbering.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
            if with_numbering
            else ""
        )
        + extra_content_types
        + (
            '<Override PartName="/word/settings.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
            if with_settings
            else ""
        )
        + "</Types>"
    )
    package_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        + (
            f'<Relationship Id="rId2" Type="{NUM_REL}" Target="numbering.xml"/>'
            if with_numbering
            else ""
        )
        + extra_document_rels
        + (
            f'<Relationship Id="rId2" Type="{WD_REL}/settings" Target="settings.xml"/>'
            if with_settings
            else ""
        )
        + "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}"{extra_document_namespaces}><w:body>{body}'
        f"<w:sectPr>{section_references}"
        f'<w:pgSz w:w="{page_width}" w:h="{page_height}"/>'
        f'<w:pgMar w:top="{margin_top}" w:right="{margin_right}" '
        f'w:bottom="{margin_bottom}" w:left="{margin_left}" '
        f'w:header="{header_distance}" w:footer="{footer_distance}" w:gutter="0"/>'
        + ("<w:titlePg/>" if title_page else "")
        + "</w:sectPr>"
        "</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    if with_numbering:
        parts["word/numbering.xml"] = numbering_xml or NUMBERING
    if with_settings:
        parts["word/settings.xml"] = (
            XML + f'<w:settings xmlns:w="{W}"><w:evenAndOddHeaders/></w:settings>'
        )
    if extra_parts:
        parts.update(extra_parts)
    return parts


def write_docx(path: Path, parts: dict[str, object]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            value = parts[name]
            data = value if isinstance(value, bytes) else str(value).encode("utf-8")
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, data)


def basic_body() -> str:
    filler = " ".join(f"Legacy{index}" for index in range(1, 521))
    return (
        "<w:p>"
        + run(
            "Legacy paragraph one carries ordinary text in the stored default font and wraps "
            "across more than one line of the stored page width."
        )
        + "</w:p>"
        + '<w:p><w:pPr><w:spacing w:before="120" w:after="200"/><w:jc w:val="center"/></w:pPr>'
        + styled_run(
            "Centred bold fourteen point ",
            '<w:b/><w:sz w:val="28"/><w:szCs w:val="28"/>',
        )
        + styled_run("italic underlined", '<w:i/><w:u w:val="single"/>')
        + run(" ")
        + styled_run("struck", "<w:strike/>")
        + "</w:p>"
        + '<w:p><w:pPr><w:spacing w:before="240" w:after="120"/>'
        '<w:ind w:left="720" w:right="360" w:hanging="360"/><w:jc w:val="right"/></w:pPr>'
        + run(
            "Right aligned hanging paragraph with stored spacing and indents that wraps "
            "across more than one line."
        )
        + "</w:p>"
        + '<w:p><w:pPr><w:spacing w:before="0" w:after="120" w:line="360" w:lineRule="auto"/>'
        '<w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr>'
        + run(
            "Justified legacy paragraph with a first line indent and one and a half line spacing "
            "keeps the reference line breaks while the stored engine fields text across the full "
            "measure of the page for every wrapped line in this block."
        )
        + "</w:p>"
        + '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr>'
        + run("Exact eighteen point line spacing in a legacy paragraph.")
        + "</w:p>"
        + "<w:p>"
        + run("This paragraph ends with an explicit stored page break.")
        + '<w:r><w:br w:type="page"/></w:r>'
        + "</w:p>"
        + "<w:p>"
        + run("Explicit page break placed this paragraph on page two.")
        + "</w:p>"
        + "<w:p>"
        + run(filler)
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Page break before starts this paragraph on a new page.")
        + "</w:p>"
    )


def unsupported_body() -> str:
    cell = lambda text: f"<w:tc><w:p>{run(text)}</w:p></w:tc>"
    table = (
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
        f"<w:tr>{cell('Cell A1')}{cell('Cell B1')}</w:tr>"
        f"<w:tr>{cell('Cell A2')}{cell('Cell B2')}</w:tr>"
        "</w:tbl>"
    )
    items = ["First bullet", "Second bullet", "Third bullet"]
    list_xml = "".join(
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
        + run(item)
        + "</w:p>"
        for item in items
    )
    return (
        "<w:p>"
        + run("Before the legacy table.")
        + "</w:p>"
        + table
        + "<w:p>"
        + run("Between the legacy table and list.")
        + "</w:p>"
        + list_xml
        + "<w:p>"
        + run("After the legacy list.")
        + "</w:p>"
    )


def table_body() -> str:
    def cell(inner: str) -> str:
        return f"<w:tc>{inner}</w:tc>"

    def para(text: str) -> str:
        return f"<w:p>{run(text)}</w:p>"

    table = (
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="5400"/></w:tblGrid>'
        "<w:tr>"
        + cell(para("Cell A1 wraps across several words in its narrower column."))
        + cell(
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            + run("Cell B1 is centred in the wider column.")
            + "</w:p>"
        )
        + "</w:tr>"
        + "<w:tr>"
        + cell(
            "<w:p>"
            + run("Cell A2 ")
            + styled_run("bold", "<w:b/>")
            + run(" ")
            + styled_run("italic", "<w:i/>")
            + "</w:p>"
        )
        + cell(
            para(
                "Cell B2 wraps onto a second line because its column stores more text than fits on one line."
            )
        )
        + "</w:tr>"
        "</w:tbl>"
    )
    return (
        "<w:p>"
        + run("Before the legacy table.")
        + "</w:p>"
        + table
        + "<w:p>"
        + run("After the legacy table.")
        + "</w:p>"
    )


def list_text_formats_package() -> dict[str, object]:
    abstracts: list[str] = []
    nums: list[str] = []
    body_parts: list[str] = []

    def add_heading(text: str) -> None:
        body_parts.append("<w:p>" + run(text) + "</w:p>")

    def add_list(format_name: str, start: int, items: list[str]) -> None:
        num_id = len(abstracts) + 1
        level = level_xml(0, start, format_name, "%1", 720, 360, suffix="space")
        abstracts.append(
            f'<w:abstractNum w:abstractNumId="{num_id}">'
            f'<w:multiLevelType w:val="hybridMultilevel"/>{level}</w:abstractNum>'
        )
        nums.append(
            f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="{num_id}"/></w:num>'
        )
        for text in items:
            body_parts.append(
                '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/>'
                f'<w:numId w:val="{num_id}"/></w:numPr></w:pPr>' + run(text) + "</w:p>"
            )

    add_heading("Ordinal list markers")
    add_list(
        "ordinal",
        1,
        ["First ordinal item", "Second ordinal item", "Third ordinal item"],
    )
    add_list(
        "ordinal",
        11,
        ["Eleventh ordinal item", "Twelfth ordinal item", "Thirteenth ordinal item"],
    )
    add_list("ordinal", 21, ["Twenty-first ordinal item", "Twenty-second ordinal item"])
    add_list(
        "ordinal",
        101,
        [
            "One hundred first ordinal item with enough words to wrap onto a second line at the stored list text indent."
        ],
    )

    add_heading("Cardinal text list markers")
    add_list("cardinalText", 1, ["One item", "Two item", "Three item"])
    add_list("cardinalText", 21, ["Twenty-one item", "Twenty-two item"])
    add_list("cardinalText", 100, ["One hundred item", "One hundred one item"])
    add_list("cardinalText", 1000, ["One thousand item"])

    add_heading("Ordinal text list markers")
    add_list(
        "ordinalText", 1, ["First word item", "Second word item", "Third word item"]
    )
    add_list(
        "ordinalText",
        11,
        ["Eleventh word item", "Twelfth word item", "Thirteenth word item"],
    )
    add_list(
        "ordinalText",
        20,
        ["Twentieth word item", "Twenty-first word item", "Twenty-second word item"],
    )
    add_list(
        "ordinalText", 100, ["One hundredth word item", "One hundred first word item"]
    )
    add_list("ordinalText", 1000, ["One thousandth word item"])

    numbering = (
        XML
        + f'<w:numbering xmlns:w="{W}">'
        + "".join(abstracts)
        + "".join(nums)
        + "</w:numbering>"
    )
    return build_package(
        "".join(body_parts), with_numbering=True, numbering_xml=numbering
    )


def lists_body() -> str:
    def item(text: str, num_id: int) -> str:
        return (
            '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/>'
            f'<w:numId w:val="{num_id}"/></w:numPr></w:pPr>' + run(text) + "</w:p>"
        )

    return (
        "<w:p>"
        + run("Before the legacy lists.")
        + "</w:p>"
        + "".join(
            item(text, 1) for text in ["First bullet", "Second bullet", "Third bullet"]
        )
        + "<w:p>"
        + run("Between the legacy lists.")
        + "</w:p>"
        + "".join(
            item(text, 2) for text in ["First number", "Second number", "Third number"]
        )
        + "<w:p>"
        + run("After the legacy lists.")
        + "</w:p>"
    )


def header_footer_body() -> str:
    return (
        "<w:p>"
        + run("Before the legacy header and footer page break.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("After the legacy header and footer page break.")
        + "</w:p>"
    )


def header_variants_body() -> str:
    return (
        "<w:p>"
        + run("First page with the first-page legacy header and footer.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Even page with the even-page legacy header and footer.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Third page with the default legacy header and footer.")
        + "</w:p>"
    )


def sections_package() -> dict[str, str]:
    parts_map: dict[str, str] = {}
    rels: list[str] = []
    overrides: list[str] = []
    counts = {"header": 0, "footer": 0}
    entries = [
        (
            "header",
            "rId3",
            para_runs(
                styled_run("Legacy section one header", "<w:b/>"),
                '<w:jc w:val="center"/>',
            ),
        ),
        (
            "footer",
            "rId4",
            para_runs(
                run("Section one footer - Page ")
                + page_field()
                + run(" of ")
                + total_pages_field(),
                '<w:jc w:val="right"/>',
            ),
        ),
        (
            "header",
            "rId5",
            para_runs(
                run("Legacy section two default header"),
                '<w:jc w:val="center"/>',
            ),
        ),
        (
            "footer",
            "rId6",
            para_runs(
                run("Section two default footer - Page ")
                + page_field()
                + run(" of ")
                + total_pages_field(),
                '<w:jc w:val="right"/>',
            ),
        ),
        (
            "header",
            "rId7",
            para_runs(
                styled_run("Legacy section two first header", "<w:i/>"),
                '<w:jc w:val="right"/>',
            ),
        ),
        (
            "footer",
            "rId8",
            para_runs(
                run("Section two first footer - Page ")
                + page_field()
                + run(" of ")
                + total_pages_field(),
                '<w:jc w:val="center"/>',
            ),
        ),
    ]
    for kind, rel_id, content in entries:
        counts[kind] += 1
        filename = f"{kind}{counts[kind]}.xml"
        root = "hdr" if kind == "header" else "ftr"
        parts_map[f"word/{filename}"] = word_part(root, content)
        rels.append(
            f'<Relationship Id="{rel_id}" Type="{WD_REL}/{kind}" Target="{filename}"/>'
        )
        overrides.append(
            f'<Override PartName="/word/{filename}" '
            f'ContentType="application/vnd.openxmlformats-officedocument.'
            f'wordprocessingml.{"header" if kind == "header" else "footer"}+xml"/>'
        )

    def sect_pr(
        references: str,
        width: int,
        height: int,
        top: int,
        right: int,
        bottom: int,
        left: int,
        header: int,
        footer: int,
        *,
        title_page: bool = False,
    ) -> str:
        return (
            "<w:sectPr>"
            + references
            + '<w:type w:val="nextPage"/>'
            + f'<w:pgSz w:w="{width}" w:h="{height}"/>'
            + f'<w:pgMar w:top="{top}" w:right="{right}" w:bottom="{bottom}" '
            + f'w:left="{left}" w:header="{header}" w:footer="{footer}" w:gutter="0"/>'
            + ("<w:titlePg/>" if title_page else "")
            + "</w:sectPr>"
        )

    section_one = sect_pr(
        '<w:headerReference w:type="default" r:id="rId3"/>'
        '<w:footerReference w:type="default" r:id="rId4"/>',
        11906,
        16838,
        1440,
        1440,
        1440,
        1800,
        567,
        850,
    )
    section_two = sect_pr(
        '<w:headerReference w:type="default" r:id="rId5"/>'
        '<w:headerReference w:type="first" r:id="rId7"/>'
        '<w:footerReference w:type="default" r:id="rId6"/>'
        '<w:footerReference w:type="first" r:id="rId8"/>',
        16838,
        11906,
        1080,
        1440,
        1080,
        1800,
        720,
        1000,
        title_page=True,
    )
    body = (
        "<w:p><w:pPr>"
        + section_one
        + "</w:pPr>"
        + run("Legacy section one page.")
        + "</w:p>"
        + "<w:p>"
        + run("Legacy section two page one.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/>"
        + section_two
        + "</w:pPr>"
        + run("Legacy section two page two.")
        + "</w:p>"
        + "<w:p>"
        + run("Legacy section three page.")
        + "</w:p>"
    )
    return build_package(
        body,
        extra_parts=parts_map,
        extra_content_types="".join(overrides),
        extra_document_rels="".join(rels),
        page_width=11906,
        page_height=16838,
        margin_top=1440,
        margin_right=1440,
        margin_bottom=1440,
        margin_left=1800,
        header_distance=900,
        footer_distance=800,
    )


def page_number_restarts_package() -> dict[str, object]:
    parts_map = {
        "word/header1.xml": word_part(
            "hdr",
            para_runs(run("Odd restart header"), '<w:jc w:val="center"/>'),
        ),
        "word/header2.xml": word_part(
            "hdr",
            para_runs(run("Even restart header"), '<w:jc w:val="right"/>'),
        ),
        "word/footer1.xml": word_part(
            "ftr",
            para_runs(
                run("Restart footer - Page ") + page_field(),
                '<w:jc w:val="center"/>',
            ),
        ),
        "word/footer2.xml": word_part(
            "ftr",
            para_runs(
                run("Even restart footer - Page ") + page_field(),
                '<w:jc w:val="center"/>',
            ),
        ),
    }
    rels = (
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/header" Target="header2.xml"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        f'<Relationship Id="rId6" Type="{WD_REL}/footer" Target="footer2.xml"/>'
    )
    overrides = "".join(
        f'<Override PartName="/word/{name}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.'
        f'wordprocessingml.{kind}+xml"/>'
        for name, kind in [
            ("header1", "header"),
            ("header2", "header"),
            ("footer1", "footer"),
            ("footer2", "footer"),
        ]
    )

    def sect_pr(restart: int | None = None) -> str:
        references = (
            '<w:headerReference w:type="default" r:id="rId3"/>'
            '<w:headerReference w:type="even" r:id="rId4"/>'
            '<w:footerReference w:type="default" r:id="rId5"/>'
            '<w:footerReference w:type="even" r:id="rId6"/>'
        )
        return (
            "<w:sectPr>"
            + references
            + '<w:type w:val="nextPage"/>'
            + '<w:pgSz w:w="12240" w:h="15840"/>'
            + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
            + 'w:left="1800" w:header="567" w:footer="850" w:gutter="0"/>'
            + (f'<w:pgNumType w:start="{restart}"/>' if restart is not None else "")
            + "</w:sectPr>"
        )

    body = (
        "<w:p><w:pPr>"
        + sect_pr()
        + "</w:pPr>"
        + run("Restart section one page.")
        + "</w:p>"
        + "<w:p>"
        + run("Restart section two page one.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/>"
        + sect_pr(5)
        + "</w:pPr>"
        + run("Restart section two page two.")
        + "</w:p>"
        + "<w:p>"
        + run("Restart section three page.")
        + "</w:p>"
    )
    parts = build_package(
        body,
        extra_parts=parts_map,
        extra_content_types=overrides,
        extra_document_rels=rels,
        with_settings=True,
    )
    document = str(parts["word/document.xml"])
    start = document.rfind("<w:sectPr>")
    end = document.find("</w:sectPr>", start) + len("</w:sectPr>")
    parts["word/document.xml"] = document[:start] + sect_pr() + document[end:]
    return parts


def page_number_formats_package() -> dict[str, object]:
    parts_map = {
        "word/footer1.xml": word_part(
            "ftr",
            para_runs(
                run("Formatted footer - Page ")
                + page_field()
                + run(" of ")
                + total_pages_field(),
                '<w:jc w:val="center"/>',
            ),
        ),
    }
    rels = f'<Relationship Id="rId3" Type="{WD_REL}/footer" Target="footer1.xml"/>'
    overrides = (
        '<Override PartName="/word/footer1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.footer+xml"/>'
    )

    def sect_pr(format_name: str) -> str:
        return (
            "<w:sectPr>"
            '<w:footerReference w:type="default" r:id="rId3"/>'
            '<w:type w:val="nextPage"/>'
            '<w:pgSz w:w="12240" w:h="15840"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
            'w:left="1800" w:header="567" w:footer="850" w:gutter="0"/>'
            f'<w:pgNumType w:fmt="{format_name}"/>'
            "</w:sectPr>"
        )

    sections = [
        ("decimal", "Decimal page."),
        ("upperRoman", "Upper Roman page."),
        ("lowerRoman", "Lower Roman page."),
        ("upperLetter", "Upper Letter page."),
        ("lowerLetter", "Lower Letter page."),
    ]
    body = ""
    for index, (format_name, text) in enumerate(sections):
        if index < len(sections) - 1:
            body += f"<w:p><w:pPr>{sect_pr(format_name)}</w:pPr>{run(text)}</w:p>"
        else:
            body += "<w:p>" + run(text) + "</w:p>"
    parts = build_package(
        body,
        extra_parts=parts_map,
        extra_content_types=overrides,
        extra_document_rels=rels,
    )
    document = str(parts["word/document.xml"])
    start = document.rfind("<w:sectPr>")
    end = document.find("</w:sectPr>", start) + len("</w:sectPr>")
    parts["word/document.xml"] = (
        document[:start] + sect_pr(sections[-1][0]) + document[end:]
    )
    return parts


def png_chunk(kind: bytes, data: bytes) -> bytes:
    body = kind + data
    return (
        struct.pack(">I", len(data))
        + body
        + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)
    )


def make_png(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    rows = b"".join(b"\x00" + bytes(rgb) * width for _ in range(height))
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", header)
        + png_chunk(b"IDAT", zlib.compress(rows, 9))
        + png_chunk(b"IEND", b"")
    )


PICTURE_JPEG = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//2wBDAQ4ODhMREyYVFSZPNS01T09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT0//wAARCAAQACADASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAP/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFgEBAQEAAAAAAAAAAAAAAAAAAAUG/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8AkAns8AA//9k="
)


def picture_xml(
    rel_id: str,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
    *,
    crop: tuple[int, int, int, int] | None = None,
    rotation: int = 0,
) -> str:
    crop_xml = ""
    if crop:
        left, right, top, bottom = crop
        crop_xml = f'<a:srcRect l="{left}" r="{right}" t="{top}" b="{bottom}"/>'
    rotation_xml = f' rot="{rotation * 60000}"' if rotation else ""
    return (
        "<w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:docPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        "<pic:nvPicPr>"
        f'<pic:cNvPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<pic:cNvPicPr/>"
        "</pic:nvPicPr>"
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        "<pic:spPr>"
        f'<a:xfrm{rotation_xml}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:inline>"
        "</w:drawing></w:r>"
    )


def pictures_body() -> str:
    red = picture_xml("rId2", 1, "Picture 1", "Red rectangle", 1371600, 685800)
    blue = picture_xml("rId3", 2, "Picture 2", "Blue rectangle", 457200, 228600)
    photo = picture_xml("rId4", 3, "Picture 3", "Green rectangle", 914400, 457200)
    return (
        "<w:p>"
        + run("Legacy figures follow.")
        + "</w:p>"
        + "<w:p>"
        + red
        + "</w:p>"
        + "<w:p>"
        + run("Left ")
        + blue
        + run(" right of the picture.")
        + "</w:p>"
        + "<w:p>"
        + run("Photo ")
        + photo
        + run(" after the photo.")
        + "</w:p>"
        + "<w:p>"
        + run("After the pictures.")
        + "</w:p>"
    )


def inline_picture_cropping_body() -> str:
    horizontal = picture_xml(
        "rId2",
        1,
        "Picture 1",
        "Horizontal crop",
        1371600,
        685800,
        crop=(25000, 25000, 0, 0),
    )
    vertical = picture_xml(
        "rId3",
        2,
        "Picture 2",
        "Vertical crop",
        1371600,
        685800,
        crop=(0, 0, 25000, 25000),
    )
    combined = picture_xml(
        "rId4",
        3,
        "Picture 3",
        "Combined crop",
        914400,
        457200,
        crop=(25000, 25000, 25000, 25000),
    )
    return (
        "<w:p>"
        + run("Before cropped pictures.")
        + "</w:p>"
        + "<w:p>"
        + run("Horizontal crop: ")
        + horizontal
        + run(" after horizontal crop.")
        + "</w:p>"
        + "<w:p>"
        + run("Vertical crop: ")
        + vertical
        + run(" after vertical crop.")
        + "</w:p>"
        + "<w:p>"
        + run("Combined crop: ")
        + combined
        + run(" after combined crop.")
        + "</w:p>"
        + "<w:p>"
        + run("After cropped pictures.")
        + "</w:p>"
    )


def inline_picture_cropping_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/red.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/blue.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/photo.jpg"/>'
    )
    return build_package(
        inline_picture_cropping_body(),
        extra_parts={
            "word/media/red.png": make_png(60, 30, (220, 40, 40)),
            "word/media/blue.png": make_png(60, 30, (40, 80, 220)),
            "word/media/photo.jpg": PICTURE_JPEG,
        },
        extra_document_rels=rels,
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
        extra_document_namespaces=(f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"'),
    )


def inline_picture_rotation_body() -> str:
    ninety = picture_xml(
        "rId2",
        1,
        "Picture 1",
        "Ninety degree inline picture",
        1371600,
        685800,
        rotation=90,
    )
    one_eighty = picture_xml(
        "rId3",
        2,
        "Picture 2",
        "One eighty degree inline picture",
        1371600,
        685800,
        rotation=180,
    )
    forty_five = picture_xml(
        "rId4",
        3,
        "Picture 3",
        "Forty five degree inline picture",
        1371600,
        685800,
        rotation=45,
    )
    two_seventy = picture_xml(
        "rId5",
        4,
        "Picture 4",
        "Two seventy degree inline picture",
        1371600,
        685800,
        rotation=270,
    )
    return (
        "<w:p>"
        + run("Before inline rotated pictures.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 90: ")
        + ninety
        + run(" after 90.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 180: ")
        + one_eighty
        + run(" after 180.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 45: ")
        + forty_five
        + run(" after 45.")
        + "</w:p>"
        + "<w:p>"
        + two_seventy
        + "</w:p>"
        + "<w:p>"
        + run("After inline rotated pictures.")
        + "</w:p>"
    )


def inline_picture_rotation_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/pic90.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/pic180.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/pic45.png"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/image" Target="media/pic270.png"/>'
    )
    return build_package(
        inline_picture_rotation_body(),
        extra_parts={
            "word/media/pic90.png": make_png(60, 30, (220, 40, 40)),
            "word/media/pic180.png": make_png(60, 30, (40, 160, 80)),
            "word/media/pic45.png": make_png(60, 30, (40, 80, 220)),
            "word/media/pic270.png": make_png(60, 30, (210, 120, 40)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
    )


def inline_picture_crop_rotation_body() -> str:
    ninety = picture_xml(
        "rId2",
        1,
        "Picture 1",
        "Ninety degree horizontal crop",
        1371600,
        685800,
        crop=(25000, 25000, 0, 0),
        rotation=90,
    )
    forty_five = picture_xml(
        "rId3",
        2,
        "Picture 2",
        "Forty five degree all side crop",
        1371600,
        685800,
        crop=(25000, 25000, 25000, 25000),
        rotation=45,
    )
    one_eighty = picture_xml(
        "rId4",
        3,
        "Picture 3",
        "One eighty degree vertical crop",
        1371600,
        685800,
        crop=(0, 0, 25000, 25000),
        rotation=180,
    )
    two_seventy = picture_xml(
        "rId5",
        4,
        "Picture 4",
        "Two seventy degree top crop",
        1371600,
        685800,
        crop=(0, 0, 25000, 0),
        rotation=270,
    )
    return (
        "<w:p>"
        + run("Before inline cropped rotated pictures.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 90: ")
        + ninety
        + run(" after 90.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 45: ")
        + forty_five
        + run(" after 45.")
        + "</w:p>"
        + "<w:p>"
        + run("Before 180: ")
        + one_eighty
        + run(" after 180.")
        + "</w:p>"
        + "<w:p>"
        + two_seventy
        + "</w:p>"
        + "<w:p>"
        + run("After inline cropped rotated pictures.")
        + "</w:p>"
    )


def inline_picture_crop_rotation_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/pic90.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/pic45.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/pic180.png"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/image" Target="media/pic270.png"/>'
    )
    return build_package(
        inline_picture_crop_rotation_body(),
        extra_parts={
            "word/media/pic90.png": make_png(60, 30, (220, 40, 40)),
            "word/media/pic45.png": make_png(60, 30, (40, 80, 220)),
            "word/media/pic180.png": make_png(60, 30, (40, 160, 80)),
            "word/media/pic270.png": make_png(60, 30, (210, 120, 40)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
    )


def pictures_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/red.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/blue.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/photo.jpg"/>'
    )
    return build_package(
        pictures_body(),
        extra_parts={
            "word/media/red.png": make_png(60, 30, (220, 40, 40)),
            "word/media/blue.png": make_png(16, 8, (40, 80, 220)),
            "word/media/photo.jpg": PICTURE_JPEG,
        },
        extra_document_rels=rels,
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
        extra_document_namespaces=(f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"'),
    )


def anchored_picture(
    rel_id: str,
    *,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
    behind_doc: bool,
    position_h: str,
    position_v: str,
    wrap: str = "none",
    dist_t: int = 0,
    dist_b: int = 0,
    dist_l: int = 0,
    dist_r: int = 0,
    crop: tuple[int, int, int, int] | None = None,
    rotation: int = 0,
) -> str:
    crop_xml = ""
    if crop:
        left, right, top, bottom = crop
        crop_xml = f'<a:srcRect l="{left}" r="{right}" t="{top}" b="{bottom}"/>'
    rotation_xml = f' rot="{rotation * 60000}"' if rotation else ""
    if wrap == "none":
        wrap_xml = "<wp:wrapNone/>"
    elif wrap == "top-bottom":
        wrap_xml = "<wp:wrapTopAndBottom/>"
    elif wrap == "square":
        wrap_xml = '<wp:wrapSquare wrapText="bothSides"/>'
    elif wrap in ("tight", "through"):
        tag = "wrapTight" if wrap == "tight" else "wrapThrough"
        wrap_xml = (
            f'<wp:{tag} wrapText="bothSides"><wp:wrapPolygon edited="0">'
            '<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/>'
            '<wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/>'
            f'<wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:{tag}>'
        )
    else:
        raise ValueError(f"unsupported anchored picture wrap: {wrap}")
    return (
        "<w:r><w:drawing>"
        f'<wp:anchor distT="{dist_t}" distB="{dist_b}" distL="{dist_l}" distR="{dist_r}" simplePos="0" '
        f'relativeHeight="{pic_id}" behindDoc="{"1" if behind_doc else "0"}" '
        'locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f"{position_h}{position_v}"
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        + wrap_xml
        + f'<wp:docPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        "<pic:nvPicPr>"
        f'<pic:cNvPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<pic:cNvPicPr/>"
        "</pic:nvPicPr>"
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/>{crop_xml}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        "<pic:spPr>"
        f'<a:xfrm{rotation_xml}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing></w:r>"
    )


def anchored_pictures_body() -> str:
    behind = anchored_picture(
        "rId2",
        pic_id=1,
        name="Picture 1",
        description="Background logo",
        cx=2286000,
        cy=1143000,
        behind_doc=True,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
    )
    front = anchored_picture(
        "rId3",
        pic_id=2,
        name="Picture 2",
        description="Front badge",
        cx=1828800,
        cy=609600,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>',
    )
    return (
        f"<w:p>{behind}{run('Legacy anchored logo sits behind this text.')}</w:p>"
        f"<w:p>{front}{run('A legacy badge overlaps this paragraph text on the right side of the page.')}</w:p>"
        f"<w:p>{run('After the anchored pictures.')}</w:p>"
    )


def anchored_picture_cropping_body() -> str:
    behind = anchored_picture(
        "rId2",
        pic_id=1,
        name="Picture 1",
        description="Behind horizontal crop",
        cx=1371600,
        cy=685800,
        behind_doc=True,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        crop=(25000, 25000, 0, 0),
    )
    front = anchored_picture(
        "rId3",
        pic_id=2,
        name="Picture 2",
        description="Front vertical crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>',
        crop=(0, 0, 25000, 25000),
    )
    square = anchored_picture(
        "rId4",
        pic_id=3,
        name="Picture 3",
        description="Square wrapped combined crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1371600</wp:posOffset></wp:positionV>',
        wrap="square",
        crop=(25000, 25000, 25000, 25000),
    )
    wrapped_text = " ".join(
        f"Word{index} sample text fills the line beside the wrapped cropped image."
        for index in range(1, 14)
    )
    return (
        "<w:p>"
        + behind
        + run("Legacy anchored crop behind this text.")
        + "</w:p>"
        + "<w:p>"
        + front
        + run(
            "A legacy front anchored crop overlaps this paragraph text on the right side of the page."
        )
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + square
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("Following paragraph after wrapped cropped anchor.")
        + "</w:p>"
    )


def anchored_picture_cropping_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/behind.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/front.jpg"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/photo.png"/>'
    )
    return build_package(
        anchored_picture_cropping_body(),
        extra_parts={
            "word/media/behind.png": make_png(60, 30, (90, 140, 210)),
            "word/media/front.jpg": PICTURE_JPEG,
            "word/media/photo.png": make_png(60, 30, (40, 160, 80)),
        },
        extra_document_rels=rels,
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def anchored_picture_rotation_body() -> str:
    behind = anchored_picture(
        "rId2",
        pic_id=1,
        name="Picture 1",
        description="Behind 90 degree rotation",
        cx=1371600,
        cy=685800,
        behind_doc=True,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        rotation=90,
    )
    front = anchored_picture(
        "rId3",
        pic_id=2,
        name="Picture 2",
        description="Front 180 degree rotation",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>',
        rotation=180,
    )
    angled = anchored_picture(
        "rId4",
        pic_id=3,
        name="Picture 3",
        description="Front 45 degree rotation",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>3175000</wp:posOffset></wp:positionV>',
        rotation=45,
    )
    return (
        "<w:p>"
        + behind
        + run("Legacy anchored rotation behind this text.")
        + "</w:p>"
        + "<w:p>"
        + front
        + run(
            "A legacy front anchored rotation overlaps this paragraph text on the right side of the page."
        )
        + "</w:p>"
        + "<w:p>"
        + angled
        + run("An angled rotated anchored picture follows.")
        + "</w:p>"
        + "<w:p>"
        + run("After rotated anchored pictures.")
        + "</w:p>"
    )


def anchored_picture_rotation_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/behind.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/front.jpg"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/angled.png"/>'
    )
    return build_package(
        anchored_picture_rotation_body(),
        extra_parts={
            "word/media/behind.png": make_png(60, 30, (90, 140, 210)),
            "word/media/front.jpg": PICTURE_JPEG,
            "word/media/angled.png": make_png(60, 30, (40, 160, 80)),
        },
        extra_document_rels=rels,
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def anchored_picture_wrapped_rotation_body() -> str:
    wrapped_text = " ".join(
        f"Word{index} sample text fills the line beside the wrapped rotated picture."
        for index in range(1, 22)
    )
    left = (
        '<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>'
    )
    right = (
        '<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>'
    )

    def picture(
        rel_id: str,
        pic_id: int,
        name: str,
        position_h: str,
        rotation: int,
        wrap: str,
        top_pt: int,
    ) -> str:
        return anchored_picture(
            rel_id,
            pic_id=pic_id,
            name=name,
            description=name,
            cx=1371600,
            cy=685800,
            behind_doc=False,
            position_h=position_h,
            position_v=(
                '<wp:positionV relativeFrom="page">'
                f"<wp:posOffset>{top_pt * 12700}</wp:posOffset></wp:positionV>"
            ),
            wrap=wrap,
            rotation=rotation,
        )

    return (
        "<w:p>"
        + picture("rId2", 1, "Square 90", left, 90, "square", 108)
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("After rounded 90 square wrap.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + picture("rId3", 2, "Square 45", right, 45, "square", 162)
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("After angled square wrap.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + picture("rId4", 3, "Top bottom 90", left, 90, "top-bottom", 162)
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("After rotated top and bottom wrap.")
        + "</w:p>"
    )


def anchored_picture_wrapped_rotation_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/square90.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/square45.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/top90.png"/>'
    )
    return build_package(
        anchored_picture_wrapped_rotation_body(),
        extra_parts={
            "word/media/square90.png": make_png(60, 30, (90, 140, 210)),
            "word/media/square45.png": make_png(60, 30, (40, 160, 80)),
            "word/media/top90.png": make_png(60, 30, (210, 120, 40)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def anchored_picture_crop_rotation_body() -> str:
    wrapped_text = " ".join(
        f"Word{index} sample text fills the line beside the wrapped cropped rotated picture."
        for index in range(1, 17)
    )
    left = (
        '<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>'
    )
    right = (
        '<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>'
    )
    behind = anchored_picture(
        "rId2",
        pic_id=1,
        name="Picture 1",
        description="Behind 90 degree horizontal crop",
        cx=1371600,
        cy=685800,
        behind_doc=True,
        position_h=left,
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        rotation=90,
        crop=(25000, 25000, 0, 0),
    )
    front = anchored_picture(
        "rId3",
        pic_id=2,
        name="Picture 2",
        description="Front 45 degree all side crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h=right,
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>2057400</wp:posOffset></wp:positionV>',
        rotation=45,
        crop=(25000, 25000, 25000, 25000),
    )
    wrapped = anchored_picture(
        "rId4",
        pic_id=3,
        name="Picture 3",
        description="Square wrapped 90 degree left crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h=left,
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1371600</wp:posOffset></wp:positionV>',
        wrap="square",
        rotation=90,
        crop=(25000, 0, 0, 0),
    )
    top_bottom = anchored_picture(
        "rId5",
        pic_id=4,
        name="Picture 4",
        description="Top bottom 90 degree all side crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h=left,
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>2057400</wp:posOffset></wp:positionV>',
        wrap="top-bottom",
        rotation=90,
        crop=(25000, 25000, 25000, 25000),
    )
    return (
        "<w:p>"
        + behind
        + run("Legacy cropped rotation behind this text.")
        + "</w:p>"
        + "<w:p>"
        + front
        + run(
            "A legacy front cropped rotation overlaps this paragraph text on the right side of the page."
        )
        + "</w:p>"
        + "<w:p>"
        + run("After cropped rotated pictures.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + wrapped
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("Following paragraph after wrapped cropped rotation.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + top_bottom
        + run(wrapped_text)
        + "</w:p>"
        + "<w:p>"
        + run("Following paragraph after top and bottom cropped rotation.")
        + "</w:p>"
    )


def anchored_picture_crop_rotation_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/behind.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/front.png"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/wrapped.png"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/image" Target="media/topbottom.png"/>'
    )
    return build_package(
        anchored_picture_crop_rotation_body(),
        extra_parts={
            "word/media/behind.png": make_png(60, 30, (90, 140, 210)),
            "word/media/front.png": make_png(60, 30, (40, 160, 80)),
            "word/media/wrapped.png": make_png(60, 30, (210, 120, 40)),
            "word/media/topbottom.png": make_png(60, 30, (170, 80, 170)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def anchored_pictures_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/behind.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/front.jpg"/>'
    )
    return build_package(
        anchored_pictures_body(),
        extra_parts={
            "word/media/behind.png": make_png(100, 50, (90, 140, 210)),
            "word/media/front.jpg": PICTURE_JPEG,
        },
        extra_document_rels=rels,
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def top_bottom_wrap_body() -> str:
    banner = anchored_picture(
        "rId2",
        pic_id=1,
        name="Wrapped banner",
        description="Wrapped banner",
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="top-bottom",
        dist_t=76200,
        dist_b=76200,
    )
    long_text = " ".join(
        f"Word{index} sample text fills the line above and below the wrapped image."
        for index in range(1, 16)
    )
    return (
        f"<w:p>{banner}{run(long_text)}</w:p>"
        f"<w:p>{run('Following paragraph below the wrapped image.')}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{run('Second page starts normally.')}</w:p>"
    )


def top_bottom_wrap_package() -> dict[str, object]:
    rels = f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/banner.png"/>'
    return build_package(
        top_bottom_wrap_body(),
        extra_parts={"word/media/banner.png": make_png(80, 40, (90, 140, 210))},
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def words(prefix: str, count: int) -> str:
    return " ".join(f"{prefix}{index}" for index in range(1, count + 1))


def square_wrap_body() -> str:
    right = anchored_picture(
        "rId2",
        pic_id=1,
        name="Right wrapped picture",
        description="Right wrapped picture",
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="square",
        dist_l=158750,
        dist_t=76200,
        dist_b=76200,
    )
    left = anchored_picture(
        "rId3",
        pic_id=2,
        name="Left wrapped picture",
        description="Left wrapped picture",
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="square",
        dist_r=158750,
        dist_t=76200,
        dist_b=76200,
    )
    third_lines = [
        "Page three filler one.",
        "Page three filler two.",
        "Page three filler three.",
        "Page three filler four.",
        "Page three filler five.",
        "Third page keeps normal width beside the earlier picture.",
    ]
    third_page = "<w:r><w:br/></w:r>".join(run(line) for line in third_lines)
    return (
        f"<w:p>{right}{run(words('Right', 68))}</w:p>"
        f"<w:p>{run(words('Follow', 30))}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{left}{run(words('Left', 115))}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{third_page}</w:p>"
    )


def square_wrap_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/image1.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/image2.png"/>'
    )
    return build_package(
        square_wrap_body(),
        extra_parts={
            "word/media/image1.png": make_png(80, 40, (90, 140, 210)),
            "word/media/image2.png": make_png(80, 40, (120, 180, 110)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def tight_through_wrap_body() -> str:
    tight = anchored_picture(
        "rId2",
        pic_id=1,
        name="Tight wrapped picture",
        description="Tight wrapped picture",
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="tight",
        dist_l=158750,
        dist_t=76200,
        dist_b=76200,
    )
    through = anchored_picture(
        "rId3",
        pic_id=2,
        name="Through wrapped picture",
        description="Through wrapped picture",
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="through",
        dist_r=158750,
        dist_t=76200,
        dist_b=76200,
    )
    return (
        f"<w:p>{tight}{run(words('Tight', 68))}</w:p>"
        f"<w:p>{run(words('Follow', 30))}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{through}{run(words('Through', 115))}</w:p>"
        f"<w:p>{run('After tight and through wrap.')}</w:p>"
    )


def tight_through_wrap_package() -> dict[str, object]:
    rels = (
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/tight.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/through.png"/>'
    )
    return build_package(
        tight_through_wrap_body(),
        extra_parts={
            "word/media/tight.png": make_png(80, 40, (210, 120, 90)),
            "word/media/through.png": make_png(80, 40, (90, 150, 180)),
        },
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def mid_column_picture(
    *,
    pic_id: int,
    name: str,
    position_h: str,
) -> str:
    return anchored_picture(
        "rId2",
        pic_id=pic_id,
        name=name,
        description=name,
        cx=2286000,
        cy=685800,
        behind_doc=False,
        position_h=position_h,
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1905000</wp:posOffset></wp:positionV>',
        wrap="square",
        dist_l=158750,
        dist_r=228600,
        dist_t=76200,
        dist_b=76200,
    )


def mid_column_page(prefix: str, count: int, align: str, pic_id: int, name: str) -> str:
    picture = mid_column_picture(
        pic_id=pic_id,
        name=name,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
    )
    return (
        f'<w:p><w:pPr><w:pageBreakBefore/><w:jc w:val="{align}"/></w:pPr>'
        f"{picture}{run(words(prefix, count))}</w:p>"
    )


def mid_column_wrap_body() -> str:
    first = mid_column_picture(
        pic_id=1,
        name="Mid column picture",
        position_h='<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
    )
    return (
        f"<w:p>{first}{run(words('Mid', 75))}</w:p>"
        f"<w:p>{run(words('Follow', 30))}</w:p>"
        + mid_column_page("Center", 115, "center", 2, "Centred picture")
        + mid_column_page("Edge", 115, "right", 3, "Right aligned picture")
        + mid_column_page("Justify", 115, "both", 4, "Justified picture")
    )


def mid_column_wrap_package() -> dict[str, object]:
    rels = f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/image1.png"/>'
    return build_package(
        mid_column_wrap_body(),
        extra_parts={"word/media/image1.png": make_png(80, 40, (90, 140, 210))},
        extra_document_rels=rels,
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        page_width=11906,
        page_height=16838,
        margin_left=1440,
        margin_right=1440,
        header_distance=708,
        footer_distance=708,
    )


def text_colours_body() -> str:
    return (
        "<w:p>"
        + run("Legacy run colours follow.")
        + "</w:p>"
        + "<w:p>"
        + run("Default ink ")
        + styled_run("red alert", '<w:color w:val="FF0000"/>')
        + run(" and ")
        + styled_run("green note", '<w:color w:val="00B050"/>')
        + run(" and ")
        + styled_run("blue link", '<w:color w:val="0000FF"/>')
        + run(" in one paragraph.")
        + "</w:p>"
        + "<w:p>"
        + styled_run("Bold orange", '<w:b/><w:color w:val="ED7D31"/>')
        + run(" and ")
        + styled_run("italic purple", '<w:i/><w:color w:val="7030A0"/>')
        + run(" and ")
        + styled_run(
            "underlined grey", '<w:u w:val="single"/><w:color w:val="595959"/>'
        )
        + run(", ")
        + styled_run("larger teal", '<w:sz w:val="28"/><w:color w:val="008080"/>')
        + run(", and ")
        + styled_run("struck brown", '<w:strike/><w:color w:val="833C00"/>')
        + run(
            " words with wrapping text that crosses more than one line so the stored colour "
            "stays on the coloured words while the surrounding default text keeps its colour "
            "and the paragraph wraps at the same reference positions across the stored page "
            "width for every line in this block."
        )
        + "</w:p>"
        + "<w:p>"
        + run("After the coloured text.")
        + "</w:p>"
    )


def text_colours_package() -> dict[str, object]:
    return build_package(text_colours_body())


def tab_run() -> str:
    return "<w:r><w:tab/></w:r>"


def tabbed_paragraph(
    runs: str,
    tabs: list[tuple[str, int] | tuple[str, int, str]] | None = None,
) -> str:
    if not tabs:
        return f"<w:p>{runs}</w:p>"
    stops = ""
    for tab in tabs:
        kind, pos = tab[0], tab[1]
        leader = tab[2] if len(tab) == 3 else None
        leader_attr = f' w:leader="{leader}"' if leader else ""
        stops += f'<w:tab w:val="{kind}" w:pos="{pos}"{leader_attr}/>'
    return f"<w:p><w:pPr><w:tabs>{stops}</w:tabs></w:pPr>{runs}</w:p>"


def decimal_tabs_body() -> str:
    return (
        "<w:p>"
        + run("Before decimal tabs.")
        + "</w:p>"
        + tabbed_paragraph(
            run("Decimal:") + tab_run() + run("123.45 tail"),
            [("decimal", 2880)],
        )
        + tabbed_paragraph(
            run("Whole:") + tab_run() + run("42"),
            [("decimal", 2880)],
        )
        + tabbed_paragraph(
            run("Long:") + tab_run() + run("1234.5 tail"),
            [("decimal", 2880)],
        )
        + tabbed_paragraph(
            run("Mixed:") + tab_run() + run("12.5") + tab_run() + run("right end"),
            [("decimal", 2880), ("right", 5760)],
        )
        + "<w:p>"
        + run("After decimal tabs.")
        + "</w:p>"
    )


def tab_leaders_body() -> str:
    return (
        "<w:p>"
        + run("Before tab leaders.")
        + "</w:p>"
        + tabbed_paragraph(
            run("Dots") + tab_run() + run("value"),
            [("left", 2880, "dot")],
        )
        + tabbed_paragraph(
            run("Hyphens") + tab_run() + run("value"),
            [("right", 5760, "hyphen")],
        )
        + tabbed_paragraph(
            run("Underscore") + tab_run() + run("value"),
            [("left", 3640, "underscore")],
        )
        + tabbed_paragraph(
            run("Plain") + tab_run() + run("value"),
            [("left", 2880)],
        )
        + "<w:p>"
        + run("After tab leaders.")
        + "</w:p>"
    )


def custom_tabs_body() -> str:
    return (
        "<w:p>"
        + run("Before custom tabs.")
        + "</w:p>"
        + tabbed_paragraph(
            run("Left tab:") + tab_run() + run("value starts at the left tab stop."),
            [("left", 2880)],
        )
        + tabbed_paragraph(
            run("Centred:") + tab_run() + run("centred label"),
            [("center", 5760)],
        )
        + tabbed_paragraph(
            run("Right:") + tab_run() + run("right label"),
            [("right", 9000)],
        )
        + tabbed_paragraph(
            run("One") + tab_run() + run("Two") + tab_run() + run("Three"),
            [("left", 2880), ("right", 9000)],
        )
        + tabbed_paragraph(run("Default:") + tab_run() + run("default tab value"))
        + "<w:p>"
        + run("After custom tabs.")
        + "</w:p>"
    )


STYLES_WITH_NAMED_PARAGRAPHS = (
    XML + f'<w:styles xmlns:w="{W}">'
    "<w:docDefaults>"
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="paragraph" w:styleId="LegacyNotice"><w:name w:val="Legacy Notice"/>'
    '<w:basedOn w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:jc w:val="center"/><w:spacing w:before="240" w:after="160"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
    "</w:style>"
    '<w:style w:type="paragraph" w:styleId="LegacyQuote"><w:name w:val="Legacy Quote"/>'
    '<w:basedOn w:val="LegacyNotice"/><w:qFormat/>'
    '<w:pPr><w:jc w:val="right"/><w:spacing w:before="120"/>'
    '<w:ind w:left="720" w:right="360"/></w:pPr>'
    "<w:rPr><w:i/></w:rPr>"
    "</w:style>"
    "</w:styles>"
)


def named_paragraph_styles_body() -> str:
    return (
        "<w:p>"
        + run("Before styled paragraphs.")
        + "</w:p>"
        + '<w:p><w:pPr><w:pStyle w:val="LegacyNotice"/></w:pPr>'
        + run("Notice style paragraph with stored centre alignment and spacing.")
        + "</w:p>"
        + '<w:p><w:pPr><w:pStyle w:val="LegacyQuote"/></w:pPr>'
        + run(
            "Quote style inherits bold colour and size while adding italic, indent "
            "and right alignment across a wrapping sentence that stays right aligned "
            "on the next line."
        )
        + "</w:p>"
        + '<w:p><w:pPr><w:pStyle w:val="LegacyNotice"/>'
        '<w:jc w:val="left"/><w:spacing w:after="40"/></w:pPr>'
        + styled_run(
            "Direct overrides keep style size but use red regular text",
            '<w:b w:val="0"/><w:color w:val="FF0000"/>',
        )
        + run(" and inherited notice style.")
        + "</w:p>"
        + "<w:p>"
        + run("After styled paragraphs.")
        + "</w:p>"
    )


def named_paragraph_styles_package() -> dict[str, object]:
    return build_package(
        named_paragraph_styles_body(),
        extra_parts={"word/styles.xml": STYLES_WITH_NAMED_PARAGRAPHS},
    )


def complex_body_field(instruction: str, result_runs: str) -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve">{escape(instruction)}</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + result_runs
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def form_text_field(name: str, result_runs: str) -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"><w:ffData>'
        f'<w:name w:val="{escape(name)}"/><w:enabled/>'
        '<w:calcOnExit w:val="0"/><w:textInput/>'
        "</w:ffData></w:fldChar></w:r>"
        '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + result_runs
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def body_fields_body() -> str:
    return (
        "<w:p>"
        + run("Before legacy body fields.")
        + "</w:p>"
        + "<w:p>"
        + styled_run("Start ", "<w:b/>")
        + complex_body_field(
            ' IF 1 = 1 "IF true result" "IF false result" ',
            run("IF true result"),
        )
        + run(" middle ")
        + complex_body_field(
            ' HYPERLINK "https://example.com/legacy" ',
            styled_run("Example link", '<w:i/><w:color w:val="0000FF"/>'),
        )
        + run(" and ")
        + complex_body_field(
            ' QUOTE "Quoted body result" ',
            styled_run("Quoted body result", '<w:u w:val="single"/>'),
        )
        + styled_run(" end.", "<w:b/>")
        + "</w:p>"
        + "<w:p>"
        + run("After legacy body fields.")
        + "</w:p>"
    )


def body_fields_package() -> dict[str, object]:
    return build_package(body_fields_body())


def body_page_fields_body() -> str:
    def page_fields() -> str:
        return (
            complex_body_field(" PAGE ", run("9"))
            + run(" of ")
            + complex_body_field(" NUMPAGES ", run("8"))
        )

    return (
        "<w:p>"
        + run("First page body field: ")
        + page_fields()
        + run(".")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page body field: ")
        + page_fields()
        + run(".")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Third page body field: ")
        + page_fields()
        + run(".")
        + "</w:p>"
    )


def body_page_fields_package() -> dict[str, object]:
    return build_package(body_page_fields_body())


def body_reference_fields_body() -> str:
    return (
        '<w:p><w:bookmarkStart w:id="1" w:name="Target"/>'
        + run("Reference target text.")
        + '<w:bookmarkEnd w:id="1"/></w:p>'
        + "<w:p>"
        + run("Body references: ")
        + complex_body_field(" REF Target ", run("Reference target text."))
        + run(" / ")
        + complex_body_field(" PAGEREF Target ", run("1"))
        + run(".")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Repeated references: ")
        + complex_body_field(" REF Target ", run("Reference target text."))
        + run(" / ")
        + complex_body_field(" PAGEREF Target ", run("1"))
        + run(".")
        + "</w:p>"
    )


def body_reference_fields_package() -> dict[str, object]:
    return build_package(body_reference_fields_body())


def body_form_text_fields_body() -> str:
    return (
        "<w:p>"
        + run("Form text: ")
        + form_text_field("Text1", styled_run("Filled form text", "<w:b/>"))
        + run(" end.")
        + "</w:p>"
        + "<w:p>"
        + run("Second field: ")
        + form_text_field("Text2", run("Another value"))
        + run(".")
        + "</w:p>"
    )


def body_form_text_fields_package() -> dict[str, object]:
    return build_package(body_form_text_fields_body())


def body_document_info_fields_body() -> str:
    return (
        "<w:p>"
        + run("Title and subject: ")
        + complex_body_field(" TITLE ", run("Stale title"))
        + run(" / ")
        + complex_body_field(" SUBJECT ", run("Stale subject"))
        + run(".")
        + "</w:p>"
        + "<w:p>"
        + run("Author and editor: ")
        + complex_body_field(" AUTHOR ", run("Fixture Info Author"))
        + run(" / ")
        + complex_body_field(" LASTSAVEDBY ", run("Fixture Info Editor"))
        + run(".")
        + "</w:p>"
        + "<w:p>"
        + run("File and properties: ")
        + complex_body_field(" FILENAME ", run("Stale file name"))
        + run(" / ")
        + complex_body_field(" DOCPROPERTY Title ", run("Fixture Info Title"))
        + run(" / ")
        + complex_body_field(" DOCPROPERTY Company ", run("Fixture Info Company"))
        + run(".")
        + "</w:p>"
    )


def with_document_info_properties(parts: dict[str, object]) -> dict[str, object]:
    core = (
        XML + "<cp:coreProperties "
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        "<dc:title>Fixture Info Title</dc:title>"
        "<dc:subject>Fixture Info Subject</dc:subject>"
        "<dc:creator>Fixture Info Author</dc:creator>"
        "<cp:lastModifiedBy>Fixture Info Editor</cp:lastModifiedBy>"
        '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:modified>'
        "</cp:coreProperties>"
    )
    app = (
        XML + "<Properties "
        'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        "<Application>Microsoft Office Word</Application>"
        "<Company>Fixture Info Company</Company>"
        "</Properties>"
    )
    parts["docProps/core.xml"] = core
    parts["docProps/app.xml"] = app
    parts["[Content_Types].xml"] = str(parts["[Content_Types].xml"]).replace(
        "</Types>",
        '<Override PartName="/docProps/core.xml" '
        'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>",
    )
    parts["_rels/.rels"] = str(parts["_rels/.rels"]).replace(
        "</Relationships>",
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
        'Target="docProps/app.xml"/>'
        "</Relationships>",
    )
    return parts


def body_document_info_fields_package() -> dict[str, object]:
    return with_document_info_properties(
        build_package(body_document_info_fields_body())
    )


def header_footer_reference_fields_package() -> dict[str, object]:
    header = para_runs(
        run("Header: ")
        + complex_body_field(
            ' HYPERLINK "https://example.com/hf" ', run("Example link")
        )
        + run(" / ")
        + complex_body_field(" REF Target ", run("Reference target text."))
        + run(" / ")
        + complex_body_field(" PAGEREF Target ", run("1"))
        + run(".")
    )
    footer = para_runs(
        run("Footer: ")
        + complex_body_field(" PAGEREF Target ", run("1"))
        + run(" / ")
        + complex_body_field(" REF Target ", run("Reference target text."))
        + run(" / ")
        + complex_body_field(
            ' HYPERLINK "https://example.com/footer" ', run("Example link")
        )
        + run(".")
    )
    body = (
        '<w:p><w:bookmarkStart w:id="1" w:name="Target"/>'
        + run("Reference target text.")
        + '<w:bookmarkEnd w:id="1"/></w:p>'
        + para_runs(run("Header and footer reference fields."))
    )
    return header_footer_package(
        body,
        reference_order=[("header", "default", header), ("footer", "default", footer)],
    )


def legacy_stored_result_fields_package() -> dict[str, object]:
    body = (
        "<w:p>"
        + run("Merge and user: ")
        + complex_body_field(" MERGEFIELD Name ", run("Merge value"))
        + run(" / ")
        + complex_body_field(" USERNAME ", run("User value"))
        + run(".")
        + "</w:p>"
        + "<w:p>"
        + run("Created and saved: ")
        + complex_body_field(" CREATEDATE ", run("1/2/2026 3:04:05 AM"))
        + run(" / ")
        + complex_body_field(" SAVEDATE ", run("1/2/2026 3:04:05 AM"))
        + run(".")
        + "</w:p>"
        + "<w:p>"
        + run("Variable and object: ")
        + complex_body_field(" DOCVARIABLE Version ", run("Variable value"))
        + run(" / ")
        + complex_body_field(" EMBED Equation.3 ", run("Embed result"))
        + run(" / ")
        + complex_body_field(" CONTROL Button1 ", run("Control result"))
        + run(".")
        + "</w:p>"
    )
    footer = para_runs(
        run("Footer: ")
        + complex_body_field(" DOCVARIABLE StoryVar ", run("Story variable"))
        + run(" / ")
        + complex_body_field(" SECTIONPAGES ", run("1"))
        + run(".")
    )
    return with_document_info_properties(
        header_footer_package(
            body,
            reference_order=[("footer", "default", footer)],
        )
    )


def header_footer_document_info_fields_package() -> dict[str, object]:
    header = para_runs(
        run("Header: ")
        + complex_body_field(" TITLE ", run("Stale title"))
        + run(" / ")
        + complex_body_field(" FILENAME ", run("Stale file name"))
        + run(".")
    )
    footer = para_runs(
        run("Footer info: ")
        + complex_body_field(" SUBJECT ", run("Stale subject"))
        + run(" / ")
        + complex_body_field(" AUTHOR ", run("Fixture Info Author"))
        + run(".")
    ) + para_runs(
        run("Footer details: ")
        + complex_body_field(" LASTSAVEDBY ", run("Fixture Info Editor"))
        + run(" / ")
        + complex_body_field(" DOCPROPERTY Title ", run("Fixture Info Title"))
        + run(".")
    )
    return with_document_info_properties(
        header_footer_package(
            para_runs(run("Header and footer document-information fields.")),
            reference_order=[
                ("header", "default", header),
                ("footer", "default", footer),
            ],
        )
    )


def header_footer_pictures_body() -> str:
    return (
        "<w:p>"
        + run("First page with the legacy header logo and footer badge.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page repeats the legacy header logo and footer badge.")
        + "</w:p>"
    )


def header_footer_pictures_package() -> dict[str, object]:
    header = para_runs(
        picture_xml(
            "rId1",
            1,
            "Legacy header logo",
            "Legacy header logo",
            914400,
            457200,
        )
        + run("Legacy header text"),
        '<w:jc w:val="center"/>',
    )
    footer = para_runs(
        anchored_picture(
            "rId1",
            pic_id=2,
            name="Legacy footer badge",
            description="Legacy footer badge",
            cx=685800,
            cy=342900,
            behind_doc=False,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>9144000</wp:posOffset></wp:positionV>',
        )
        + run("Footer note - Page ")
        + page_field()
        + run(" of ")
        + total_pages_field(),
        '<w:jc w:val="center"/>',
    )
    return header_footer_package(
        header_footer_pictures_body(),
        reference_order=[("header", "default", header), ("footer", "default", footer)],
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        extra_parts={
            "word/_rels/header1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/header-logo.png"/>'
                "</Relationships>"
            ),
            "word/_rels/footer1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/footer-badge.jpg"/>'
                "</Relationships>"
            ),
            "word/media/header-logo.png": make_png(40, 20, (40, 120, 200)),
            "word/media/footer-badge.jpg": PICTURE_JPEG,
        },
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
    )


def header_footer_rotated_pictures_body() -> str:
    return (
        "<w:p>"
        + run("First page with rotated header and footer pictures.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page repeats rotated header and footer pictures.")
        + "</w:p>"
    )


def header_footer_rotated_pictures_package() -> dict[str, object]:
    header = para_runs(
        run("Header before ")
        + picture_xml(
            "rId1",
            1,
            "Header inline 90",
            "Header inline 90",
            914400,
            457200,
            rotation=90,
        )
        + run(" after header."),
        '<w:jc w:val="left"/>',
    )
    footer = para_runs(
        anchored_picture(
            "rId1",
            pic_id=2,
            name="Footer anchored 90 crop",
            description="Footer anchored 90 crop",
            cx=685800,
            cy=342900,
            behind_doc=False,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>9144000</wp:posOffset></wp:positionV>',
            rotation=90,
            crop=(25000, 0, 0, 0),
        )
        + run("Footer note - Page ")
        + page_field()
        + run(" of ")
        + total_pages_field(),
        '<w:jc w:val="left"/>',
    )
    return header_footer_package(
        header_footer_rotated_pictures_body(),
        reference_order=[("header", "default", header), ("footer", "default", footer)],
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        extra_parts={
            "word/_rels/header1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/header-rotated.png"/>'
                "</Relationships>"
            ),
            "word/_rels/footer1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/footer-rotated.png"/>'
                "</Relationships>"
            ),
            "word/media/header-rotated.png": make_png(40, 20, (40, 120, 200)),
            "word/media/footer-rotated.png": make_png(40, 20, (200, 80, 40)),
        },
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        header_distance=567,
        footer_distance=850,
    )


def header_footer_wrapped_pictures_body() -> str:
    return (
        "<w:p>"
        + run("First page with wrapped header and footer pictures.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page repeats wrapped header and footer pictures.")
        + "</w:p>"
    )


def header_footer_wrapped_pictures_package() -> dict[str, object]:
    header = para_runs(
        anchored_picture(
            "rId1",
            pic_id=1,
            name="Square header picture",
            description="Square header picture",
            cx=914400,
            cy=457200,
            behind_doc=False,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>360000</wp:posOffset></wp:positionV>',
            wrap="square",
            dist_l=158750,
            dist_t=76200,
            dist_b=76200,
        )
        + anchored_picture(
            "rId2",
            pic_id=2,
            name="Top bottom header picture",
            description="Top bottom header picture",
            cx=914400,
            cy=457200,
            behind_doc=False,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>360000</wp:posOffset></wp:positionV>',
            wrap="top-bottom",
            dist_t=76200,
            dist_b=76200,
        )
        + run("Wrapped header text - Page ")
        + page_field(),
        '<w:jc w:val="left"/>',
    )
    footer = para_runs(
        anchored_picture(
            "rId1",
            pic_id=3,
            name="Tight footer picture",
            description="Tight footer picture",
            cx=685800,
            cy=342900,
            behind_doc=False,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>9144000</wp:posOffset></wp:positionV>',
            wrap="tight",
            dist_l=158750,
            dist_t=76200,
            dist_b=76200,
        )
        + anchored_picture(
            "rId2",
            pic_id=4,
            name="Through footer picture",
            description="Through footer picture",
            cx=914400,
            cy=457200,
            behind_doc=True,
            position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
            position_v='<wp:positionV relativeFrom="page"><wp:posOffset>9000000</wp:posOffset></wp:positionV>',
            wrap="through",
            dist_r=158750,
            dist_t=76200,
            dist_b=76200,
        )
        + run("Wrapped footer note - Page ")
        + page_field()
        + run(" of ")
        + total_pages_field(),
        '<w:jc w:val="center"/>',
    )
    return header_footer_package(
        header_footer_wrapped_pictures_body(),
        reference_order=[("header", "default", header), ("footer", "default", footer)],
        extra_document_namespaces=f' xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}"',
        extra_parts={
            "word/_rels/header1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/header-square.png"/>'
                f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/header-top.png"/>'
                "</Relationships>"
            ),
            "word/_rels/footer1.xml.rels": (
                XML + f'<Relationships xmlns="{REL}">'
                f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/footer-tight.jpg"/>'
                f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/footer-through.png"/>'
                "</Relationships>"
            ),
            "word/media/header-square.png": make_png(40, 20, (40, 120, 200)),
            "word/media/header-top.png": make_png(30, 15, (190, 90, 50)),
            "word/media/footer-tight.jpg": PICTURE_JPEG,
            "word/media/footer-through.png": make_png(50, 25, (60, 150, 80)),
        },
        extra_content_defaults=(
            '<Default Extension="png" ContentType="image/png"/>'
            '<Default Extension="jpg" ContentType="image/jpeg"/>'
        ),
    )


HEADER_FOOTER_LISTS_NUMBERING = (
    XML + f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    + level_xml(0, 1, "bullet", "\u2022", 720, 360, suffix="nothing")
    + "</w:abstractNum>"
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>'
    + level_xml(0, 4, "decimal", "%1.", 720, 360)
    + "</w:abstractNum>"
    '<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="hybridMultilevel"/>'
    + level_xml(0, 2, "lowerLetter", "%1.", 720, 360, suffix="space")
    + "</w:abstractNum>"
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    '<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>'
    "</w:numbering>"
)


def header_footer_lists_body() -> str:
    return (
        "<w:p>"
        + run("First page with header and footer lists.")
        + "</w:p>"
        + "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + run("Second page repeats header and footer lists.")
        + "</w:p>"
    )


def header_footer_lists_package() -> dict[str, object]:
    def item(text: str, num_id: int) -> str:
        return (
            "<w:p><w:pPr><w:numPr>"
            f'<w:ilvl w:val="0"/><w:numId w:val="{num_id}"/>'
            "</w:numPr></w:pPr>" + run(text) + "</w:p>"
        )

    header = (
        item("Header bullet one", 1)
        + item("Header bullet two", 1)
        + item("Header number four", 2)
        + item("Header number five", 2)
        + para_runs(
            run("Header list note - Page ") + page_field(), '<w:jc w:val="left"/>'
        )
    )
    footer = (
        item("Footer letter b", 3)
        + item("Footer letter c", 3)
        + para_runs(
            run("Footer list note - Page ")
            + page_field()
            + run(" of ")
            + total_pages_field(),
            '<w:jc w:val="center"/>',
        )
    )
    return header_footer_package(
        header_footer_lists_body(),
        reference_order=[("header", "default", header), ("footer", "default", footer)],
        with_numbering=True,
        numbering_xml=HEADER_FOOTER_LISTS_NUMBERING,
    )


def table_cell(
    text: str,
    width: int,
    *,
    bold: bool = False,
    shading: str | None = None,
    v_align: str | None = None,
    span: int = 0,
    v_merge: str | None = None,
    jc: str | None = None,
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
    if v_align:
        tcpr.append(f'<w:vAlign w:val="{v_align}"/>')
    props = "".join(tcpr)
    runs = (
        f'<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
        if bold
        else run(text)
    )
    ppr = f'<w:pPr><w:jc w:val="{jc}"/></w:pPr>' if jc else ""
    return f"<w:tc><w:tcPr>{props}</w:tcPr><w:p>{ppr}{runs}</w:p></w:tc>"


def table_row(
    cells: list[str],
    *,
    header: bool = False,
    height: int | None = None,
    cant_split: bool = True,
    height_rule: str = "atLeast",
) -> str:
    trpr = []
    if cant_split:
        trpr.append("<w:cantSplit/>")
    if height is not None:
        trpr.append(f'<w:trHeight w:val="{height}" w:hRule="{height_rule}"/>')
    if header:
        trpr.append("<w:tblHeader/>")
    return f"<w:tr><w:trPr>{''.join(trpr)}</w:trPr>{''.join(cells)}</w:tr>"


def table_cell_lines(
    lines: list[str],
    width: int,
    *,
    bold: bool = False,
    shading: str | None = None,
    v_merge: str | None = None,
) -> str:
    tcpr = [f'<w:tcW w:w="{width}" w:type="dxa"/>']
    if v_merge == "restart":
        tcpr.append('<w:vMerge w:val="restart"/>')
    elif v_merge == "continue":
        tcpr.append("<w:vMerge/>")
    if shading:
        tcpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
    paragraphs = "".join(
        f"<w:p>{styled_run(line, '<w:b/>') if bold else run(line)}</w:p>"
        for line in lines
    )
    return f"<w:tc><w:tcPr>{''.join(tcpr)}</w:tcPr>{paragraphs}</w:tc>"


def table_row_layout_package() -> dict[str, object]:
    grid = [4800, 3200]
    split_lines = [f"Split cell line {index}." for index in range(1, 57)]
    cant_split_lines = [f"Whole cell line {index}." for index in range(1, 7)]
    center_rows = [
        table_row(
            [
                table_cell_lines(
                    ["Centered header A"], grid[0], bold=True, shading="D9E2F3"
                ),
                table_cell_lines(
                    ["Centered header B"], grid[1], bold=True, shading="D9E2F3"
                ),
            ],
            header=True,
        ),
        table_row(
            [
                table_cell_lines(["Exact short A"], grid[0]),
                table_cell_lines(["Exact B"], grid[1]),
            ],
            height=1200,
            height_rule="exact",
        ),
        table_row(
            [
                table_cell_lines(split_lines, grid[0], shading="D9E2F3"),
                table_cell_lines(["Split B"], grid[1], shading="FFF2CC"),
            ],
            cant_split=False,
        ),
        table_row(
            [
                table_cell_lines(cant_split_lines, grid[0]),
                table_cell_lines(["Whole B"], grid[1]),
            ],
        ),
    ]
    center_table = table_xml(grid, center_rows, align="center")
    right_table = table_xml(
        [3000, 3000],
        [
            table_row(
                [
                    table_cell_lines(["Right A"], 3000),
                    table_cell_lines(["Right B"], 3000),
                ]
            )
        ],
        align="right",
    )
    left_table = table_xml(
        [2500, 2500],
        [
            table_row(
                [
                    table_cell_lines(["Left A"], 2500),
                    table_cell_lines(["Left B"], 2500),
                ]
            )
        ],
        align="left",
    )
    filler = "".join(
        f"<w:p>{run(f'Filler paragraph {index}.')}</w:p>" for index in range(1, 23)
    )
    body = (
        filler
        + "<w:p>"
        + run("Before centered table.")
        + "</w:p>"
        + center_table
        + "<w:p>"
        + run("After centered table.")
        + "</w:p>"
        + right_table
        + "<w:p>"
        + run("After right table.")
        + "</w:p>"
        + left_table
        + "<w:p>"
        + run("After left table.")
        + "</w:p>"
    )
    return build_package(body)


def table_merge_split_package() -> dict[str, object]:
    grid = [3200, 4800]
    split_lines = [f"Split line {index}." for index in range(1, 57)]
    rows = [
        table_row(
            [
                table_cell_lines(
                    ["Merged top"], grid[0], shading="D9E2F3", v_merge="restart"
                ),
                table_cell_lines(split_lines, grid[1], shading="FFF2CC"),
            ],
            cant_split=False,
        ),
        table_row(
            [
                table_cell("", grid[0], v_merge="continue"),
                table_cell_lines(["Second right"], grid[1]),
            ],
            cant_split=False,
        ),
        table_row(
            [
                table_cell_lines(["After merge left"], grid[0]),
                table_cell_lines(["After merge right"], grid[1]),
            ],
            cant_split=False,
        ),
    ]
    body = (
        "<w:p>"
        + run("Before merge table.")
        + "</w:p>"
        + table_xml(grid, rows)
        + "<w:p>"
        + run("After merge table.")
        + "</w:p>"
    )
    return build_package(body)


def legacy_flow_formatting_package() -> dict[str, object]:
    def paragraph(runs: str, props: str = "") -> str:
        return f'<w:p><w:pPr><w:spacing w:after="0"/>{props}</w:pPr>{runs}</w:p>'

    mark_props = '<w:rPr><w:b/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>'
    times = (
        '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        '<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
    )
    arial = (
        '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
    )
    body = (
        paragraph(run("Before mark."))
        + paragraph("", mark_props)
        + paragraph(run("After mark."))
        + paragraph(
            '<w:r><w:t xml:space="preserve">\t\t\tAfter three tabs.</w:t></w:r>'
        )
        + paragraph(
            f"<w:r>{times}<w:t>Times line one.</w:t></w:r>"
            "<w:r><w:br/></w:r>"
            f"<w:r>{times}<w:t>Times line two.</w:t></w:r>"
        )
        + paragraph(
            f"<w:r>{arial}<w:t>Arial line one.</w:t></w:r>"
            "<w:r><w:br/></w:r>"
            f"<w:r>{arial}<w:t>Arial line two.</w:t></w:r>"
        )
        + paragraph(run("Final paragraph."))
    )
    return build_package(body)


def table_mixed_rows_package() -> dict[str, object]:
    def cell(
        text: str,
        width: int,
        *,
        v_merge: str | None = None,
        shading: str | None = None,
        border: bool = False,
    ) -> str:
        tcpr = [f'<w:tcW w:w="{width}" w:type="dxa"/>']
        if v_merge == "restart":
            tcpr.append('<w:vMerge w:val="restart"/>')
        elif v_merge == "continue":
            tcpr.append("<w:vMerge/>")
        if border:
            tcpr.append(
                "<w:tcBorders>"
                '<w:top w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
                '<w:left w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
                '<w:right w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
                "</w:tcBorders>"
            )
        if shading:
            tcpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')
        return f"<w:tc><w:tcPr>{''.join(tcpr)}</w:tcPr><w:p>{run(text)}</w:p></w:tc>"

    def row(cells: list[str]) -> str:
        return f"<w:tr>{''.join(cells)}</w:tr>"

    def table(rows: list[str], *, indent: int | None = None) -> str:
        props = '<w:tblW w:w="9540" w:type="dxa"/>'
        if indent is not None:
            props += f'<w:tblInd w:w="{indent}" w:type="dxa"/>'
        props += '<w:tblLayout w:type="fixed"/>'
        return f"<w:tbl><w:tblPr>{props}</w:tblPr>{''.join(rows)}</w:tbl>"

    mixed = table(
        [
            row(
                [
                    cell("Header left", 5014, shading="D9E2F3", border=True),
                    cell("Header right", 4526, shading="D9E2F3"),
                ]
            ),
            row(
                [
                    cell("One", 1845),
                    cell("Two", 1176, border=True),
                    cell(
                        "Three wraps inside its stored column because this phrase is longer.",
                        3736,
                        shading="FFF2CC",
                    ),
                    cell("Four", 1110),
                    cell("Five", 1673),
                ]
            ),
            row([cell("Last left", 4959), cell("Last right", 4581)]),
        ],
        indent=720,
    )
    merged = table(
        [
            row(
                [
                    cell("Merge header left", 6120),
                    cell("Merged side", 3240, v_merge="restart", shading="D9E2F3"),
                ]
            ),
            row(
                [
                    cell("Merge one", 1233),
                    cell("Body two", 1593),
                    cell("Body three", 1593),
                    cell("Body four", 1701),
                    cell("", 3240, v_merge="continue"),
                ]
            ),
            row(
                [
                    cell("Merge two", 1233),
                    cell("More two", 1593),
                    cell("More three", 1593),
                    cell("More four", 1701),
                    cell("", 3240, v_merge="continue"),
                ]
            ),
            row(
                [
                    cell("After one", 1233),
                    cell("After two", 1593),
                    cell("After three", 1593),
                    cell("After four", 1701),
                    cell("After five", 3240),
                ]
            ),
        ]
    )
    body = (
        "<w:p>"
        + run("Before mixed row table.")
        + "</w:p>"
        + mixed
        + "<w:p>"
        + run("Between mixed row tables.")
        + "</w:p>"
        + merged
        + "<w:p>"
        + run("After mixed row table.")
        + "</w:p>"
    )
    return build_package(body)


def table_xml(
    grid: list[int],
    rows: list[str],
    *,
    align: str = "left",
) -> str:
    cols = "".join(f'<w:gridCol w:w="{width}"/>' for width in grid)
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
    jc = f'<w:jc w:val="{align}"/>' if align else ""
    return (
        "<w:tbl><w:tblPr>"
        f'<w:tblW w:w="{sum(grid)}" w:type="dxa"/>{jc}{borders}'
        '<w:tblLayout w:type="fixed"/>'
        f"</w:tblPr><w:tblGrid>{cols}</w:tblGrid>{''.join(rows)}</w:tbl>"
    )


CHARACTER_STYLES = (
    XML + f'<w:styles xmlns:w="{W}">'
    "<w:docDefaults>"
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">'
    '<w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/>'
    "<w:semiHidden/><w:unhideWhenUsed/></w:style>"
    '<w:style w:type="character" w:styleId="LegacyStrong">'
    '<w:name w:val="Legacy Strong"/><w:basedOn w:val="DefaultParagraphFont"/><w:qFormat/>'
    '<w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style>'
    '<w:style w:type="character" w:styleId="LegacyEmphasis">'
    '<w:name w:val="Legacy Emphasis"/><w:basedOn w:val="LegacyStrong"/><w:qFormat/>'
    "<w:rPr><w:i/></w:rPr></w:style>"
    "</w:styles>"
)


def character_run(text: str, style_id: str, extra_rpr: str = "") -> str:
    return (
        f'<w:r><w:rPr><w:rStyle w:val="{style_id}"/>{extra_rpr}</w:rPr>'
        f'<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
    )


def character_styles_body() -> str:
    cell = lambda width, text, style_id: (
        f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>'
        f"<w:p>{character_run(text, style_id)}</w:p></w:tc>"
    )
    table = table_xml(
        [4000, 4000],
        [
            table_row(
                [
                    cell(4000, "Strong table cell", "LegacyStrong"),
                    cell(4000, "Emphasis table cell", "LegacyEmphasis"),
                ]
            )
        ],
    )
    return (
        "<w:p>"
        + run("Before styled character runs.")
        + "</w:p>"
        + "<w:p>"
        + character_run("Strong style text", "LegacyStrong")
        + run(" and ")
        + character_run(
            "Emphasis inherits bold colour and adds italic", "LegacyEmphasis"
        )
        + run(" plus ")
        + character_run(
            "direct blue regular override",
            "LegacyStrong",
            '<w:b w:val="0"/><w:color w:val="0000FF"/>',
        )
        + run(" end.")
        + "</w:p>"
        + "<w:p>"
        + run("After styled character runs.")
        + "</w:p>"
        + table
        + "<w:p/>"
    )


def character_styles_package() -> dict[str, object]:
    return build_package(
        character_styles_body(),
        extra_parts={"word/styles.xml": CHARACTER_STYLES},
    )


def formatted_table_body() -> str:
    grid = [2200, 1100, 1800, 1900]
    rows = [
        table_row(
            [
                table_cell(
                    "Item", grid[0], bold=True, shading="D9E2F3", v_align="center"
                ),
                table_cell(
                    "Qty",
                    grid[1],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
                table_cell(
                    "Unit",
                    grid[2],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
                table_cell(
                    "Total",
                    grid[3],
                    bold=True,
                    shading="D9E2F3",
                    v_align="center",
                    jc="right",
                ),
            ],
            header=True,
        )
    ]
    for index in range(1, 23):
        qty = str((index % 9) + 1)
        price = f"{index + 1}.50"
        total = f"{((index % 9) + 1) * (index + 1)}.50"
        if index == 5:
            rows.append(
                table_row(
                    [
                        table_cell(
                            "Stock note: deliveries arrive on Tuesday.",
                            grid[0],
                            v_merge="restart",
                            shading="FFF2CC",
                            v_align="center",
                        ),
                        table_cell(qty, grid[1], jc="right"),
                        table_cell(price, grid[2], jc="right"),
                        table_cell(total, grid[3], jc="right"),
                    ]
                )
            )
        elif index == 6:
            rows.append(
                table_row(
                    [
                        table_cell("", grid[0], v_merge="continue"),
                        table_cell(qty, grid[1], jc="right"),
                        table_cell(price, grid[2], jc="right"),
                        table_cell(total, grid[3], jc="right"),
                    ]
                )
            )
        else:
            rows.append(
                table_row(
                    [
                        table_cell(f"Item {index}", grid[0]),
                        table_cell(qty, grid[1], jc="right"),
                        table_cell(price, grid[2], jc="right"),
                        table_cell(total, grid[3], jc="right"),
                    ]
                )
            )
    rows.append(
        table_row(
            [
                table_cell("Top aligned", grid[0], v_align="top"),
                table_cell("Centred", grid[1], v_align="center"),
                table_cell("Bottom aligned", grid[2], v_align="bottom"),
                table_cell("Default top", grid[3]),
            ],
            height=720,
        )
    )
    rows.append(
        table_row(
            [
                table_cell(
                    "Subtotal for the spring order",
                    grid[0] + grid[1] + grid[2],
                    bold=True,
                    shading="F2F2F2",
                    span=3,
                    jc="right",
                ),
                table_cell("389.05", grid[3], bold=True, shading="F2F2F2", jc="right"),
            ]
        )
    )
    borders = (
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="404040"/>'
        '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
        '<w:insideV w:val="single" w:sz="6" w:space="0" w:color="808080"/>'
        "</w:tblBorders>"
    )
    grid_xml = "".join(f'<w:gridCol w:w="{width}"/>' for width in grid)
    table = (
        "<w:tbl><w:tblPr>"
        f'<w:tblW w:w="{sum(grid)}" w:type="dxa"/>'
        + borders
        + '<w:tblLayout w:type="fixed"/>'
        "<w:tblCellMar>"
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="110" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="110" w:type="dxa"/>'
        "</w:tblCellMar>"
        "</w:tblPr>"
        f"<w:tblGrid>{grid_xml}</w:tblGrid>" + "".join(rows) + "</w:tbl>"
    )
    return (
        "<w:p>"
        + run("Legacy formatted table follows.")
        + "</w:p>"
        + table
        + "<w:p>"
        + run("After the formatted table.")
        + "</w:p>"
    )


def tracked_run(kind: str, author: str, revision_id: int, text: str) -> str:
    date = "2026-12-21T00:00:00Z"
    if kind == "ins":
        return (
            f'<w:ins w:id="{revision_id}" w:author="{author}" w:date="{date}">'
            f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
            "</w:ins>"
        )
    return (
        f'<w:del w:id="{revision_id}" w:author="{author}" w:date="{date}">'
        f'<w:r><w:delText xml:space="preserve">{escape(text)}</w:delText></w:r>'
        "</w:del>"
    )


def tracked_changes_body() -> str:
    return (
        "<w:p>"
        + run("Before legacy tracked changes.")
        + "</w:p>"
        + "<w:p>"
        + run("Start ")
        + tracked_run("ins", "Alice", 1, "AliceInsert")
        + run(" mid ")
        + tracked_run("del", "Alice", 2, "AliceDelete")
        + run(" then ")
        + tracked_run("ins", "Bob", 3, "BobInsert")
        + run(" end ")
        + tracked_run("del", "Bob", 4, "BobDelete")
        + run(".")
        + "</w:p>"
        + "<w:p>"
        + run("After legacy tracked changes.")
        + "</w:p>"
    )


def tracked_changes_package() -> dict[str, object]:
    return build_package(tracked_changes_body())


def convert(soffice: str, inputs: list[Path], profile: Path) -> None:
    result = subprocess.run(
        [
            soffice,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            "--convert-to",
            "doc",
            "--outdir",
            str(HERE),
            *(str(path) for path in inputs),
        ],
        capture_output=True,
        text=True,
        timeout=300,
    )
    if result.returncode != 0:
        raise SystemExit(f"LibreOffice failed: {result.stdout}\n{result.stderr}")


def convert_ooxml_with_doc_name(soffice: str, input_path: Path, profile: Path) -> None:
    result = subprocess.run(
        [
            soffice,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            '--infilter="MS Word 2007 XML"',
            "--convert-to",
            "doc:MS Word 97",
            "--outdir",
            str(HERE),
            str(input_path),
        ],
        capture_output=True,
        text=True,
        timeout=300,
    )
    if result.returncode != 0:
        raise SystemExit(f"LibreOffice failed: {result.stdout}\n{result.stderr}")


def main() -> None:
    soffice = find_soffice()
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-11-") as tmp:
        work = Path(tmp)
        header_footer_package_obj = header_footer_package(
            header_footer_body(),
            reference_order=[
                (
                    "header",
                    "default",
                    para_runs(
                        styled_run("Legacy header", "<w:b/>"),
                        '<w:jc w:val="center"/>',
                    ),
                ),
                (
                    "footer",
                    "default",
                    para_runs(
                        run("Page ") + page_field() + run(" of ") + total_pages_field(),
                        '<w:jc w:val="right"/>',
                    ),
                ),
            ],
        )
        variants = header_footer_package(
            header_variants_body(),
            reference_order=[
                (
                    "header",
                    "default",
                    para_runs(
                        run("Default legacy header"),
                        '<w:jc w:val="center"/>',
                    ),
                ),
                (
                    "footer",
                    "default",
                    para_runs(
                        run("Default footer - Page ")
                        + page_field()
                        + run(" of ")
                        + total_pages_field(),
                        '<w:jc w:val="center"/>',
                    ),
                ),
                (
                    "header",
                    "first",
                    para_runs(
                        styled_run("First legacy header", "<w:i/>"),
                        '<w:jc w:val="right"/>',
                    ),
                ),
                (
                    "footer",
                    "first",
                    para_runs(
                        run("First footer - Page ")
                        + page_field()
                        + run(" of ")
                        + total_pages_field(),
                        '<w:jc w:val="right"/>',
                    ),
                ),
                (
                    "header",
                    "even",
                    para_runs(
                        run("Even legacy header"),
                        '<w:jc w:val="left"/>',
                    ),
                ),
                (
                    "footer",
                    "even",
                    para_runs(
                        run("Even footer - Page ")
                        + page_field()
                        + run(" of ")
                        + total_pages_field(),
                        '<w:jc w:val="left"/>',
                    ),
                ),
            ],
            title_page=True,
            even_and_odd=True,
        )
        outputs = {
            "legacy-basic": build_package(basic_body()),
            "legacy-unsupported": build_package(
                unsupported_body(), with_numbering=True
            ),
            "legacy-table": build_package(table_body()),
            "legacy-lists": build_package(
                lists_body(),
                with_numbering=True,
                numbering_xml=LIST_NUMBERING,
            ),
            "legacy-list-levels": build_package(
                list_levels_body(),
                with_numbering=True,
                numbering_xml=LIST_LEVELS_NUMBERING,
            ),
            "legacy-list-labels": build_package(
                list_labels_body(),
                with_numbering=True,
                numbering_xml=LIST_LABELS_NUMBERING,
            ),
            "legacy-list-text-formats": list_text_formats_package(),
            "legacy-header-footer": header_footer_package_obj,
            "legacy-header-variants": variants,
            "legacy-sections": sections_package(),
            "legacy-pictures": pictures_package(),
            "legacy-inline-picture-cropping": inline_picture_cropping_package(),
            "legacy-inline-picture-rotation": inline_picture_rotation_package(),
            "legacy-inline-picture-crop-rotation": inline_picture_crop_rotation_package(),
            "legacy-anchored-pictures": anchored_pictures_package(),
            "legacy-anchored-picture-cropping": anchored_picture_cropping_package(),
            "legacy-anchored-picture-rotation": anchored_picture_rotation_package(),
            "legacy-anchored-picture-wrapped-rotation": anchored_picture_wrapped_rotation_package(),
            "legacy-anchored-picture-crop-rotation": anchored_picture_crop_rotation_package(),
            "legacy-top-bottom-wrap": top_bottom_wrap_package(),
            "legacy-square-wrap": square_wrap_package(),
            "legacy-tight-through-wrap": tight_through_wrap_package(),
            "legacy-mid-column-wrap": mid_column_wrap_package(),
            "legacy-text-colours": text_colours_package(),
            "legacy-custom-tabs": build_package(custom_tabs_body()),
            "legacy-decimal-tabs": build_package(decimal_tabs_body()),
            "legacy-tab-leaders": build_package(tab_leaders_body()),
            "legacy-paragraph-styles": named_paragraph_styles_package(),
            "legacy-body-fields": body_fields_package(),
            "legacy-body-page-fields": body_page_fields_package(),
            "legacy-body-reference-fields": body_reference_fields_package(),
            "legacy-body-form-text-fields": body_form_text_fields_package(),
            "legacy-body-document-info-fields": body_document_info_fields_package(),
            "legacy-header-footer-document-info-fields": header_footer_document_info_fields_package(),
            "legacy-header-footer-reference-fields": header_footer_reference_fields_package(),
            "legacy-stored-result-fields": legacy_stored_result_fields_package(),
            "legacy-header-footer-pictures": header_footer_pictures_package(),
            "legacy-header-footer-rotated-pictures": header_footer_rotated_pictures_package(),
            "legacy-header-footer-wrapped-pictures": header_footer_wrapped_pictures_package(),
            "legacy-header-footer-lists": header_footer_lists_package(),
            "legacy-page-number-restarts": page_number_restarts_package(),
            "legacy-page-number-formats": page_number_formats_package(),
            "legacy-table-row-layout": table_row_layout_package(),
            "legacy-table-merge-split": table_merge_split_package(),
            "legacy-table-mixed-rows": table_mixed_rows_package(),
            "legacy-flow-formatting": legacy_flow_formatting_package(),
            "legacy-character-styles": character_styles_package(),
            "legacy-tracked-changes": tracked_changes_package(),
            "legacy-table-properties": build_package(formatted_table_body()),
        }
        doc_named_fixtures = {
            "legacy-body-document-info-fields",
            "legacy-header-footer-document-info-fields",
        }
        doc_named_inputs: list[tuple[str, Path]] = []
        for name in sorted(doc_named_fixtures):
            path = work / "doc-named" / f"{name}.doc"
            path.parent.mkdir(exist_ok=True)
            write_docx(path, outputs[name])
            doc_named_inputs.append((name, path))
        inputs = []
        for name, parts in outputs.items():
            if name in doc_named_fixtures:
                continue
            path = work / f"{name}.docx"
            write_docx(path, parts)
            inputs.append(path)
        targets = [HERE / f"{name}.doc" for name in outputs]
        for target in targets:
            target.unlink(missing_ok=True)
        convert(soffice, inputs, work / "profile")
        for name, path in doc_named_inputs:
            convert_ooxml_with_doc_name(soffice, path, work / f"profile-{name}")
    for target in targets:
        if not target.exists():
            raise SystemExit(f"LibreOffice did not write {target}")
        print(f"{target.name}  {target.stat().st_size} bytes")


if __name__ == "__main__":
    main()
