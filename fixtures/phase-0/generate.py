"""Generate the Phase 0 documents in this folder.

Only the Python standard library is used. The zip timestamps, ids and text are
fixed, so a rerun writes the same bytes. Run from this folder:

    python fixtures/phase-0/generate.py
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
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/>'
    '<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
    "</w:styles>"
)


def rpr(
    *, bold=False, italic=False, underline=False, strike=False, color=None, sz=None
) -> str:
    inner = []
    if bold:
        inner.append("<w:b/>")
    if italic:
        inner.append("<w:i/>")
    if underline:
        inner.append('<w:u w:val="single"/>')
    if strike:
        inner.append("<w:strike/>")
    if color:
        inner.append(f'<w:color w:val="{color}"/>')
    if sz:
        inner.append(f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>')
    return f"<w:rPr>{''.join(inner)}</w:rPr>" if inner else ""


def run(text: str, **fmt) -> str:
    return f'<w:r>{rpr(**fmt)}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def tab() -> str:
    return "<w:r><w:tab/></w:r>"


def page_break() -> str:
    return '<w:r><w:br w:type="page"/></w:r>'


def para(
    runs: str = "",
    *,
    style=None,
    jc=None,
    before=None,
    after=None,
    line=None,
    line_rule=None,
    left=None,
    right=None,
    first_line=None,
    hanging=None,
    page_break_before=False,
    tabs=None,
    sect_pr="",
) -> str:
    props = []
    if style:
        props.append(f'<w:pStyle w:val="{style}"/>')
    if page_break_before:
        props.append("<w:pageBreakBefore/>")
    spacing = []
    if before is not None:
        spacing.append(f'w:before="{before}"')
    if after is not None:
        spacing.append(f'w:after="{after}"')
    if line is not None:
        spacing.append(f'w:line="{line}"')
    if line_rule:
        spacing.append(f'w:lineRule="{line_rule}"')
    if spacing:
        props.append(f"<w:spacing {' '.join(spacing)}/>")
    ind = []
    if left is not None:
        ind.append(f'w:left="{left}"')
    if right is not None:
        ind.append(f'w:right="{right}"')
    if first_line is not None:
        ind.append(f'w:firstLine="{first_line}"')
    if hanging is not None:
        ind.append(f'w:hanging="{hanging}"')
    if ind:
        props.append(f"<w:ind {' '.join(ind)}/>")
    if jc:
        props.append(f'<w:jc w:val="{jc}"/>')
    if tabs:
        stops = "".join(f'<w:tab w:val="{kind}" w:pos="{pos}"/>' for kind, pos in tabs)
        props.append(f"<w:tabs>{stops}</w:tabs>")
    if sect_pr:
        props.append(sect_pr)
    ppr = f"<w:pPr>{''.join(props)}</w:pPr>" if props else ""
    return f"<w:p>{ppr}{runs}</w:p>"


def sect(width: int, height: int, top: int, right: int, bottom: int, left: int) -> str:
    return (
        "<w:sectPr>"
        f'<w:pgSz w:w="{width}" w:h="{height}"/>'
        f'<w:pgMar w:top="{top}" w:right="{right}" w:bottom="{bottom}" w:left="{left}" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )


def write_docx(path: Path, body: str, sect_pr: str) -> None:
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
        f"<w:body>{body}{sect_pr}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, parts[name].encode("utf-8"))


FILLER = (
    "The quick brown fox jumps over the lazy dog while the layout engine measures every word "
    "against the available line width. Page breaks belong to the engine, not the browser, so every "
    "paragraph carries its spacing, indentation and alignment as explicit numbers."
)


def paragraphs_a4() -> None:
    parts = [
        para(
            run("opendoc layout sample", bold=True, sz=32),
            style="Heading1",
            jc="center",
            after=120,
        ),
        para(
            run(
                "A4 page, Calibri 11 pt, regular paragraphs and inline formatting",
                italic=True,
                color="595959",
                sz=20,
            ),
            jc="center",
            after=360,
        ),
        para(
            run("Left aligned paragraph with ")
            + run("bold", bold=True)
            + run(" and ")
            + run("italic", italic=True)
            + run(" and ")
            + run("underline", underline=True)
            + run(" and ")
            + run("strikethrough", strike=True)
            + run(" words. ")
            + run(FILLER)
            + run(FILLER),
            after=200,
        ),
        para(run("Centred paragraph on one line."), jc="center"),
        para(run("Right aligned paragraph on one line."), jc="right"),
        para(
            run("Justified paragraph. " + FILLER + " " + FILLER + " " + FILLER),
            jc="both",
            before=240,
        ),
        para(
            run(
                "One and a half line spacing with twelve points before and six points after. "
                + FILLER
            ),
            before=240,
            after=120,
            line=360,
            line_rule="auto",
        ),
        para(
            run("Exact eighteen point line height on eleven point text. " + FILLER),
            line=360,
            line_rule="exact",
        ),
        para(run("First line indented by half an inch. " + FILLER), first_line=720),
        para(
            run("Hanging indent:", bold=True)
            + tab()
            + run(
                "the label sits at the margin and the text wraps under the tab stop. "
                + FILLER
            ),
            left=1080,
            hanging=1080,
        ),
        para(
            run("Left tab:") + tab() + run("value starts at the left tab stop."),
            tabs=[("left", 2880)],
        ),
        para(
            run("Centred:") + tab() + run("centred label"),
            tabs=[("center", 5760)],
        ),
        para(
            run("Right:") + tab() + run("right label"),
            tabs=[("right", 9000)],
        ),
        para(run("Empty paragraph follows this line.")),
        para(),
        para(run("Ended by an explicit page break.") + page_break()),
        para(
            run(
                "This paragraph starts a new page because pageBreakBefore is set.",
                bold=True,
            ),
            page_break_before=True,
        ),
    ]
    for index in range(28):
        parts.append(para(run(f"Filler paragraph {index + 1}. " + FILLER)))
    write_docx(
        HERE / "paragraphs-a4.docx",
        "".join(parts),
        sect(11906, 16838, 1440, 1440, 1440, 1440),
    )


def letter_margins() -> None:
    parts = [
        para(run("Letter layout sample", bold=True, sz=28), jc="center", after=240),
        para(
            run("Letter size with custom margins. ")
            + run(FILLER + " " + FILLER + " " + FILLER)
        ),
        para(run("Centred paragraph in the middle of the page."), jc="center"),
        para(run("Right aligned paragraph in the middle of the page."), jc="right"),
        para(
            run("Justified paragraph. " + FILLER + " " + FILLER),
            jc="both",
            before=200,
            after=200,
        ),
        para(
            run("Spacing before and after with tight exact leading. " + FILLER),
            before=180,
            after=180,
            line=260,
            line_rule="exact",
        ),
        para(run("First page ends here.") + page_break()),
        para(
            run("Second page heading", bold=True, sz=26),
            page_break_before=True,
            after=200,
        ),
    ]
    for index in range(12):
        parts.append(para(run(f"Second page paragraph {index + 1}. " + FILLER)))
    write_docx(
        HERE / "letter-margins.docx",
        "".join(parts),
        sect(12240, 15840, 1080, 1080, 1440, 1080),
    )


def main() -> None:
    paragraphs_a4()
    letter_margins()
    for name in ("paragraphs-a4.docx", "letter-margins.docx"):
        path = HERE / name
        print(f"{name}  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
