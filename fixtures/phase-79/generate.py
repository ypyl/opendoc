"""Generate the Phase 79 .docx picture-flips fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids, PNG bytes and
text make a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-79/generate.py
"""

from __future__ import annotations

import struct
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


def png_chunk(kind: bytes, data: bytes) -> bytes:
    body = kind + data
    return (
        struct.pack(">I", len(data))
        + body
        + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)
    )


def make_png(
    width: int,
    height: int,
    left_rgb: tuple[int, int, int],
    right_rgb: tuple[int, int, int],
) -> bytes:
    rows = []
    for _ in range(height):
        left = bytes(left_rgb) * (width // 2)
        right = bytes(right_rgb) * (width - width // 2)
        rows.append(b"\x00" + left + right)
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", header)
        + png_chunk(b"IDAT", zlib.compress(b"".join(rows), 9))
        + png_chunk(b"IEND", b"")
    )


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def xfrm_flags(*, flip_h: bool = False, flip_v: bool = False) -> str:
    flags = ""
    if flip_h:
        flags += ' flipH="1"'
    if flip_v:
        flags += ' flipV="1"'
    return flags


def inline_picture(
    rel_id: str,
    *,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
    flip_h: bool = False,
    flip_v: bool = False,
) -> str:
    flags = xfrm_flags(flip_h=flip_h, flip_v=flip_v)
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
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        "<pic:spPr>"
        f'<a:xfrm{flags}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:inline>"
        "</w:drawing></w:r>"
    )


def anchored_picture(
    rel_id: str,
    *,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
    position_h: str,
    position_v: str,
    flip_h: bool = False,
    flip_v: bool = False,
) -> str:
    flags = xfrm_flags(flip_h=flip_h, flip_v=flip_v)
    return (
        "<w:r><w:drawing>"
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{pic_id}" behindDoc="1" '
        'locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f"{position_h}{position_v}"
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        "<wp:wrapNone/>"
        f'<wp:docPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        "<pic:nvPicPr>"
        f'<pic:cNvPr id="{pic_id}" name="{name}" descr="{escape(description)}"/>'
        "<pic:cNvPicPr/>"
        "</pic:nvPicPr>"
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        "<pic:spPr>"
        f'<a:xfrm{flags}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing></w:r>"
    )


def build_body() -> str:
    horizontal = inline_picture(
        "rId2",
        pic_id=1,
        name="Flip horizontal",
        description="Inline flip horizontal",
        cx=1371600,
        cy=685800,
        flip_h=True,
    )
    vertical = inline_picture(
        "rId2",
        pic_id=2,
        name="Flip vertical",
        description="Inline flip vertical",
        cx=914400,
        cy=457200,
        flip_v=True,
    )
    both = inline_picture(
        "rId2",
        pic_id=3,
        name="Flip both",
        description="Inline flip both",
        cx=914400,
        cy=457200,
        flip_h=True,
        flip_v=True,
    )
    plain = inline_picture(
        "rId2",
        pic_id=7,
        name="Plain picture",
        description="Inline unflipped",
        cx=914400,
        cy=457200,
    )
    anchored = anchored_picture(
        "rId2",
        pic_id=4,
        name="Anchored flip",
        description="Anchored flip horizontal",
        cx=1828800,
        cy=914400,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        flip_h=True,
    )
    return (
        f"<w:p>{run('Before flipped pictures.')}</w:p>"
        f"<w:p>{run('Horizontal ')}{horizontal}{run(' after.')}</w:p>"
        f"<w:p>{run('Vertical ')}{vertical}{run(' after.')}</w:p>"
        f"<w:p>{run('Both ')}{both}{run(' after.')}</w:p>"
        f"<w:p>{run('Plain ')}{plain}{run(' after.')}</w:p>"
        f"<w:p>{anchored}{run('Text over anchored flipped picture.')}</w:p>"
        f"<w:p>{run('After flipped pictures.')}</w:p>"
    )


def build_header() -> str:
    return (
        "<w:hdr "
        f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        "<w:p>"
        + run("Header ")
        + inline_picture(
            "rId1",
            pic_id=5,
            name="Header flip",
            description="Header flip vertical",
            cx=720000,
            cy=360000,
            flip_v=True,
        )
        + run(" end")
        + "</w:p></w:hdr>"
    )


def build_footer() -> str:
    return (
        "<w:ftr "
        f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        "<w:p>"
        + run("Footer ")
        + inline_picture(
            "rId1",
            pic_id=6,
            name="Footer flip",
            description="Footer flip horizontal",
            cx=720000,
            cy=360000,
            flip_h=True,
        )
        + run(" end")
        + "</w:p></w:ftr>"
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
        '<Default Extension="png" ContentType="image/png"/>'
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
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/image1.png"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        "</Relationships>"
    )
    header_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/header.png"/>'
        "</Relationships>"
    )
    footer_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/footer.png"/>'
        "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        f"<w:body>{body}{sect}</w:body></w:document>"
    )
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/_rels/header1.xml.rels": header_rels,
        "word/_rels/footer1.xml.rels": footer_rels,
        "word/styles.xml": STYLES,
        "word/header1.xml": build_header(),
        "word/footer1.xml": build_footer(),
        "word/media/image1.png": make_png(60, 30, (220, 40, 40), (40, 80, 220)),
        "word/media/header.png": make_png(32, 16, (40, 160, 80), (220, 160, 40)),
        "word/media/footer.png": make_png(32, 16, (180, 60, 180), (60, 180, 180)),
    }
    path = HERE / "picture-flips.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            data = parts[name]
            raw = data.encode("utf-8") if isinstance(data, str) else data
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, raw)
    print(f"picture-flips.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
