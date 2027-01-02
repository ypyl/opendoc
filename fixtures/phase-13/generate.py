"""Generate the Phase 13 .docx picture crop and rotation fixture.

Only the Python standard library is used. Fixed timestamps, ids, PNG/JPEG
bytes and text make a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-13/generate.py
"""

from __future__ import annotations

import base64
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

PICTURE_JPEG = base64.b64decode(
    "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//2wBDAQ4ODhMREyYVFSZPNS01T09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT0//wAARCAAQACADASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAP/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFgEBAQEAAAAAAAAAAAAAAAAAAAUG/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8AkAns8AA//9k="
)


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


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def crop_rotation_xml(
    crop: tuple[int, int, int, int] | None, rotation: int
) -> tuple[str, str]:
    crop_xml = ""
    if crop:
        left, right, top, bottom = crop
        crop_xml = f'<a:srcRect l="{left}" r="{right}" t="{top}" b="{bottom}"/>'
    rotation_xml = f' rot="{rotation * 60000}"' if rotation else ""
    return crop_xml, rotation_xml


def inline_picture(
    rel_id: str,
    *,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
    crop: tuple[int, int, int, int] | None = None,
    rotation: int = 0,
) -> str:
    crop_xml, rotation_xml = crop_rotation_xml(crop, rotation)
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
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/>{crop_xml}'
        "<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        "<pic:spPr>"
        f'<a:xfrm{rotation_xml}><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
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
    behind_doc: bool,
    position_h: str,
    position_v: str,
    wrap: str = "none",
    crop: tuple[int, int, int, int] | None = None,
    rotation: int = 0,
    dist_t: int = 0,
    dist_b: int = 0,
    dist_l: int = 0,
    dist_r: int = 0,
) -> str:
    crop_xml, rotation_xml = crop_rotation_xml(crop, rotation)
    wrap_xml = (
        "<wp:wrapNone/>" if wrap == "none" else '<wp:wrapSquare wrapText="bothSides"/>'
    )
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
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/>{crop_xml}'
        "<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        "<pic:spPr>"
        f'<a:xfrm{rotation_xml}><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing></w:r>"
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
    return '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>2</w:t></w:r></w:fldSimple>'


def build_header() -> str:
    return (
        "<w:hdr "
        f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/></w:pPr>'
        + run("Header rotated ")
        + inline_picture(
            "rId1",
            pic_id=1,
            name="Header rotated",
            description="Header rotated",
            cx=720000,
            cy=360000,
            crop=(0, 0, 25000, 25000),
            rotation=90,
        )
        + run(" end")
        + "</w:p></w:hdr>"
    )


def build_footer() -> str:
    picture = anchored_picture(
        "rId1",
        pic_id=2,
        name="Footer rotated",
        description="Footer rotated",
        cx=720000,
        cy=360000,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>5400000</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>8890000</wp:posOffset></wp:positionV>',
        crop=(0, 0, 25000, 25000),
        rotation=90,
    )
    return (
        "<w:ftr "
        f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/></w:pPr>'
        + picture
        + run("Footer page ")
        + page_field()
        + run(" of ")
        + total_pages_field()
        + "</w:p></w:ftr>"
    )


def build_body() -> str:
    horizontal = inline_picture(
        "rId4",
        pic_id=3,
        name="Inline horizontal crop",
        description="Inline horizontal crop",
        cx=1371600,
        cy=685800,
        crop=(25000, 25000, 0, 0),
    )
    vertical = inline_picture(
        "rId5",
        pic_id=4,
        name="Inline vertical crop",
        description="Inline vertical crop",
        cx=1371600,
        cy=685800,
        crop=(0, 0, 25000, 25000),
    )
    rotated = inline_picture(
        "rId6",
        pic_id=5,
        name="Inline rotated",
        description="Inline rotated",
        cx=1371600,
        cy=685800,
        rotation=90,
    )
    crop_rotated = inline_picture(
        "rId7",
        pic_id=6,
        name="Inline cropped rotated",
        description="Inline cropped rotated",
        cx=1371600,
        cy=685800,
        crop=(0, 0, 25000, 0),
        rotation=90,
    )
    behind = anchored_picture(
        "rId8",
        pic_id=7,
        name="Anchored behind crop",
        description="Anchored behind crop",
        cx=1371600,
        cy=685800,
        behind_doc=True,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        crop=(25000, 25000, 0, 0),
    )
    front = anchored_picture(
        "rId9",
        pic_id=8,
        name="Anchored front crop",
        description="Anchored front crop",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>1800000</wp:posOffset></wp:positionV>',
        crop=(0, 0, 25000, 25000),
    )
    rotated_anchor = anchored_picture(
        "rId10",
        pic_id=9,
        name="Anchored rotated",
        description="Anchored rotated",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="page"><wp:posOffset>3000000</wp:posOffset></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
        rotation=90,
    )
    wrapped_text = " ".join(
        f"Word{index} sample text fills the line beside the wrapped cropped rotated image."
        for index in range(1, 13)
    )
    wrapped = anchored_picture(
        "rId11",
        pic_id=10,
        name="Anchored wrapped crop rotation",
        description="Anchored wrapped crop rotation",
        cx=1371600,
        cy=685800,
        behind_doc=False,
        position_h='<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>',
        position_v='<wp:positionV relativeFrom="page"><wp:posOffset>2800000</wp:posOffset></wp:positionV>',
        wrap="square",
        crop=(0, 0, 25000, 0),
        rotation=90,
    )
    return (
        f"<w:p>{run('Before inline cropped rotated pictures.')}</w:p>"
        f"<w:p>{run('Horizontal crop: ')}{horizontal}{run(' after horizontal crop.')}</w:p>"
        f"<w:p>{run('Vertical crop: ')}{vertical}{run(' after vertical crop.')}</w:p>"
        f"<w:p>{run('Rotated: ')}{rotated}{run(' after rotated.')}</w:p>"
        f"<w:p>{run('Cropped rotated: ')}{crop_rotated}{run(' after cropped rotated.')}</w:p>"
        f"<w:p>{run('After inline pictures.')}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{behind}"
        f"{run('Anchored crop behind body text.')}</w:p>"
        f"<w:p>{front}{run('A front cropped anchor overlaps this paragraph.')}</w:p>"
        f"<w:p>{rotated_anchor}{run('An anchored rotation overlaps this paragraph.')}</w:p>"
        f"<w:p>{wrapped}{run(wrapped_text)}</w:p>"
        f"<w:p>{run('Following paragraph after wrapped cropped rotation.')}</w:p>"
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
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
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
        f'<Relationship Id="rId2" Type="{WD_REL}/header" Target="header1.xml"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/footer" Target="footer1.xml"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/inline-horizontal.png"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/image" Target="media/inline-vertical.png"/>'
        f'<Relationship Id="rId6" Type="{WD_REL}/image" Target="media/inline-rotated.png"/>'
        f'<Relationship Id="rId7" Type="{WD_REL}/image" Target="media/inline-crop-rotated.jpg"/>'
        f'<Relationship Id="rId8" Type="{WD_REL}/image" Target="media/anchored-behind.png"/>'
        f'<Relationship Id="rId9" Type="{WD_REL}/image" Target="media/anchored-front.jpg"/>'
        f'<Relationship Id="rId10" Type="{WD_REL}/image" Target="media/anchored-rotated.png"/>'
        f'<Relationship Id="rId11" Type="{WD_REL}/image" Target="media/anchored-wrapped.png"/>'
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
        "word/media/header.png": make_png(40, 20, (60, 120, 200)),
        "word/media/footer.png": make_png(60, 30, (200, 80, 60)),
        "word/media/inline-horizontal.png": make_png(60, 30, (220, 40, 40)),
        "word/media/inline-vertical.png": make_png(60, 30, (40, 80, 220)),
        "word/media/inline-rotated.png": make_png(60, 30, (40, 160, 80)),
        "word/media/inline-crop-rotated.jpg": PICTURE_JPEG,
        "word/media/anchored-behind.png": make_png(60, 30, (90, 140, 210)),
        "word/media/anchored-front.jpg": PICTURE_JPEG,
        "word/media/anchored-rotated.png": make_png(60, 30, (210, 120, 40)),
        "word/media/anchored-wrapped.png": make_png(60, 30, (150, 60, 180)),
    }
    path = HERE / "picture-crops-rotations.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            data = parts[name]
            raw = data.encode("utf-8") if isinstance(data, str) else data
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, raw)
    print(f"picture-crops-rotations.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
