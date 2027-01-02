"""Generate the Phase 88 .docx more-image-formats fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids, embedded
GIF/WebP bytes and generated BMP bytes make a rerun write the same bytes. Run
from the repository root:

    python fixtures/phase-88/generate.py
"""

from __future__ import annotations

import base64
import struct
import zipfile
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
FIXED_TIME = (2026, 12, 30, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

BODY_GIF = base64.b64decode(
    "R0lGODdhPAAeAIEAANwoKAAAAAAAAAAAACwAAAAAPAAeAEAIRgABCBxIsKDBgwgTKlzIsKHDhxAjSpxIsaLFixgzatzIsaPHjyBDihxJsqTJkyhTqlzJsqXLlzBjypxJs6bNmzhz6tzpMSAAOw=="
)
BODY_WEBP = base64.b64decode(
    "UklGRiQAAABXRUJQVlA4TBcAAAAvO0AHAAdQ2qIUpf8BICH8P69G9D91AQA="
)
HEADER_GIF = base64.b64decode(
    "R0lGODdhFAAKAIEAAMigKAAAAAAAAAAAACwAAAAAFAAKAAAIGQABCBxIsKDBgwgTKlzIsKHDhxAjSpyoMCAAOw=="
)
HEADER_WEBP = base64.b64decode("UklGRh4AAABXRUJQVlA4TBEAAAAvE0ACAAdQ0KIUtP+BiOh/AAA=")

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


def make_bmp(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    row_size = ((width * 3 + 3) // 4) * 4
    pixel_data = b"".join(
        (bytes((rgb[2], rgb[1], rgb[0])) * width).ljust(row_size, b"\x00")
        for _ in range(height)
    )
    header_size = 40
    offset = 14 + header_size
    file_size = offset + len(pixel_data)
    file_header = struct.pack("<2sIHHI", b"BM", file_size, 0, 0, offset)
    info_header = struct.pack(
        "<IIIHHIIIIII",
        header_size,
        width,
        height,
        1,
        24,
        0,
        len(pixel_data),
        2835,
        2835,
        0,
        0,
    )
    return file_header + info_header + pixel_data


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def inline_picture(
    rel_id: str,
    *,
    pic_id: int,
    name: str,
    description: str,
    cx: int,
    cy: int,
) -> str:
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
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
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
    x: int,
    y: int,
) -> str:
    return (
        "<w:r><w:drawing>"
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{pic_id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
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
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing></w:r>"
    )


def build_header() -> str:
    return (
        "<w:hdr "
        f'xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}">'
        "<w:p>"
        + run("Header formats ")
        + inline_picture(
            "rId1",
            pic_id=1,
            name="Header GIF",
            description="Header GIF",
            cx=360000,
            cy=180000,
        )
        + run(" ")
        + inline_picture(
            "rId2",
            pic_id=2,
            name="Header BMP",
            description="Header BMP",
            cx=360000,
            cy=180000,
        )
        + run(" ")
        + inline_picture(
            "rId3",
            pic_id=3,
            name="Header WebP",
            description="Header WebP",
            cx=360000,
            cy=180000,
        )
        + "</w:p></w:hdr>"
    )


def build_body() -> str:
    inline = (
        "<w:p>"
        + inline_picture(
            "rId2",
            pic_id=4,
            name="Body GIF",
            description="Body GIF",
            cx=1371600,
            cy=685800,
        )
        + "</w:p><w:p>"
        + inline_picture(
            "rId3",
            pic_id=5,
            name="Body BMP",
            description="Body BMP",
            cx=1371600,
            cy=685800,
        )
        + "</w:p><w:p>"
        + inline_picture(
            "rId4",
            pic_id=6,
            name="Body WebP",
            description="Body WebP",
            cx=1371600,
            cy=685800,
        )
        + "</w:p>"
    )
    anchored = (
        "<w:p>"
        + anchored_picture(
            "rId2",
            pic_id=7,
            name="Anchored GIF",
            description="Anchored GIF",
            cx=720000,
            cy=360000,
            x=914400,
            y=4572000,
        )
        + anchored_picture(
            "rId3",
            pic_id=8,
            name="Anchored BMP",
            description="Anchored BMP",
            cx=720000,
            cy=360000,
            x=914400,
            y=5207000,
        )
        + anchored_picture(
            "rId4",
            pic_id=9,
            name="Anchored WebP",
            description="Anchored WebP",
            cx=720000,
            cy=360000,
            x=914400,
            y=5842000,
        )
        + "</w:p>"
    )
    return (
        f"<w:p>{run('Inline formats.')}</w:p>"
        + inline
        + f"<w:p>{run('Anchored formats.')}</w:p>"
        + anchored
        + f"<w:p>{run('After image formats.')}</w:p>"
    )


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:headerReference w:type="default" r:id="rId5"/>'
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
    content_types = (
        XML + f'<Types xmlns="{CT}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="gif" ContentType="image/gif"/>'
        '<Default Extension="bmp" ContentType="image/bmp"/>'
        '<Default Extension="webp" ContentType="image/webp"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/header1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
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
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/body.gif"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/body.bmp"/>'
        f'<Relationship Id="rId4" Type="{WD_REL}/image" Target="media/body.webp"/>'
        f'<Relationship Id="rId5" Type="{WD_REL}/header" Target="header1.xml"/>'
        "</Relationships>"
    )
    header_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/image" Target="media/header.gif"/>'
        f'<Relationship Id="rId2" Type="{WD_REL}/image" Target="media/header.bmp"/>'
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/header.webp"/>'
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
        "word/styles.xml": STYLES,
        "word/header1.xml": build_header(),
        "word/media/body.gif": BODY_GIF,
        "word/media/body.bmp": make_bmp(60, 30, (220, 40, 40)),
        "word/media/body.webp": BODY_WEBP,
        "word/media/header.gif": HEADER_GIF,
        "word/media/header.bmp": make_bmp(20, 10, (40, 80, 220)),
        "word/media/header.webp": HEADER_WEBP,
    }
    path = HERE / "more-image-formats.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            data = parts[name]
            raw = data.encode("utf-8") if isinstance(data, str) else data
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, raw)
    print(f"more-image-formats.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
