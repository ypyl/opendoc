"""Generate the Phase 19 tight/through-wrapping fixture in this folder.

Only the Python standard library is used. Fixed timestamps, ids, PNG bytes and
text make a rerun write the same bytes. Run from the repository root:

    python fixtures/phase-19/generate.py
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


def square_picture(
    rel_id: str,
    *,
    cx: int,
    cy: int,
    top: int,
    align: str,
    dist_l: int = 0,
    dist_r: int = 0,
    dist_t: int = 0,
    dist_b: int = 0,
    name: str,
    descr: str,
    wrap_kind: str,
) -> str:
    wrap_xml = (
        f'<wp:{wrap_kind} wrapText="bothSides">'
        '<wp:wrapPolygon edited="0">'
        '<wp:start x="0" y="0"/>'
        '<wp:lineTo x="0" y="21600"/>'
        '<wp:lineTo x="21600" y="21600"/>'
        '<wp:lineTo x="21600" y="0"/>'
        '<wp:lineTo x="0" y="0"/>'
        f"</wp:wrapPolygon></wp:{wrap_kind}>"
    )
    return (
        "<w:r><w:drawing>"
        f'<wp:anchor distT="{dist_t}" distB="{dist_b}" distL="{dist_l}" distR="{dist_r}" simplePos="0" '
        'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin"><wp:align>{align}</wp:align></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{top}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        + wrap_xml
        + f'<wp:docPr id="1" name="{escape(name)}" descr="{escape(descr)}"/>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        "<pic:nvPicPr>"
        f'<pic:cNvPr id="1" name="{escape(name)}" descr="{escape(descr)}"/>'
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


def words(prefix: str, count: int) -> str:
    return " ".join(f"{prefix}{index}" for index in range(1, count + 1))


def build_body() -> str:
    right = square_picture(
        "rId2",
        cx=2286000,
        cy=685800,
        top=1905000,
        align="right",
        dist_l=158750,
        dist_t=76200,
        dist_b=76200,
        name="Right tight picture",
        descr="Right tight picture",
        wrap_kind="wrapTight",
    )
    left = square_picture(
        "rId3",
        cx=2286000,
        cy=685800,
        top=1905000,
        align="left",
        dist_r=158750,
        dist_t=76200,
        dist_b=76200,
        name="Left through picture",
        descr="Left through picture",
        wrap_kind="wrapThrough",
    )
    return (
        f"<w:p>{right}{run(words('Right', 68))}</w:p>"
        f"<w:p>{run(words('Follow', 30))}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{left}{run(words('Left', 115))}</w:p>"
        f"<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{third_page()}</w:p>"
    )


def third_page() -> str:
    lines = [
        "Page three filler one.",
        "Page three filler two.",
        "Page three filler three.",
        "Page three filler four.",
        "Page three filler five.",
        "Third page keeps normal width beside the earlier picture.",
    ]
    return "<w:r><w:br/></w:r>".join(run(line) for line in lines)


def main() -> None:
    body = build_body()
    sect = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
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
        f'<Relationship Id="rId3" Type="{WD_REL}/image" Target="media/image2.png"/>'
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
        "word/styles.xml": STYLES,
        "word/media/image1.png": make_png(80, 40, (90, 140, 210)),
        "word/media/image2.png": make_png(80, 40, (120, 180, 110)),
    }
    path = HERE / "tight-through-wrap.docx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            data = parts[name]
            raw = data.encode("utf-8") if isinstance(data, str) else data
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, raw)
    print(f"tight-through-wrap.docx  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
