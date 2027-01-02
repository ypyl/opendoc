"""Generate the Phase 96 legacy floating-table fixture.

Builds a deterministic OOXML document with a floating table stored with margin
horizontal positioning and surrounding paragraphs, then exports it through the
local LibreOffice 26.8.3.1 MS Word 97 filter. Run from the repository root:

    python fixtures/phase-96/generate.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WD_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FIXED_TIME = (2026, 12, 31, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
STYLES = (
    XML
    + f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/>'
    '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
    '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>'
    '</w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>'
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


def para(text: str) -> str:
    return f"<w:p>{run(text)}</w:p>"


def cell(text: str, width: int) -> str:
    return (
        f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>'
        + para(text)
        + "</w:tc>"
    )


def border_set(size: int, color: str) -> str:
    return (
        "<w:tblBorders>"
        + "".join(
            f'<w:{side} w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
            for side in ("top", "left", "bottom", "right", "insideH", "insideV")
        )
        + "</w:tblBorders>"
    )


def build_body() -> str:
    table = (
        "<w:tbl><w:tblPr>"
        '<w:tblpPr w:leftFromText="180" w:rightFromText="180" '
        'w:topFromText="0" w:bottomFromText="0" '
        'w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="720" w:tblpY="0"/>'
        '<w:tblOverlap w:val="never"/>'
        '<w:tblW w:w="4320" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        + border_set(8, "404040")
        + '<w:tblCellMar><w:top w:w="60" w:type="dxa"/>'
        '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
        '<w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="2160"/><w:gridCol w:w="2160"/></w:tblGrid>'
        "<w:tr>" + cell("Floating left", 2160) + cell("Floating right", 2160) + "</w:tr>"
        "<w:tr>"
        + cell("Second row left", 2160)
        + cell("Second row right", 2160)
        + "</w:tr></w:tbl>"
    )
    after = "Paragraph after floating table: " + "word " * 30
    return para("Paragraph before floating table.") + table + para(after)


def main() -> None:
    body = build_body()
    section = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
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
        "</Relationships>"
    )
    document = (
        XML
        + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{section}</w:body></w:document>"
    )
    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }
    soffice = find_soffice()
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-96-") as tmp:
        work = Path(tmp)
        source = work / "legacy-floating-table.docx"
        with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as package:
            for name in sorted(parts):
                info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                package.writestr(info, parts[name].encode("utf-8"))
        profile = work / "profile"
        result = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--convert-to",
                "doc",
                "--outdir",
                str(HERE),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=300,
        )
        if result.returncode != 0:
            raise SystemExit(result.stderr or result.stdout)
    path = HERE / "legacy-floating-table.doc"
    print(f"legacy-floating-table.doc  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
