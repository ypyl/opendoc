"""Generate the Phase 99 legacy wide and right-aligned floating-table fixtures.

Builds deterministic OOXML documents with a centered wider-than-text floating
table carrying large row property records, and a right-aligned floating table
with wrapping paragraph text, then exports them through the local LibreOffice
26.8.3.1 MS Word 97 filter. Run from the repository root:

    python fixtures/phase-99/generate.py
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
FIXED_TIME = (2027, 1, 1, 0, 0, 0)
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
STYLES = (
    XML + f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
    "<w:pPrDefault><w:pPr></w:pPr></w:pPrDefault></w:docDefaults>"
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


def border_set() -> str:
    return (
        "<w:tblBorders>"
        + "".join(
            f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            for side in ("top", "left", "bottom", "right", "insideH", "insideV")
        )
        + "</w:tblBorders>"
    )


def cell(text: str, width: int) -> str:
    return (
        f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
        "<w:tcBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="404040"/>'
        "</w:tcBorders>"
        '<w:shd w:val="clear" w:fill="FFFFFF"/>'
        '<w:vAlign w:val="center"/>'
        "</w:tcPr>" + para(text) + "</w:tc>"
    )


def floating_table(
    *,
    columns: int,
    width: int,
    horizontal: str,
    row_a: list[str],
    row_b: list[str],
) -> str:
    total = columns * width
    grid = "".join(f'<w:gridCol w:w="{width}"/>' for _ in range(columns))
    cells_a = "".join(cell(text, width) for text in row_a)
    cells_b = "".join(cell(text, width) for text in row_b)
    return (
        "<w:tbl><w:tblPr>"
        '<w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" '
        f'w:tblpXSpec="{horizontal}" w:leftFromText="180" w:rightFromText="180" '
        'w:tblpY="0"/>'
        f'<w:tblW w:w="{total}" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        + border_set()
        + '<w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
        '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>'
        '<w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
        f"</w:tblPr><w:tblGrid>{grid}</w:tblGrid>"
        f"<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells_a}</w:tr>"
        f"<w:tr><w:trPr><w:cantSplit/></w:trPr>{cells_b}</w:tr>"
        "</w:tbl>"
    )


def build_wide_body() -> str:
    table = floating_table(
        columns=24,
        width=500,
        horizontal="center",
        row_a=["A"] * 24,
        row_b=["B"] * 24,
    )
    return (
        para("Before floating table.")
        + table
        + para("After floating table.")
        + para(
            "Following text stays below the full width floating table and keeps its normal width."
        )
    )


def build_right_body() -> str:
    table = floating_table(
        columns=2,
        width=2160,
        horizontal="right",
        row_a=["Right left", "Right right"],
        row_b=["Second row left", "Second row right"],
    )
    return (
        para("Paragraph before right floating table.")
        + table
        + para("Paragraph after right floating table: " + "word " * 30)
    )


def build_parts(body: str) -> dict[str, str]:
    section = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )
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
        f'<Relationship Id="rId1" Type="{WD_REL}/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        XML + f'<Relationships xmlns="{REL}">'
        f'<Relationship Id="rId1" Type="{WD_REL}/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    document = (
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}">'
        f"<w:body>{body}{section}</w:body></w:document>"
    )
    return {
        "[Content_Types].xml": content_types,
        "_rels/.rels": package_rels,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": document_rels,
        "word/styles.xml": STYLES,
    }


def main() -> None:
    soffice = find_soffice()
    fixtures = [
        ("legacy-floating-table-wide", build_wide_body()),
        ("legacy-floating-table-right", build_right_body()),
    ]
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-99-") as tmp:
        work = Path(tmp)
        for name, body in fixtures:
            parts = build_parts(body)
            source = work / f"{name}.docx"
            with zipfile.ZipFile(source, "w", zipfile.ZIP_DEFLATED) as package:
                for part in sorted(parts):
                    info = zipfile.ZipInfo(part, date_time=FIXED_TIME)
                    info.compress_type = zipfile.ZIP_DEFLATED
                    info.external_attr = 0o600 << 16
                    package.writestr(info, parts[part].encode("utf-8"))
            profile = work / f"profile-{name}"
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
            path = HERE / f"{name}.doc"
            print(f"{name}.doc  {path.stat().st_size} bytes")


if __name__ == "__main__":
    main()
