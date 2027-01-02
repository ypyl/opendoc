"""Generate the Phase 91 legacy picture-flips fixture in this folder.

The deterministic Phase 79 OOXML fixture is extended with a table of flipped
cell pictures in a temporary file, then exported through the local LibreOffice
26.8.3.1 MS Word 97 filter. Only the Python standard library is used. Run from
the repository root:

    python fixtures/phase-91/generate.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
SOURCE = HERE.parent / "phase-79" / "picture-flips.docx"
TARGET = HERE / "legacy-picture-flips.doc"
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    raise SystemExit("LibreOffice (soffice) is not installed or not on PATH")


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
    flags = ""
    if flip_h:
        flags += ' flipH="1"'
    if flip_v:
        flags += ' flipV="1"'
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


def cell(label: str, pic_id: int, *, flip_h: bool = False, flip_v: bool = False) -> str:
    picture = inline_picture(
        "rId2",
        pic_id=pic_id,
        name=f"Cell {label}",
        description=f"Cell picture {label}",
        cx=720000,
        cy=360000,
        flip_h=flip_h,
        flip_v=flip_v,
    )
    return (
        "<w:tc><w:tcPr>"
        '<w:tcW w:w="1500" w:type="dxa"/>'
        "</w:tcPr>"
        f'<w:p><w:r><w:t xml:space="preserve">{escape(label)} </w:t></w:r>'
        f"{picture}</w:p>"
        "</w:tc>"
    )


def table_pictures() -> str:
    row = (
        "<w:tr>"
        + cell("Cell H", 8, flip_h=True)
        + cell("Cell V", 9, flip_v=True)
        + cell("Cell B", 10, flip_h=True, flip_v=True)
        + cell("Cell P", 11)
        + "</w:tr>"
    )
    return (
        '<w:p><w:r><w:t xml:space="preserve">Table cell pictures.</w:t></w:r></w:p>'
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="6000" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/>'
        '<w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>' + row + "</w:tbl>"
        '<w:p><w:r><w:t xml:space="preserve">After table cell pictures.</w:t></w:r></w:p>'
    )


def build_input(path: Path) -> None:
    with zipfile.ZipFile(SOURCE) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    xml = parts["word/document.xml"].decode("utf-8")
    marker = (
        '<w:p><w:r><w:t xml:space="preserve">After flipped pictures.</w:t></w:r></w:p>'
    )
    if marker not in xml:
        raise SystemExit("Phase 79 document structure changed")
    xml = xml.replace(marker, table_pictures() + marker, 1)
    parts["word/document.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for name in sorted(parts):
            info = zipfile.ZipInfo(name, date_time=(2026, 12, 27, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            target.writestr(info, parts[name])


def main() -> None:
    soffice = find_soffice()
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-91-") as tmp:
        work = Path(tmp)
        source = work / "legacy-picture-flips.docx"
        build_input(source)
        profile = work / "profile"
        TARGET.unlink(missing_ok=True)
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
            raise SystemExit(f"LibreOffice failed: {result.stdout}\n{result.stderr}")
        produced = HERE / "legacy-picture-flips.doc"
        if not produced.exists():
            raise SystemExit(f"LibreOffice did not write {produced}")
        print(f"{produced.name}  {produced.stat().st_size} bytes")


if __name__ == "__main__":
    main()
