"""Generate the Phase 94 legacy header/footer inline rotated crop fixture.

Builds deterministic OOXML header and footer inline pictures with both a
stored rotation and stored crops, then exports them through the local
LibreOffice 26.8.3.1 MS Word 97 filter. Run from the repository root:

    python fixtures/phase-94/generate.py
"""

from __future__ import annotations

import importlib.util
import shutil
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PHASE_11 = HERE.parent / "phase-11" / "generate.py"
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")


def load_phase11():
    spec = importlib.util.spec_from_file_location("opendoc_phase_11", PHASE_11)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    raise SystemExit("LibreOffice (soffice) is not installed or not on PATH")


def main() -> None:
    m = load_phase11()
    soffice = find_soffice()
    header = m.para_runs(
        m.run("Header before ")
        + m.picture_xml(
            "rId1",
            1,
            "Header inline 90 crop",
            "Header inline 90 crop",
            914400,
            457200,
            rotation=90,
            crop=(25000, 25000, 0, 0),
        )
        + m.run(" after header."),
        '<w:jc w:val="left"/>',
    )
    footer = m.para_runs(
        m.run("Footer before ")
        + m.picture_xml(
            "rId1",
            2,
            "Footer inline 180 crop",
            "Footer inline 180 crop",
            914400,
            457200,
            rotation=180,
            crop=(0, 0, 25000, 25000),
        )
        + m.run(" after footer."),
        '<w:jc w:val="left"/>',
    )
    body = (
        "<w:p>" + m.run("First page body text.") + "</w:p>"
        "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>"
        + m.run("Second page body text.")
        + "</w:p>"
    )
    parts = m.header_footer_package(
        body,
        reference_order=[("header", "default", header), ("footer", "default", footer)],
        extra_document_namespaces=f' xmlns:wp="{m.WP}" xmlns:a="{m.A}" xmlns:pic="{m.PIC}"',
        extra_parts={
            "word/_rels/header1.xml.rels": (
                m.XML + f'<Relationships xmlns="{m.REL}">'
                f'<Relationship Id="rId1" Type="{m.WD_REL}/image" Target="media/header.png"/>'
                "</Relationships>"
            ),
            "word/_rels/footer1.xml.rels": (
                m.XML + f'<Relationships xmlns="{m.REL}">'
                f'<Relationship Id="rId1" Type="{m.WD_REL}/image" Target="media/footer.png"/>'
                "</Relationships>"
            ),
            "word/media/header.png": m.make_png(40, 20, (40, 120, 200)),
            "word/media/footer.png": m.make_png(40, 20, (200, 80, 40)),
        },
        extra_content_defaults='<Default Extension="png" ContentType="image/png"/>',
        header_distance=567,
        footer_distance=850,
    )
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-94-") as tmp:
        work = Path(tmp)
        source = work / "legacy-header-footer-inline-picture-crop-rotation.docx"
        m.write_docx(source, parts)
        profile = work / "profile"
        result = m.subprocess.run(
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
    target = HERE / "legacy-header-footer-inline-picture-crop-rotation.doc"
    if not target.exists():
        raise SystemExit(f"LibreOffice did not write {target}")
    print(f"{target.name}  {target.stat().st_size} bytes")


if __name__ == "__main__":
    main()
