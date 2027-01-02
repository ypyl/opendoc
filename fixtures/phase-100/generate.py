"""Generate the Phase 100 legacy empty-content fixtures.

Builds deterministic OOXML documents with a whitespace-only paragraph whose
paragraph mark stores smaller direct formatting than its paragraph style, an
empty textbox story, and a textbox story with content, then exports them
through the local LibreOffice 26.8.3.1 MS Word 97 filter. Run from the
repository root:

    python fixtures/phase-100/generate.py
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
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
W10 = "urn:schemas-microsoft-com:office:word"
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
    '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="paragraph" w:styleId="LargeText">'
    '<w:name w:val="Large Text"/><w:basedOn w:val="Normal"/><w:qFormat/>'
    "<w:pPr/><w:rPr>"
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
    'w:cs="Times New Roman"/>'
    '<w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style></w:styles>'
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


def whitespace_paragraph() -> str:
    return (
        "<w:p><w:pPr>"
        '<w:pStyle w:val="LargeText"/>'
        "<w:rPr>"
        '<w:rFonts w:ascii="Arial Narrow" w:hAnsi="Arial Narrow" '
        'w:cs="Arial Narrow"/>'
        '<w:sz w:val="4"/><w:szCs w:val="4"/>'
        "</w:rPr></w:pPr>"
        "<w:r><w:rPr>"
        '<w:rFonts w:ascii="Arial Narrow" w:hAnsi="Arial Narrow" '
        'w:cs="Arial Narrow"/>'
        '<w:sz w:val="4"/><w:szCs w:val="4"/>'
        '</w:rPr><w:t xml:space="preserve">   </w:t></w:r></w:p>'
    )


def textbox(content: str) -> str:
    return (
        "<w:r><w:pict>"
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" '
        'path="m,l,21600r21600,l21600,xe">'
        '<v:stroke joinstyle="miter"/>'
        '<v:path gradientshapeok="t" o:connecttype="rect"/>'
        "</v:shapetype>"
        '<v:shape id="Box1" type="#_x0000_t202" '
        'style="position:absolute;margin-left:0;margin-top:0;width:100pt;'
        'height:40pt;z-index:1" filled="f" stroked="f">'
        f"<v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox>"
        "</v:shape></w:pict></w:r>"
    )


def textbox_paragraph(label: str, content: str) -> str:
    return f"<w:p>{run(label)}{textbox(content)}</w:p>"


def build_whitespace_body() -> str:
    return (
        para("Before whitespace paragraph.")
        + whitespace_paragraph()
        + para("After whitespace paragraph.")
        + textbox_paragraph("Before empty textbox.", "<w:p/>")
        + para("After empty textbox.")
    )


def build_textbox_body() -> str:
    return (
        para("Before content textbox.")
        + textbox_paragraph(
            "Beside content textbox.",
            f"<w:p>{run('Inside textbox.')}</w:p>",
        )
        + para("After content textbox.")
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
        XML + f'<w:document xmlns:w="{W}" xmlns:r="{R}" xmlns:v="{V}" '
        f'xmlns:o="{O}" xmlns:w10="{W10}">'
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
        ("legacy-whitespace-paragraph-textbox", build_whitespace_body()),
        ("legacy-textbox-content", build_textbox_body()),
    ]
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-100-") as tmp:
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
