#!/usr/bin/env python3
"""Extract the LibreOffice layout reference for the phase fixtures.

Development tool only: it needs LibreOffice (tested with 26.8.3.1) and PyMuPDF
on the machine. The JSON it writes under fixtures/reference/ is committed, so
CI and the tests never run this script.

Run from anywhere:

    python scripts/reference/extract.py
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import fitz  # PyMuPDF

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "fixtures"
OUT = ROOT / "fixtures" / "reference"

WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    sys.exit("LibreOffice (soffice) is not installed or not on PATH")


def oracle_version(soffice: str) -> str:
    result = subprocess.run(
        [soffice, "--version"], capture_output=True, text=True, timeout=60
    )
    line = (result.stdout or result.stderr).strip().splitlines()[0]
    # "LibreOffice 26.8.3.1 861effc..." -> "LibreOffice 26.8.3.1"
    parts = line.split()
    return " ".join(parts[:2]) if len(parts) >= 2 else line


def to_pdf(soffice: str, docx: Path, out_dir: Path, profile: Path) -> Path:
    result = subprocess.run(
        [
            soffice,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            str(docx),
        ],
        capture_output=True,
        text=True,
        timeout=180,
    )
    pdf = out_dir / (docx.stem + ".pdf")
    if result.returncode != 0 or not pdf.exists():
        sys.exit(f"LibreOffice failed on {docx.name}: {result.stdout}\n{result.stderr}")
    return pdf


def extract_lines(page: "fitz.Page") -> list[dict]:
    # Keep PyMuPDF's visual line grouping so raised superscripts and lowered
    # subscripts stay on the line whose text they belong to. A tabbed line can
    # arrive as separate PyMuPDF lines with the same main baseline, so merge
    # those by baseline.
    raw_lines: list[tuple[float, list[dict]]] = []
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            spans = [span for span in line.get("spans", []) if span["text"].strip()]
            if not spans:
                continue
            main = max(spans, key=lambda s: s["size"])
            raw_lines.append((main["origin"][1], spans))
    raw_lines.sort(
        key=lambda item: (round(item[0], 1), min(s["bbox"][0] for s in item[1]))
    )

    groups: list[tuple[float, list[dict]]] = []
    for baseline, spans in raw_lines:
        if groups and abs(groups[-1][0] - baseline) <= 0.2:
            groups[-1][1].extend(spans)
        else:
            groups.append((baseline, list(spans)))

    lines = []
    for baseline, group in groups:
        group.sort(key=lambda s: s["origin"][0])
        text = ""
        last_x1 = None
        for span in group:
            piece = span["text"]
            x0 = span["bbox"][0]
            if text and piece and not text[-1].isspace() and not piece[0].isspace():
                if last_x1 is not None and x0 - last_x1 > 1.0:
                    text += " "
            text += piece
            last_x1 = span["bbox"][2]
        text = " ".join(text.split())
        if not text:
            continue
        lines.append(
            {
                "text": text,
                "xPt": round(group[0]["origin"][0], 2),
                "baselinePt": round(baseline, 2),
                "spans": [
                    {
                        "text": " ".join(s["text"].split()),
                        "xPt": round(s["origin"][0], 2),
                        "font": s["font"],
                        "sizePt": round(s["size"], 2),
                        "flags": s["flags"],
                        **(
                            {"baselineShiftPt": round(s["origin"][1] - baseline, 2)}
                            if abs(s["origin"][1] - baseline) > 0.01
                            else {}
                        ),
                    }
                    for s in group
                ],
            }
        )
    return lines


def extract_images(page: "fitz.Page") -> list[dict]:
    images = []
    for info in page.get_image_info():
        x0, y0, x1, y1 = info["bbox"]
        if x1 - x0 <= 0 or y1 - y0 <= 0:
            continue
        images.append(
            {
                "xPt": round(x0, 2),
                "yPt": round(y0, 2),
                "widthPt": round(x1 - x0, 2),
                "heightPt": round(y1 - y0, 2),
            }
        )
    images.sort(key=lambda item: (item["yPt"], item["xPt"]))
    return images


def extract(soffice: str, docx: Path, version: str, work: Path) -> dict:
    profile = work / "profile"
    pdf = to_pdf(soffice, docx, work, profile)
    document = fitz.open(pdf)
    pages = []
    for index, page in enumerate(document):
        page_data = {
            "number": index + 1,
            "widthPt": round(page.rect.width, 2),
            "heightPt": round(page.rect.height, 2),
            "lines": extract_lines(page),
        }
        images = extract_images(page)
        if images:
            page_data["images"] = images
        pages.append(page_data)
    return {
        "fixture": docx.name,
        "oracle": version,
        "fonts": ["Calibri"],
        "generatedBy": "scripts/reference/extract.py",
        "pages": pages,
    }


def main() -> None:
    soffice = find_soffice()
    version = oracle_version(soffice)
    print(f"oracle: {version} at {soffice}")
    OUT.mkdir(parents=True, exist_ok=True)
    fixtures = sorted(
        path
        for folder in FIXTURES.glob("phase-*")
        for path in folder.iterdir()
        if path.suffix.lower() in (".docx", ".doc")
    )
    if not fixtures:
        sys.exit("no fixtures found in fixtures/phase-*; run the generators first")
    with tempfile.TemporaryDirectory(prefix="opendoc-reference-") as tmp:
        work = Path(tmp)
        for docx in fixtures:
            data = extract(soffice, docx, version, work)
            target = OUT / (docx.stem + ".json")
            target.write_text(
                json.dumps(data, indent=2, ensure_ascii=False) + "\n",
                encoding="utf-8",
                newline="\n",
            )
            lines = sum(len(p["lines"]) for p in data["pages"])
            print(
                f"{target.relative_to(ROOT)}: {len(data['pages'])} pages, {lines} lines"
            )


if __name__ == "__main__":
    main()
