"""Generate the Phase 90 legacy keep and contextual fixtures in this folder.

Converts the deterministic Phase 50 and Phase 51 OOXML fixtures through the
local LibreOffice 26.8.3.1 MS Word 97 export. Only the Python standard library
is used. Run from the repository root:

    python fixtures/phase-90/generate.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SOURCE = HERE.parent
WINDOWS_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")

SOURCES = [
    (
        "phase-50",
        "keep-with-next-and-lines.docx",
        "legacy-keep-with-next-and-lines.doc",
    ),
    ("phase-51", "contextual-spacing.docx", "legacy-contextual-spacing.doc"),
]


def find_soffice() -> str:
    for name in ("soffice.com", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    if WINDOWS_SOFFICE.exists():
        return str(WINDOWS_SOFFICE)
    raise SystemExit("LibreOffice (soffice) is not installed or not on PATH")


def main() -> None:
    soffice = find_soffice()
    inputs = [SOURCE / folder / name for folder, name, _ in SOURCES]
    with tempfile.TemporaryDirectory(prefix="opendoc-phase-90-") as tmp:
        profile = Path(tmp) / "profile"
        result = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--convert-to",
                "doc",
                "--outdir",
                str(HERE),
                *(str(path) for path in inputs),
            ],
            capture_output=True,
            text=True,
            timeout=300,
        )
        if result.returncode != 0:
            raise SystemExit(f"LibreOffice failed: {result.stdout}\n{result.stderr}")
    for source, (_, _, output) in zip(inputs, SOURCES):
        produced = HERE / f"{source.stem}.doc"
        target = HERE / output
        if not produced.exists():
            raise SystemExit(f"LibreOffice did not write {produced}")
        produced.replace(target)
        print(f"{target.name}  {target.stat().st_size} bytes")


if __name__ == "__main__":
    main()
