"""Render a DOCX file to per-page PNG images for Visual QA.

Converts the DOCX to PDF via LibreOffice (using an isolated temporary user
profile so parallel invocations never collide), then renders each page to PNG
via pdftoppm (Poppler).

Usage:
    python3 scripts/render_docx.py <input.docx> --output-dir <dir> [--dpi 150] [--keep-pdf]
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    from office.soffice import run_soffice
except ImportError:
    from scripts.office.soffice import run_soffice


def find_pdftoppm_binary() -> str:
    """Locate the pdftoppm binary from Poppler."""
    found = shutil.which("pdftoppm")
    if found:
        return found

    for candidate in (
        Path("/opt/homebrew/bin/pdftoppm"),
        Path("/usr/local/bin/pdftoppm"),
        Path("/usr/bin/pdftoppm"),
    ):
        if candidate.is_file():
            return str(candidate)

    raise FileNotFoundError(
        "pdftoppm (Poppler) was not found. Install Poppler:\n"
        "  - macOS:   brew install poppler\n"
        "  - Ubuntu:  sudo apt-get install -y poppler-utils\n"
        "  - Windows: install poppler and ensure pdftoppm.exe is on PATH"
    )


def _page_sort_key(path: Path) -> tuple[int, str]:
    m = re.search(r"-(\d+)\.png$", path.name)
    return (int(m.group(1)) if m else 0, path.name)


def render_docx(
    input_docx: str | Path,
    output_dir: str | Path,
    dpi: int = 150,
    keep_pdf: bool = False,
) -> list[Path]:
    """Convert *input_docx* to per-page PNG images in *output_dir* and return sorted paths."""
    input_path = Path(input_docx)
    if not input_path.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {input_path}")
    if input_path.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file, got: {input_path}")

    pdftoppm_bin = find_pdftoppm_binary()

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    for stale in out_dir.glob("page-*.png"):
        stale.unlink()

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        lo_profile = tmp_path / "lo_profile"
        lo_profile.mkdir(parents=True, exist_ok=True)

        pdf_dir = out_dir if keep_pdf else (tmp_path / "pdf")
        pdf_dir.mkdir(parents=True, exist_ok=True)

        lo_args = [
            "--headless",
            "--norestore",
            f"-env:UserInstallation={lo_profile.resolve().as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pdf_dir.resolve()),
            str(input_path.resolve()),
        ]
        try:
            lo_res = run_soffice(
                lo_args,
                capture_output=True,
                text=True,
                timeout=120,
            )
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(f"LibreOffice timed out converting {input_path} to PDF") from e

        expected_pdf = pdf_dir / f"{input_path.stem}.pdf"
        if not expected_pdf.exists():
            pdfs = list(pdf_dir.glob("*.pdf"))
            if pdfs:
                expected_pdf = pdfs[0]

        if lo_res.returncode != 0 or not expected_pdf.exists() or expected_pdf.stat().st_size == 0:
            raise RuntimeError(
                f"LibreOffice PDF conversion failed (rc={lo_res.returncode}).\n"
                f"stdout: {lo_res.stdout.strip()}\n"
                f"stderr: {lo_res.stderr.strip()}"
            )

        prefix = out_dir.resolve() / "page"
        try:
            ppm_res = subprocess.run(
                [pdftoppm_bin, "-png", "-r", str(dpi), str(expected_pdf), str(prefix)],
                capture_output=True,
                text=True,
                timeout=120,
            )
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(f"pdftoppm timed out rendering {expected_pdf}") from e

        pngs = sorted(out_dir.glob("page-*.png"), key=_page_sort_key)
        if ppm_res.returncode != 0 or not pngs:
            raise RuntimeError(
                f"pdftoppm PNG rendering failed (rc={ppm_res.returncode}).\n"
                f"stdout: {ppm_res.stdout.strip()}\n"
                f"stderr: {ppm_res.stderr.strip()}"
            )

        return pngs


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Render a DOCX document to PNG page images via LibreOffice + pdftoppm."
    )
    parser.add_argument("input_docx", help="Path to input .docx file")
    parser.add_argument(
        "--output-dir",
        required=True,
        help="Directory where page-*.png images (and optional PDF) are written",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=150,
        help="Rasterization DPI for pdftoppm (default: 150)",
    )
    parser.add_argument(
        "--keep-pdf",
        action="store_true",
        help="Retain the intermediate PDF inside --output-dir",
    )
    args = parser.parse_args()

    try:
        pngs = render_docx(
            args.input_docx,
            args.output_dir,
            dpi=args.dpi,
            keep_pdf=args.keep_pdf,
        )
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    for png in pngs:
        print(png)


if __name__ == "__main__":
    main()
