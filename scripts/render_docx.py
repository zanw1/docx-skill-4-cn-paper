"""Render a DOCX file to per-page PNG images for Visual QA.

Converts the DOCX to PDF via the cross-platform Office backend (on Windows:
Microsoft Word COM -> WPS COM -> LibreOffice; on macOS/Linux: LibreOffice),
then renders each PDF page to PNG via Poppler (`pdftoppm`) or `pypdfium2` + `Pillow`.

Usage:
    python scripts/render_docx.py <input.docx> --output-dir <dir> [--dpi 150] [--keep-pdf]
      [--backend auto|word|wps|libreoffice] [--pdf-renderer auto|pdftoppm|pypdfium2]
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    from office.office_backend import BACKEND_CHOICES, convert_to_pdf
except ImportError:
    from scripts.office.office_backend import BACKEND_CHOICES, convert_to_pdf

PDF_RENDERER_CHOICES = ("auto", "pdftoppm", "pypdfium2")

_PYPDFIUM2_SNIPPET = r"""
import sys
from pathlib import Path
import pypdfium2

pdf_path = Path(sys.argv[1])
out_dir = Path(sys.argv[2])
dpi = int(sys.argv[3])

pdf = pypdfium2.PdfDocument(str(pdf_path))
try:
    total = len(pdf)
    pad = max(2, len(str(total)))
    scale = dpi / 72.0
    for idx in range(total):
        page = pdf[idx]
        try:
            bitmap = page.render(scale=scale)
            try:
                img = bitmap.to_pil()
                img.save(out_dir / f"page-{idx + 1:0{pad}d}.png")
            finally:
                bitmap.close()
        finally:
            page.close()
finally:
    pdf.close()
"""


def find_pdftoppm_binary() -> str:
    """Locate the pdftoppm binary from Poppler across macOS, Linux, and Windows."""
    env_bin = os.environ.get("PDFTOPPM_BIN", "").strip()
    if env_bin:
        resolved = shutil.which(env_bin)
        if resolved:
            return resolved
        if Path(env_bin).is_file():
            return str(Path(env_bin))
        raise FileNotFoundError(
            f"PDFTOPPM_BIN={env_bin!r} does not point to an executable pdftoppm binary."
        )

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

    if sys.platform == "win32":
        win_candidates: list[Path] = []
        local_app_data = os.environ.get("LOCALAPPDATA")
        user_profile = os.environ.get("USERPROFILE")
        if local_app_data:
            lad = Path(local_app_data)
            win_candidates.append(lad / "Microsoft" / "WinGet" / "Links" / "pdftoppm.exe")
            pkg_root = lad / "Microsoft" / "WinGet" / "Packages"
            if pkg_root.is_dir():
                win_candidates.extend(sorted(pkg_root.glob("*Poppler*/**/pdftoppm.exe")))
        if user_profile:
            win_candidates.append(Path(user_profile) / "scoop" / "shims" / "pdftoppm.exe")
        for base_env in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
            base_val = os.environ.get(base_env)
            if base_val:
                win_candidates.extend(sorted(Path(base_val).glob("poppler*/Library/bin/pdftoppm.exe")))
        win_candidates.extend(sorted(Path("C:/").glob("poppler*/Library/bin/pdftoppm.exe")))

        for candidate in win_candidates:
            if candidate.is_file():
                return str(candidate)

    raise FileNotFoundError(
        "pdftoppm (Poppler) was not found. Install Poppler or use pypdfium2:\n"
        "  - macOS:   brew install poppler\n"
        "  - Ubuntu:  sudo apt-get install -y poppler-utils\n"
        "  - Windows: winget install --id oschwartz10612.Poppler -e\n"
        "  - Python:  pip install pypdfium2 pillow"
    )


def _page_sort_key(path: Path) -> tuple[int, str]:
    m = re.search(r"-(\d+)\.png$", path.name)
    return (int(m.group(1)) if m else 0, path.name)


def _render_pdf_with_pdftoppm(pdf_path: Path, out_dir: Path, dpi: int) -> list[Path]:
    pdftoppm_bin = find_pdftoppm_binary()
    prefix = out_dir.resolve() / "page"
    try:
        ppm_res = subprocess.run(
            [pdftoppm_bin, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
        )
    except subprocess.TimeoutExpired as e:
        raise RuntimeError(f"pdftoppm timed out rendering {pdf_path}") from e

    pngs = sorted(out_dir.glob("page-*.png"), key=_page_sort_key)
    if ppm_res.returncode != 0 or not pngs:
        raise RuntimeError(
            f"pdftoppm PNG rendering failed (rc={ppm_res.returncode}).\n"
            f"stdout: {ppm_res.stdout.strip()}\n"
            f"stderr: {ppm_res.stderr.strip()}"
        )
    return pngs


def _render_pdf_with_pypdfium2(pdf_path: Path, out_dir: Path, dpi: int) -> list[Path]:
    try:
        import pypdfium2  # type: ignore
        from PIL import Image  # type: ignore  # noqa: F401

        pdf = pypdfium2.PdfDocument(str(pdf_path))
        try:
            total = len(pdf)
            pad = max(2, len(str(total)))
            scale = dpi / 72.0
            for idx in range(total):
                page = pdf[idx]
                try:
                    bitmap = page.render(scale=scale)
                    try:
                        img = bitmap.to_pil()
                        img.save(out_dir / f"page-{idx + 1:0{pad}d}.png")
                    finally:
                        bitmap.close()
                finally:
                    page.close()
        finally:
            pdf.close()
    except ImportError as imp_err:
        uv_bin = None if os.environ.get("DOCX_DISABLE_UV") == "1" else shutil.which("uv")
        if not uv_bin:
            raise FileNotFoundError(
                "Neither pdftoppm (Poppler) nor pypdfium2+pillow (or uv) is available.\n"
                "Install one of:\n"
                "  - pip install pypdfium2 pillow\n"
                "  - Windows: winget install --id oschwartz10612.Poppler -e\n"
                "  - macOS:   brew install poppler\n"
                "  - Ubuntu:  sudo apt-get install -y poppler-utils"
            ) from imp_err
        try:
            res = subprocess.run(
                [
                    uv_bin,
                    "run",
                    "--with",
                    "pypdfium2",
                    "--with",
                    "pillow",
                    "python",
                    "-c",
                    _PYPDFIUM2_SNIPPET,
                    str(pdf_path),
                    str(out_dir),
                    str(dpi),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=180,
            )
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(f"uv/pypdfium2 timed out rendering {pdf_path}") from e
        if res.returncode != 0:
            detail = (res.stderr or res.stdout or "").strip()
            raise RuntimeError(f"pypdfium2 PNG rendering failed (rc={res.returncode}): {detail}")

    pngs = sorted(out_dir.glob("page-*.png"), key=_page_sort_key)
    if not pngs:
        raise RuntimeError(f"pypdfium2 produced no PNG pages for {pdf_path}")
    return pngs


def render_docx(
    input_docx: str | Path,
    output_dir: str | Path,
    dpi: int = 150,
    keep_pdf: bool = False,
    backend: str = "auto",
    pdf_renderer: str = "auto",
) -> list[Path]:
    """Convert *input_docx* to per-page PNG images in *output_dir* and return sorted paths."""
    input_path = Path(input_docx)
    if not input_path.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {input_path}")
    if input_path.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file, got: {input_path}")
    if pdf_renderer not in PDF_RENDERER_CHOICES:
        raise ValueError(
            f"Unsupported pdf_renderer {pdf_renderer!r}; expected one of {', '.join(PDF_RENDERER_CHOICES)}"
        )

    if pdf_renderer == "pdftoppm":
        # Fail fast before launching Office conversion when pdftoppm is explicitly required.
        find_pdftoppm_binary()

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    for stale in out_dir.glob("page-*.png"):
        stale.unlink()

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        pdf_dir = out_dir if keep_pdf else (tmp_path / "pdf")
        pdf_dir.mkdir(parents=True, exist_ok=True)
        expected_pdf = pdf_dir / f"{input_path.stem}.pdf"

        used_backend = convert_to_pdf(
            input_path,
            expected_pdf,
            backend=backend,
            update_fields=True,
            timeout=120,
        )

        if pdf_renderer == "pdftoppm":
            pngs = _render_pdf_with_pdftoppm(expected_pdf, out_dir, dpi)
            used_renderer = "pdftoppm"
        elif pdf_renderer == "pypdfium2":
            pngs = _render_pdf_with_pypdfium2(expected_pdf, out_dir, dpi)
            used_renderer = "pypdfium2"
        else:
            try:
                find_pdftoppm_binary()
            except FileNotFoundError:
                pngs = _render_pdf_with_pypdfium2(expected_pdf, out_dir, dpi)
                used_renderer = "pypdfium2"
            else:
                pngs = _render_pdf_with_pdftoppm(expected_pdf, out_dir, dpi)
                used_renderer = "pdftoppm"

        print(
            f"[render_docx] backend={used_backend} pdf_renderer={used_renderer} pages={len(pngs)}",
            file=sys.stderr,
        )
        return pngs


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Render a DOCX document to PNG page images via Word/WPS COM or LibreOffice + Poppler/pypdfium2."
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
        help="Rasterization DPI for PNG rendering (default: 150)",
    )
    parser.add_argument(
        "--keep-pdf",
        action="store_true",
        help="Retain the intermediate PDF inside --output-dir",
    )
    parser.add_argument(
        "--backend",
        choices=BACKEND_CHOICES,
        default="auto",
        help="DOCX->PDF backend (default: auto = Word COM -> WPS COM -> LibreOffice on Windows; LibreOffice on macOS/Linux)",
    )
    parser.add_argument(
        "--pdf-renderer",
        choices=PDF_RENDERER_CHOICES,
        default="auto",
        help="PDF->PNG rasterizer (default: auto = pdftoppm -> pypdfium2 fallback)",
    )
    args = parser.parse_args()

    try:
        pngs = render_docx(
            args.input_docx,
            args.output_dir,
            dpi=args.dpi,
            keep_pdf=args.keep_pdf,
            backend=args.backend,
            pdf_renderer=args.pdf_renderer,
        )
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    for png in pngs:
        print(png)


if __name__ == "__main__":
    main()
