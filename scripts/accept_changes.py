"""Accept all tracked changes in a DOCX file.

Uses Microsoft Word / WPS COM on Windows when available (unless `--backend libreoffice`),
and falls back to LibreOffice (`soffice`) with an isolated per-invocation temporary profile
across macOS, Linux, and Windows.
"""

from __future__ import annotations

import argparse
import logging
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    from office.office_backend import BACKEND_CHOICES, accept_changes_com, resolve_backend_order
    from office.soffice import find_soffice_binary, get_soffice_env
except ImportError:
    from scripts.office.office_backend import BACKEND_CHOICES, accept_changes_com, resolve_backend_order
    from scripts.office.soffice import find_soffice_binary, get_soffice_env

logger = logging.getLogger(__name__)

ACCEPT_CHANGES_MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub AcceptAllTrackedChanges()
        Dim document As Object
        Dim dispatcher As Object

        document = ThisComponent.CurrentController.Frame
        dispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

        dispatcher.executeDispatch(document, ".uno:AcceptAllTrackedChanges", "", 0, Array())
        ThisComponent.store()
        ThisComponent.close(True)
    End Sub
</script:module>"""


def accept_changes(
    input_file: str,
    output_file: str,
    backend: str = "auto",
) -> tuple[None, str]:
    input_path = Path(input_file)
    output_path = Path(output_file)

    if not input_path.exists():
        return None, f"Error: Input file not found: {input_file}"

    if input_path.suffix.lower() != ".docx":
        return None, f"Error: Input file is not a DOCX file: {input_file}"

    try:
        order = resolve_backend_order(backend)
    except Exception as e:
        return None, f"Error: {e}"

    if sys.platform == "win32" and any(b in ("word", "wps") for b in order):
        try:
            used_com = accept_changes_com(input_path, output_path, backend=backend)
        except Exception as e:
            return None, f"Error: {e}"
        if used_com:
            return (
                None,
                f"Successfully accepted all tracked changes ({used_com}): {input_file} -> {output_file}",
            )

    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(input_path, output_path)
    except Exception as e:
        return None, f"Error: Failed to copy input file to output location: {e}"

    try:
        soffice_bin = find_soffice_binary()
    except FileNotFoundError as e:
        return None, f"Error: {e}"

    with tempfile.TemporaryDirectory(prefix="lo-accept-") as tmp_dir:
        profile_dir = Path(tmp_dir) / "lo_profile"
        profile_dir.mkdir(parents=True, exist_ok=True)
        profile_uri = profile_dir.resolve().as_uri()

        if not _setup_libreoffice_macro(soffice_bin, profile_dir, profile_uri):
            return None, "Error: Failed to setup LibreOffice macro"

        cmd = [
            soffice_bin,
            "--headless",
            f"-env:UserInstallation={profile_uri}",
            "--norestore",
            "vnd.sun.star.script:Standard.Module1.AcceptAllTrackedChanges?language=Basic&location=application",
            str(output_path.resolve()),
        ]

        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=30,
                check=False,
                env=get_soffice_env(),
            )
        except subprocess.TimeoutExpired:
            return (
                None,
                f"Error: LibreOffice timed out accepting tracked changes on {input_file}",
            )

    if result.returncode != 0:
        return None, f"Error: LibreOffice failed: {result.stderr}"

    return (
        None,
        f"Successfully accepted all tracked changes: {input_file} -> {output_file}",
    )


def _setup_libreoffice_macro(soffice_bin: str, profile_dir: Path, profile_uri: str) -> bool:
    macro_dir = profile_dir / "user" / "basic" / "Standard"
    macro_file = macro_dir / "Module1.xba"

    if macro_file.exists() and "AcceptAllTrackedChanges" in macro_file.read_text(encoding="utf-8", errors="ignore"):
        return True

    if not macro_dir.exists():
        try:
            subprocess.run(
                [
                    soffice_bin,
                    "--headless",
                    f"-env:UserInstallation={profile_uri}",
                    "--terminate_after_init",
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=10,
                check=False,
                env=get_soffice_env(),
            )
        except subprocess.TimeoutExpired as e:
            logger.warning(f"LibreOffice init timed out during macro setup: {e}")
        macro_dir.mkdir(parents=True, exist_ok=True)

    try:
        macro_file.write_text(ACCEPT_CHANGES_MACRO, encoding="utf-8")
        return True
    except Exception as e:
        logger.warning(f"Failed to setup LibreOffice macro: {e}")
        return False


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Accept all tracked changes in a DOCX file"
    )
    parser.add_argument("input_file", help="Input DOCX file with tracked changes")
    parser.add_argument(
        "output_file", help="Output DOCX file (clean, no tracked changes)"
    )
    parser.add_argument(
        "--backend",
        choices=BACKEND_CHOICES,
        default="auto",
        help="Office backend (default: auto = Word/WPS COM -> LibreOffice on Windows; LibreOffice on macOS/Linux)",
    )
    args = parser.parse_args()

    _, message = accept_changes(args.input_file, args.output_file, backend=args.backend)
    print(message)

    if "Error" in message:
        raise SystemExit(1)
