"""Cross-platform Office document conversion and COM automation backend.

Routes `.doc/.dot -> .docx`, `.docx -> .pdf`, and tracked-change acceptance
across:
  - Windows (`win32`): Microsoft Word COM -> WPS Office COM -> LibreOffice
  - macOS / Linux: LibreOffice (`soffice.py`)

Override backend selection via CLI `--backend` or `DOCX_OFFICE_BACKEND`
(`auto`, `word`, `wps`, `libreoffice`).
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    from .soffice import run_soffice
except ImportError:
    from scripts.office.soffice import run_soffice

BACKEND_CHOICES = ("auto", "word", "wps", "libreoffice")
WORD_PROG_IDS = ("Word.Application",)
WPS_PROG_IDS = ("KWPS.Application", "Kwps.Application")

_PS_COM_SCRIPT = r"""
param(
    [Parameter(Mandatory=$true)][string]$ProgId,
    [Parameter(Mandatory=$true)][string]$Operation,
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [Parameter(Mandatory=$false)][string]$UpdateFields = "1"
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

# Remove Mark-of-the-Web (Zone.Identifier) on the temp copy so Protected View does not stall headless COM.
Unblock-File -LiteralPath $InputPath -ErrorAction SilentlyContinue

$app = $null
$doc = $null
try {
    $app = New-Object -ComObject $ProgId
    try { $app.Visible = $false } catch {}
    try { $app.DisplayAlerts = 0 } catch {}
    try { $app.AutomationSecurity = 3 } catch {}

    try {
        $doc = $app.Documents.OpenNoRepairDialog($InputPath, $false, $true, $false)
    } catch {
        $doc = $app.Documents.Open($InputPath, $false, $true)
    }

    if ($Operation -eq "doc_to_docx") {
        try {
            $doc.SaveAs2($OutputPath, 12)
        } catch {
            $doc.SaveAs($OutputPath, 12)
        }
    } elseif ($Operation -eq "docx_to_pdf") {
        if ($UpdateFields -eq "1") {
            try { $doc.Fields.Update() | Out-Null } catch {}
            try {
                foreach ($toc in $doc.TablesOfContents) {
                    $toc.Update()
                }
            } catch {}
        }
        try {
            $doc.ExportAsFixedFormat($OutputPath, 17)
        } catch {
            try {
                $doc.SaveAs2($OutputPath, 17)
            } catch {
                $doc.SaveAs($OutputPath, 17)
            }
        }
    } elseif ($Operation -eq "accept_changes") {
        $doc.AcceptAllRevisions()
        try {
            $doc.SaveAs2($OutputPath, 12)
        } catch {
            $doc.SaveAs($OutputPath, 12)
        }
    } else {
        throw "Unsupported COM operation: $Operation"
    }
} finally {
    if ($null -ne $doc) {
        try { $doc.Close(0) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
    }
    if ($null -ne $app) {
        try { $app.Quit(0) } catch { try { $app.Quit() } catch {} }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def resolve_backend_order(
    backend: str | None = None,
    platform: str | None = None,
) -> list[str]:
    """Return ordered list of backends to attempt for the given mode and platform."""
    raw = (
        backend
        if backend is not None
        else os.environ.get("DOCX_OFFICE_BACKEND", "auto")
    ).strip().lower() or "auto"

    if raw not in BACKEND_CHOICES:
        raise ValueError(
            f"Unsupported office backend {raw!r}; expected one of: {', '.join(BACKEND_CHOICES)}"
        )

    plat = platform or sys.platform
    if raw == "auto":
        if plat == "win32":
            return ["word", "wps", "libreoffice"]
        return ["libreoffice"]

    if raw in ("word", "wps") and plat != "win32":
        raise RuntimeError(
            f"Backend {raw!r} uses Windows COM automation and is only supported on Windows (current: {plat})."
        )

    return [raw]


def find_registered_com_progid(prog_ids: tuple[str, ...]) -> str | None:
    """Return the first registered Windows COM ProgID without launching any app."""
    if sys.platform != "win32":
        return None
    import winreg

    for prog_id in prog_ids:
        for subkey in (f"{prog_id}\\CLSID", prog_id):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, subkey):
                    return prog_id
            except OSError:
                continue
    return None


def find_powershell_binary() -> str | None:
    """Locate Windows PowerShell (or pwsh) on Windows."""
    if sys.platform != "win32":
        return None
    for name in ("powershell.exe", "powershell", "pwsh.exe", "pwsh"):
        found = shutil.which(name)
        if found:
            return found

    sys_ps = (
        Path(os.environ.get("SystemRoot", r"C:\Windows"))
        / "System32"
        / "WindowsPowerShell"
        / "v1.0"
        / "powershell.exe"
    )
    if sys_ps.is_file():
        return str(sys_ps)
    return None


def _run_windows_com_operation(
    operation: str,
    prog_id: str,
    input_path: Path,
    output_path: Path,
    update_fields: bool = True,
    timeout: int = 120,
) -> None:
    ps_bin = find_powershell_binary()
    if not ps_bin:
        raise RuntimeError("PowerShell executable not found on Windows.")

    output_path.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="docx-com-") as tmp_dir:
        tmp_path = Path(tmp_dir)
        staged_input = tmp_path / f"input{input_path.suffix}"
        staged_output = tmp_path / f"output{output_path.suffix}"
        shutil.copy2(input_path, staged_input)

        ps1_path = tmp_path / "com_worker.ps1"
        ps1_path.write_text(_PS_COM_SCRIPT, encoding="utf-8-sig")

        cmd = [
            ps_bin,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ps1_path),
            prog_id,
            operation,
            str(staged_input.resolve()),
            str(staged_output.resolve()),
            "1" if update_fields else "0",
        ]
        try:
            res = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(
                f"Windows COM ({prog_id}) timed out after {timeout}s during {operation}."
            ) from e

        if res.returncode != 0 or not staged_output.is_file() or staged_output.stat().st_size == 0:
            detail = (res.stderr or res.stdout or "").strip()
            raise RuntimeError(
                f"Windows COM ({prog_id}) {operation} failed (rc={res.returncode}): {detail}"
            )

        shutil.copy2(staged_output, output_path)


def _run_libreoffice_convert(
    input_path: Path,
    output_path: Path,
    target_ext: str,
    timeout: int = 120,
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo-conv-") as tmp_dir:
        tmp_path = Path(tmp_dir)
        lo_profile = tmp_path / "lo_profile"
        out_dir = tmp_path / "out"
        lo_profile.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        args = [
            "--headless",
            "--norestore",
            f"-env:UserInstallation={lo_profile.resolve().as_uri()}",
            "--convert-to",
            target_ext,
            "--outdir",
            str(out_dir.resolve()),
            str(input_path.resolve()),
        ]
        try:
            res = run_soffice(
                args,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(
                f"LibreOffice timed out after {timeout}s converting {input_path} to {target_ext}."
            ) from e

        expected = out_dir / f"{input_path.stem}.{target_ext}"
        if not expected.is_file():
            candidates = sorted(out_dir.glob(f"*.{target_ext}"))
            if candidates:
                expected = candidates[0]

        if res.returncode != 0 or not expected.is_file() or expected.stat().st_size == 0:
            detail = (res.stderr or res.stdout or "").strip()
            raise RuntimeError(
                f"LibreOffice {target_ext} conversion failed (rc={res.returncode}): {detail}"
            )

        shutil.copy2(expected, output_path)


def _format_exhausted_error(task_desc: str, errors: list[str]) -> RuntimeError:
    joined = "\n  - ".join(errors)
    install_hint = (
        "Install one of the supported Office backends:\n"
        "  - Windows: Microsoft Word / WPS Office (COM), or `winget install TheDocumentFoundation.LibreOffice`\n"
        "  - macOS:   `brew install --cask libreoffice`\n"
        "  - Ubuntu:  `sudo apt-get install -y libreoffice`"
    )
    return RuntimeError(
        f"Failed to {task_desc} across all configured backends:\n  - {joined}\n{install_hint}"
    )


def convert_to_docx(
    input_path: str | Path,
    output_docx: str | Path,
    backend: str | None = None,
    timeout: int = 120,
) -> str:
    """Convert a legacy .doc/.dot file to .docx and return the backend name used."""
    src = Path(input_path)
    dst = Path(output_docx)
    if not src.is_file():
        raise FileNotFoundError(f"Input document not found: {src}")

    errors: list[str] = []
    for name in resolve_backend_order(backend):
        try:
            if name == "word":
                prog_id = find_registered_com_progid(WORD_PROG_IDS)
                if not prog_id:
                    raise RuntimeError("Microsoft Word COM ProgID not registered.")
                _run_windows_com_operation("doc_to_docx", prog_id, src, dst, timeout=timeout)
                return "word"
            if name == "wps":
                prog_id = find_registered_com_progid(WPS_PROG_IDS)
                if not prog_id:
                    raise RuntimeError("WPS Writer COM ProgID not registered.")
                _run_windows_com_operation("doc_to_docx", prog_id, src, dst, timeout=timeout)
                return "wps"
            if name == "libreoffice":
                _run_libreoffice_convert(src, dst, "docx", timeout=timeout)
                return "libreoffice"
        except Exception as exc:
            errors.append(f"{name}: {exc}")

    raise _format_exhausted_error(f"convert {src.name} to .docx", errors)


def convert_to_pdf(
    input_docx: str | Path,
    output_pdf: str | Path,
    backend: str | None = None,
    update_fields: bool = True,
    timeout: int = 120,
) -> str:
    """Convert a .docx file to PDF without modifying the source .docx; return backend used."""
    src = Path(input_docx)
    dst = Path(output_pdf)
    if not src.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {src}")

    errors: list[str] = []
    for name in resolve_backend_order(backend):
        try:
            if name == "word":
                prog_id = find_registered_com_progid(WORD_PROG_IDS)
                if not prog_id:
                    raise RuntimeError("Microsoft Word COM ProgID not registered.")
                _run_windows_com_operation(
                    "docx_to_pdf",
                    prog_id,
                    src,
                    dst,
                    update_fields=update_fields,
                    timeout=timeout,
                )
                return "word"
            if name == "wps":
                prog_id = find_registered_com_progid(WPS_PROG_IDS)
                if not prog_id:
                    raise RuntimeError("WPS Writer COM ProgID not registered.")
                _run_windows_com_operation(
                    "docx_to_pdf",
                    prog_id,
                    src,
                    dst,
                    update_fields=update_fields,
                    timeout=timeout,
                )
                return "wps"
            if name == "libreoffice":
                _run_libreoffice_convert(src, dst, "pdf", timeout=timeout)
                return "libreoffice"
        except Exception as exc:
            errors.append(f"{name}: {exc}")

    raise _format_exhausted_error(f"convert {src.name} to PDF", errors)


def accept_changes_com(
    input_docx: str | Path,
    output_docx: str | Path,
    backend: str | None = None,
    timeout: int = 60,
) -> str | None:
    """Try accepting all tracked changes via Windows Word/WPS COM.

    Returns the backend name if succeeded, or None in `auto` mode when no COM backend
    succeeded (allowing callers to fall back to LibreOffice macros). Raises immediately
    if `--backend word` or `--backend wps` was explicitly requested and failed.
    """
    src = Path(input_docx)
    dst = Path(output_docx)
    order = resolve_backend_order(backend)
    explicit = (backend or os.environ.get("DOCX_OFFICE_BACKEND", "auto")).strip().lower() in ("word", "wps")

    errors: list[str] = []
    for name in order:
        if name not in ("word", "wps"):
            continue
        prog_ids = WORD_PROG_IDS if name == "word" else WPS_PROG_IDS
        try:
            prog_id = find_registered_com_progid(prog_ids)
            if not prog_id:
                raise RuntimeError(f"{name} COM ProgID not registered.")
            _run_windows_com_operation("accept_changes", prog_id, src, dst, timeout=timeout)
            return name
        except Exception as exc:
            errors.append(f"{name}: {exc}")

    if explicit:
        raise _format_exhausted_error(f"accept tracked changes in {src.name}", errors)
    return None
