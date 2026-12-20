#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zero-dependency Windows .ppt/.pptx -> PDF converter for ppt-to-starnote-notes v4.5.
Fallback chain:
1. PowerShell COM `PowerPoint.Application` (Microsoft Office PowerPoint)
2. PowerShell COM `KWPP.Application` (WPS Office Presentation)
3. `soffice --headless --convert-to pdf` (LibreOffice)
"""

from __future__ import annotations

import base64
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import List, Sequence, Tuple


_PS_COM_TEMPLATE = r"""
$ErrorActionPreference = 'Stop'
$src = $env:STARNOTE_PPT_SRC
$dst = $env:STARNOTE_PPT_DST
$progId = $env:STARNOTE_PPT_PROGID

$app = $null
$pres = $null
try {
    $app = New-Object -ComObject $progId
    try { $app.Visible = 1 } catch {}
    $pres = $app.Presentations.Open($src, -1, 0, 0)
    # 32 = ppSaveAsPDF
    $pres.SaveAs($dst, 32)
} finally {
    if ($pres -ne $null) {
        try { $pres.Close() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null } catch {}
    }
    if ($app -ne $null) {
        try { $app.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def _run_ps_com_convert(src: Path, dst: Path, prog_id: str, timeout: int = 180) -> Tuple[bool, str]:
    if sys.platform != "win32":
        return False, "COM conversion is Windows-only"
    ps_exe = shutil.which("powershell.exe") or shutil.which("powershell")
    if not ps_exe:
        return False, "powershell.exe not found"

    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        try:
            dst.unlink()
        except OSError:
            pass

    encoded = base64.b64encode(_PS_COM_TEMPLATE.encode("utf-16-le")).decode("ascii")
    env = os.environ.copy()
    env["STARNOTE_PPT_SRC"] = str(src.resolve())
    env["STARNOTE_PPT_DST"] = str(dst.resolve())
    env["STARNOTE_PPT_PROGID"] = prog_id

    try:
        res = subprocess.run(
            [ps_exe, "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        return False, f"{prog_id} timed out after {timeout}s"
    except Exception as exc:
        return False, f"{prog_id} spawn failed: {exc}"

    if res.returncode == 0 and dst.exists() and dst.stat().st_size > 0:
        return True, prog_id
    err_msg = (res.stderr or res.stdout or "").strip()[:240]
    return False, f"{prog_id} failed (rc={res.returncode}): {err_msg}"


def _run_soffice_convert(src: Path, dst: Path, timeout: int = 180) -> Tuple[bool, str]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        for cand in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if os.path.exists(cand):
                soffice = cand
                break
    if not soffice:
        return False, "soffice not found"

    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(dst.parent.resolve()), str(src.resolve())],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        return False, f"soffice timed out after {timeout}s"
    except Exception as exc:
        return False, f"soffice spawn failed: {exc}"

    produced = dst.parent / f"{src.stem}.pdf"
    if res.returncode == 0 and produced.exists() and produced.stat().st_size > 0:
        if produced.resolve() != dst.resolve():
            os.replace(str(produced), str(dst))
        return True, "soffice"
    err_msg = (res.stderr or res.stdout or "").strip()[:240]
    return False, f"soffice failed (rc={res.returncode}): {err_msg}"


def convert_ppt_to_pdf(src: Path, dst: Path, *, force: bool = False, timeout: int = 180) -> Tuple[Optional[Path], str]:
    """
    Convert a single .ppt/.pptx file to PDF using PowerPoint COM -> WPS COM -> soffice.
    Returns `(pdf_path, engine_or_status)` or `(None, error_message)`.
    """
    src = Path(src).resolve()
    dst = Path(dst).resolve()
    if not src.exists():
        return None, f"Source file not found: {src}"

    if not force and dst.exists() and dst.stat().st_size > 0 and dst.stat().st_mtime >= src.stat().st_mtime:
        return dst, "cached"

    errors: List[str] = []
    if sys.platform == "win32":
        for prog_id in ("PowerPoint.Application", "KWPP.Application"):
            ok, msg = _run_ps_com_convert(src, dst, prog_id, timeout=timeout)
            if ok:
                return dst, msg
            errors.append(msg)

    ok, msg = _run_soffice_convert(src, dst, timeout=timeout)
    if ok:
        return dst, msg
    errors.append(msg)
    return None, " | ".join(errors)


def convert_ppts_to_pdf(
    ppt_files: Sequence[Path],
    workspace: Path,
    out_root: Path,
    *,
    force: bool = False,
    timeout: int = 180,
) -> Tuple[List[Path], List[Tuple[Path, str]]]:
    """
    Batch convert .ppt/.pptx files into `out_root` preserving relative subpaths.
    Returns `(converted_pdfs, failures)`.
    """
    ws = workspace.resolve()
    out_root = out_root.resolve()
    converted: List[Path] = []
    failures: List[Tuple[Path, str]] = []

    for ppt in ppt_files:
        try:
            rel = ppt.resolve().relative_to(ws)
        except ValueError:
            rel = Path(ppt.name)
        target = (out_root / rel).with_suffix(".pdf")
        pdf_path, info = convert_ppt_to_pdf(ppt, target, force=force, timeout=timeout)
        if pdf_path is not None:
            converted.append(pdf_path)
            print(f"[PPT->PDF] {rel.as_posix()} -> {target.name} ({info})")
        else:
            failures.append((ppt, info))
            print(f"[WARN] PPT 转 PDF 失败: {rel.as_posix()} -> {info}", file=sys.stderr)
    return converted, failures
