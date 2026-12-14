"""Cross-platform PPTX Visual QA renderer (PPTX -> PDF -> per-slide PNG via PyMuPDF).

Uses Microsoft PowerPoint COM on Windows when installed (pixel-exact Office rendering),
and falls back cleanly to LibreOffice (`soffice --headless --convert-to pdf`) on macOS/Linux
or Windows machines without PowerPoint Desktop.
"""

from __future__ import annotations

import argparse
import pathlib
import shutil
import subprocess
import sys
import tempfile


def _find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    win_candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for cand in win_candidates:
        if pathlib.Path(cand).exists():
            return cand
    return None


def export_pptx_to_pdf(pptx_path: pathlib.Path, pdf_path: pathlib.Path) -> str:
    pptx_abs = pptx_path.resolve()
    pdf_abs = pdf_path.resolve()
    pdf_abs.parent.mkdir(parents=True, exist_ok=True)
    if pdf_abs.exists():
        pdf_abs.unlink()

    if sys.platform == "win32" and (shutil.which("powershell") or shutil.which("pwsh")):
        shell_exe = shutil.which("powershell") or shutil.which("pwsh") or "powershell"
        ps_body = f"""
$ErrorActionPreference = "Stop"
$ppt = "{str(pptx_abs).replace('"', '`"')}"
$pdf = "{str(pdf_abs).replace('"', '`"')}"
$app = $null
$pres = $null
try {{
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($ppt, $true, $false, $false)
    $pres.SaveAs($pdf, 32)
}} finally {{
    if ($pres -ne $null) {{ $pres.Close(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null }}
    if ($app -ne $null) {{ $app.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
"""
        with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as tf:
            tf.write(ps_body)
            ps_file = pathlib.Path(tf.name)
        try:
            res = subprocess.run(
                [shell_exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_file)],
                capture_output=True,
                text=True,
                check=False,
            )
            if res.returncode == 0 and pdf_abs.exists():
                return "powerpoint_com"
        finally:
            ps_file.unlink(missing_ok=True)

    soffice = _find_soffice()
    if soffice:
        tmp_out = pdf_abs.parent
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_out), str(pptx_abs)],
            capture_output=True,
            text=True,
            check=False,
        )
        default_pdf = tmp_out / f"{pptx_abs.stem}.pdf"
        if res.returncode == 0 and default_pdf.exists():
            if default_pdf != pdf_abs:
                shutil.move(str(default_pdf), str(pdf_abs))
            return "libreoffice"

    raise RuntimeError(
        "Unable to export PPTX to PDF for visual QA: neither Microsoft PowerPoint COM nor LibreOffice (`soffice`) was found."
    )


def render_pdf_to_pngs(pdf_path: pathlib.Path, out_dir: pathlib.Path, dpi: int = 180) -> list[pathlib.Path]:
    import pymupdf

    out_dir.mkdir(parents=True, exist_ok=True)
    for old_png in out_dir.glob("sl_*.png"):
        old_png.unlink()

    doc = pymupdf.open(str(pdf_path))
    zoom = dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)
    outputs: list[pathlib.Path] = []
    try:
        for idx, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_png = out_dir / f"sl_{idx:02d}.png"
            pix.save(str(out_png))
            outputs.append(out_png)
    finally:
        doc.close()
    return outputs


def render_pptx_qa(pptx_path: pathlib.Path, out_dir: pathlib.Path, dpi: int = 180, keep_pdf: bool = False) -> list[pathlib.Path]:
    pdf_path = out_dir / f"{pptx_path.stem}_qa.pdf"
    backend = export_pptx_to_pdf(pptx_path, pdf_path)
    pngs = render_pdf_to_pngs(pdf_path, out_dir, dpi=dpi)
    if not keep_pdf and pdf_path.exists():
        pdf_path.unlink()
    print(f"[OK] Rendered {len(pngs)} slide PNGs via {backend} into {out_dir}")
    for p in pngs:
        print(f"     - {p.name}")
    return pngs


def main() -> None:
    parser = argparse.ArgumentParser(description="Render PPTX slides to PNG images for mandatory visual QA.")
    parser.add_argument("pptx", type=pathlib.Path, help="Input PPTX file")
    parser.add_argument("--out-dir", type=pathlib.Path, default=pathlib.Path("04. Output/qa_preview"), help="Output directory for PNG renders")
    parser.add_argument("--dpi", type=int, default=180, help="Render DPI (default: 180)")
    parser.add_argument("--keep-pdf", action="store_true", help="Keep intermediate PDF alongside PNGs")
    args = parser.parse_args()
    if not args.pptx.exists():
        raise FileNotFoundError(f"PPTX not found: {args.pptx}")
    render_pptx_qa(args.pptx, args.out_dir, dpi=args.dpi, keep_pdf=args.keep_pdf)


if __name__ == "__main__":
    main()
