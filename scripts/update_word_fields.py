#!/usr/bin/env python3
"""Update Word TOC, List of Tables/Figures/Appendices, and page numbers via Microsoft Word COM (Windows),
then re-lock docProps/core.xml creator and lastModifiedBy to the student's name.
"""
from __future__ import annotations

import argparse
import platform
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from lxml import etree

DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


def _sync_core_author(docx_path: Path, author: str) -> None:
    if not author:
        return
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        tmp_path = Path(tmp.name)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "docProps/core.xml":
                    root = etree.fromstring(data)
                    creator = root.find(f"{{{DC_NS}}}creator")
                    if creator is None:
                        creator = etree.SubElement(root, f"{{{DC_NS}}}creator")
                    creator.text = author
                    lmb = root.find(f"{{{CP_NS}}}lastModifiedBy")
                    if lmb is None:
                        lmb = etree.SubElement(root, f"{{{CP_NS}}}lastModifiedBy")
                    lmb.text = author
                    lp = root.find(f"{{{CP_NS}}}lastPrinted")
                    if lp is not None:
                        root.remove(lp)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                zout.writestr(item, data)
        tmp_path.replace(docx_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def update_fields_word_com(docx_path: Path, export_pdf: Path | None = None) -> tuple[bool, str]:
    if platform.system() != "Windows":
        return False, "SKIPPED: Word COM is only available on Windows."

    abs_docx = str(docx_path.resolve()).replace("'", "''")
    pdf_cmd = ""
    if export_pdf is not None:
        abs_pdf = str(export_pdf.resolve()).replace("'", "''")
        pdf_cmd = f"$doc.ExportAsFixedFormat('{abs_pdf}', 17)"

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open('{abs_docx}')
    # Step 1: Update inline fields (SEQ Tabel/Gambar/Lampiran) BEFORE building TOC/TOF
    $doc.Fields.Update() | Out-Null
    foreach ($sec in $doc.Sections) {{
        foreach ($hf in $sec.Headers) {{ $hf.Range.Fields.Update() | Out-Null }}
        foreach ($hf in $sec.Footers) {{ $hf.Range.Fields.Update() | Out-Null }}
    }}
    $doc.Repaginate()
    # Step 2: Update TOC and Lists (TablesOfFigures) after SEQ numbers have resolved
    foreach ($toc in $doc.TablesOfContents) {{ $toc.Update() }}
    foreach ($tof in $doc.TablesOfFigures) {{ $tof.Update() }}
    $doc.Repaginate()
    # Step 3: Refresh page numbers once TOC/TOF growth settles pagination
    foreach ($toc in $doc.TablesOfContents) {{ $toc.UpdatePageNumbers() }}
    foreach ($tof in $doc.TablesOfFigures) {{ $tof.UpdatePageNumbers() }}
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    $words = $doc.ComputeStatistics(0)
    $tocs = $doc.TablesOfContents.Count
    $tofs = $doc.TablesOfFigures.Count
    $doc.Save()
    {pdf_cmd}
    Write-Output "WORD_COM_OK: Pages=$pages Words=$words TOCs=$tocs TOFs=$tofs"
}} finally {{
    if ($doc -ne $null) {{ $doc.Close([ref]$false) }}
    if ($word -ne $null) {{ $word.Quit([ref]$false) }}
}}
"""
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True,
        text=True,
        timeout=120,
    )
    out = (res.stdout or "").strip()
    err = (res.stderr or "").strip()
    if res.returncode == 0 and "WORD_COM_OK" in out:
        return True, out
    return False, f"WORD_COM_ERR (code={res.returncode}): {out} {err}".strip()


def main() -> int:
    parser = argparse.ArgumentParser(description="Update Word fields & sync core.xml author metadata.")
    parser.add_argument("docx", type=Path, help="Path to .docx file")
    parser.add_argument("--author", type=str, default="", help="Student name to lock into core.xml")
    parser.add_argument("--pdf", type=Path, default=None, help="Optional PDF export path")
    parser.add_argument("--force", action="store_true", help="Refresh existing manually edited or untracked output DOCX after user confirmation")
    args = parser.parse_args()

    if not args.docx.exists():
        print(f"ERROR: File not found: {args.docx}")
        return 1

    scripts_dir = str(Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    from output_guard import check_overwrite_allowed, record_output

    ws_root = Path(__file__).resolve().parent.parent
    check_overwrite_allowed(args.docx, workspace_root=ws_root, force=args.force)

    ok, msg = update_fields_word_com(args.docx, export_pdf=args.pdf)
    print(msg)
    if args.author:
        _sync_core_author(args.docx, args.author)
        print(f"CORE_AUTHOR_SYNCED: {args.author}")
    if args.docx.exists():
        record_output(args.docx, workspace_root=ws_root, generator="update_word_fields.py")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
