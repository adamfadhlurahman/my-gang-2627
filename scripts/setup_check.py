#!/usr/bin/env python3
"""Environment & dependency readiness checker for AGY Magang Starter Kit."""
from __future__ import annotations

import importlib.util
import platform
import shutil
import sys
from pathlib import Path

REQUIRED_MODULES = [
    ("docx", "python-docx"),
    ("lxml", "lxml"),
    ("pymupdf", "pymupdf"),
    ("pptx", "python-pptx"),
    ("PIL", "Pillow"),
    ("matplotlib", "matplotlib"),
]


def detect_research_apps() -> list[tuple[str, str]]:
    """Detect locally installed quantitative & qualitative research apps (optional)."""
    import glob as _glob
    import os as _os

    checks = [
        ("Stata", ["stata-mp", "stata-se", "stata-be", "stata"], [r"C:\Program Files\Stata*\Stata*.exe", "/Applications/Stata/*.app"]),
        ("SPSS", ["stats"], [r"C:\Program Files\IBM\SPSS*\Statistics\*\stats.exe", "/Applications/IBM SPSS Statistics*/SPSS Statistics.app"]),
        ("EViews", ["eviews"], [r"C:\Program Files\EViews*\EViews*.exe", r"C:\Program Files (x86)\EViews*\EViews*.exe"]),
        ("R", ["Rscript"], [r"C:\Program Files\R\R-*\bin\Rscript.exe", "/usr/local/bin/Rscript"]),
        ("RStudio", ["rstudio"], [r"C:\Program Files\RStudio\rstudio.exe", "/Applications/RStudio.app"]),
        ("jamovi", ["jamovi"], [r"C:\Program Files\jamovi*\bin\jamovi.exe", "/Applications/jamovi.app"]),
        ("JASP", ["jasp"], [r"C:\Program Files\JASP*\JASP.exe", "/Applications/JASP.app"]),
        ("SmartPLS", ["smartpls"], [r"C:\Program Files\SmartPLS*\SmartPLS*.exe", "/Applications/SmartPLS*.app"]),
        ("NVivo", ["nvivo"], [r"C:\Program Files\QSR\NVivo*\NVivo.exe", r"C:\Program Files\Lumivero\NVivo*\NVivo.exe", "/Applications/NVivo*.app"]),
        ("ATLAS.ti", ["atlasti"], [r"C:\Program Files\Scientific Software\ATLASti*\*.exe", "/Applications/ATLAS.ti*.app"]),
        ("MAXQDA", ["maxqda"], [r"C:\Program Files\MAXQDA*\MAXQDA*.exe", "/Applications/MAXQDA*.app"]),
        ("QualCoder", ["qualcoder"], [r"C:\Program Files\QualCoder*\*.exe", "/Applications/QualCoder*.app"]),
        ("Taguette", ["taguette"], []),
    ]
    found: list[tuple[str, str]] = []
    for label, bins, globs in checks:
        hit = None
        for b in bins:
            w = shutil.which(b)
            if w:
                hit = w
                break
        if not hit:
            for pat in globs:
                matches = sorted(_glob.glob(pat))
                if matches:
                    hit = matches[-1]
                    break
        if hit and _os.path.exists(hit):
            found.append((label, hit))
    return found


def print_research_apps_status() -> None:
    import importlib.util as _iu

    has_prs = _iu.find_spec("pyreadstat") is not None
    print("\nOptional Quant/Qual Bridges (docs/QUANT_QUAL_APPS.md):")
    print(f"   [{'OK' if has_prs else 'OPT'}] pyreadstat (native SPSS .sav / Stata .dta export via export_quant_bundle.py)")
    found = detect_research_apps()
    if found:
        names = ", ".join(name for name, _ in found)
        print(f"   [OK]  Detected apps: {names}")
    else:
        print("   [INFO] No desktop quant/qual apps detected (Layer 1 bundles + Python/R/REFI-QDA still work offline)")


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    print(f"OS: {platform.system()} {platform.release()}")
    print(f"Python: {sys.version.split()[0]}")
    print(f"Workspace: {root}")

    missing = []
    for mod, pkg in REQUIRED_MODULES:
        if importlib.util.find_spec(mod) is None:
            missing.append(pkg)

    print_research_apps_status()

    if missing:
        print(f"MISSING_PACKAGES: {', '.join(missing)}")
    else:
        print("PACKAGES: All required Python packages installed.")

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    print(f"LibreOffice: {'OK (' + soffice + ')' if soffice else 'Not found (optional)'}")

    opt_mods = [("pandas", "pandas"), ("statsmodels", "statsmodels"), ("scipy", "scipy")]
    opt_ready = [pkg for mod, pkg in opt_mods if importlib.util.find_spec(mod) is not None]
    print(f"Quant/Research packages (optional, install on demand): {', '.join(opt_ready) if opt_ready else 'none installed yet (only needed for regression/data modeling)'}")

    logo = root / "templates" / "assets" / "logo_pknstan.png"
    print(f"Logo asset: {'OK' if logo.exists() else 'MISSING'}")

    skills_dir = root / ".agents" / "skills"
    bundled = sorted(p.name for p in skills_dir.iterdir() if p.is_dir()) if skills_dir.exists() else []
    print(f"Bundled skills ({len(bundled)}): {', '.join(bundled)}")

    voice_file = root / "05. Voice Reference" / "voice-penulis-id.md"
    print(f"Voice profile: {'READY (skip calibration)' if voice_file.exists() else 'Not calibrated yet (optional)'}")

    if missing:
        print("STATUS: Install missing packages via `pip install -r requirements.txt` or `scripts/setup.ps1`.")
        return 1
    print("STATUS: All core components are ready.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
