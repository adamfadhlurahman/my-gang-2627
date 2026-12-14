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


def main() -> int:
    root = Path(__file__).resolve().parent.parent
    print(f"OS: {platform.system()} {platform.release()}")
    print(f"Python: {sys.version.split()[0]}")
    print(f"Workspace: {root}")

    missing = []
    for mod, pkg in REQUIRED_MODULES:
        if importlib.util.find_spec(mod) is None:
            missing.append(pkg)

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
