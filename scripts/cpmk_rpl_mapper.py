#!/usr/bin/env python3
"""Validate CPMK selection (>=15 CPMK + mandatory rules per KEP-276/PKN/2025)
and estimate RPL Magang I scores per Lampiran F.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any


def validate_cpmk_selection(cfg: dict[str, Any], catalog: dict[str, Any]) -> tuple[bool, list[str]]:
    errors: list[str] = []
    custom_cat = cfg.get("report", {}).get("custom_cpmk_catalog")
    if custom_cat:
        catalog = custom_cat

    selected = set(cfg.get("report", {}).get("selected_cpmk_ids", []))
    min_req = int(catalog.get("min_cpmk_required", 15))
    if len(selected) < min_req:
        errors.append(f"Minimal {min_req} CPMK (75%) wajib terpenuhi; baru dipilih {len(selected)}.")

    for mid in catalog.get("mandatory_all", []):
        if mid not in selected:
            errors.append(f"CPMK {mid} wajib (mandatory semua konsentrasi) belum dipilih.")

    choice_all = catalog.get("mandatory_choice_all", [])
    if choice_all and not any(c in selected for c in choice_all):
        errors.append(f"Salah satu dari CPMK {choice_all} wajib dipilih.")

    kons = cfg.get("student", {}).get("konsentrasi", "")
    kons_map = catalog.get("mandatory_by_konsentrasi", {})
    if kons in kons_map:
        req_k = kons_map[kons]
        if not any(c in selected for c in req_k):
            errors.append(f"Konsentrasi {kons} wajib memenuhi salah satu dari CPMK {req_k}.")

    return (len(errors) == 0), errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate CPMK selection per KEP-276/PKN/2025")
    parser.add_argument("--validate-config", type=Path, required=True, help="Path to magang_config.json")
    args = parser.parse_args()

    catalog_path = Path(__file__).resolve().parent / "cpmk_catalog.json"
    catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
    cfg = json.loads(args.validate_config.read_text(encoding="utf-8"))

    ok, errs = validate_cpmk_selection(cfg, catalog)
    sel = cfg.get("report", {}).get("selected_cpmk_ids", [])
    if ok:
        print(f"[PASS] CPMK valid ({len(sel)}/20 terpenuhi, seluruh syarat mandatory terpenuhi).")
        return 0
    print(f"[FAIL] CPMK belum memenuhi syarat ({len(sel)} dipilih):")
    for e in errs:
        print(f"  - {e}")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
