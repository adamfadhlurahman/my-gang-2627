#!/usr/bin/env python3
"""Audit Laporan Magang Markdown drafts for KEP-276/PKN/2025 language rules and AI-tell clichés."""
from __future__ import annotations

import argparse
import re
from pathlib import Path

PRONOUN_RE = re.compile(r"\b(saya|aku|kami|kita|anda|kamu|engkau)\b", re.IGNORECASE)
AI_CLICHES = [
    "tidak dapat dipungkiri",
    "seiring berjalannya waktu",
    "di era modern",
    "di tengah era",
    "sangat krusial",
    "menggarisbawahi",
    "lanskap",
    "sinergitas",
    "holistik",
    "revolusioner",
    "menyelami",
]
BAD_START_RE = re.compile(r"(?:^|[.!?]\s+)(Sehingga|Dan|Atau|Sedangkan)\b")
DIMANA_RE = re.compile(r"\bdi\s+mana\b", re.IGNORECASE)


def audit_file(path: Path) -> list[str]:
    issues: list[str] = []
    text = path.read_text(encoding="utf-8")
    is_kata_pengantar = "Kata_Pengantar" in path.name

    for lineno, line in enumerate(text.splitlines(), start=1):
        s = line.strip()
        if not s or s.startswith("#") or s.startswith("<!--"):
            continue
        if not is_kata_pengantar:
            m = PRONOUN_RE.search(s)
            if m:
                issues.append(f"{path.name}:{lineno} [PRONOUN] '{m.group(0)}' dilarang di naskah.")
        if "—" in s:
            issues.append(f"{path.name}:{lineno} [EM-DASH] Hindari em-dash (—).")
        low = s.lower()
        for cl in AI_CLICHES:
            if cl in low:
                issues.append(f"{path.name}:{lineno} [AI-CLICHE] '{cl}' terdeteksi.")
        m_bs = BAD_START_RE.search(s)
        if m_bs:
            issues.append(f"{path.name}:{lineno} [KEP-276 K.9.3] Kalimat tidak boleh diawali '{m_bs.group(1)}'.")
        if DIMANA_RE.search(s) and "?" not in s:
            issues.append(f"{path.name}:{lineno} [KEP-276 K.9.3] 'di mana' hanya untuk kalimat tanya.")
        if "di antaranya" in low:
            issues.append(f"{path.name}:{lineno} [KEP-276 K.9.3] Gunakan 'antara lain', bukan 'di antaranya'.")
    return issues


def main() -> int:
    parser = argparse.ArgumentParser(description="Audit Markdown drafts for KEP-276/PKN/2025 & anti-AI-slop")
    parser.add_argument("--drafts", type=Path, default=Path("03. Drafts"))
    args = parser.parse_args()

    md_files = sorted(args.drafts.glob("*.md"))
    if not md_files:
        print(f"No .md files found in {args.drafts}")
        return 1

    all_issues: list[str] = []
    for f in md_files:
        all_issues.extend(audit_file(f))

    if all_issues:
        print(f"[WARN] {len(all_issues)} language issue(s) found:")
        for iss in all_issues:
            print(f"  - {iss}")
        return 1
    print(f"[PASS] Audited {len(md_files)} draft file(s): 0 language/AI-tell issues.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
