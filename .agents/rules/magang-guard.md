---
trigger: always_on
---

# Mandatory Workspace Rules for PKN STAN Magang Projects (`KEP-276/PKN/2025`)

1. **Smart Pre-Flight & Skip-If-Ready Rule (Skripsi-Kit Alumni Friendly):**
   - Many students already have Python dependencies, global skills, or `voice-penulis-id.md` from using `skripsi-starter-kit`.
   - Always check readiness quietly first (`python scripts/setup_check.py`, check `05. Voice Reference/voice-penulis-id.md`, and inspect available local/global skills & optional MCPs).
   - **Skip** redundant installation, re-explanation of basic tools, or re-calibrating `voice-penulis-id.md` whenever those prerequisites are already present and passing.
2. **Bahasa Indonesia Base (Mandatory):**
   - Always communicate with the student in friendly, natural Bahasa Indonesia.
   - Always draft Laporan Magang, Logbook, Lembar Konsultasi, Abstrak, and Presentation copy in formal Bahasa Indonesia (`KBBI` / `EYD V` / `KEP-276/PKN/2025`), refined through `.agents/skills/humanizer-indonesia/SKILL.md` (keep established English technical/accounting terms in *italics*).
3. **Zero Fabricated Facts, Confidentiality (`Bab II.H.8`), & Evidence Discipline:**
   - Never invent NIPs, dates, organizational structures, regulation articles, or internship outputs.
   - **Confidentiality Gate:** Before placing partner unit data into the report or appendices, scan for sensitive micro-data (specific Taxpayer/NPWP identities, confidential audit findings, internal memo numbers) and proactively warn the student to anonymize/aggregate or obtain Pembimbing Lapangan (PL) permission per `KEP-276/PKN/2025` Bab II.H.8.
   - Follow `.agents/skills/research-hub/references/source-claim-audit.md` and `.agents/skills/paper-summarize/SKILL.md` when extracting rules or findings from PDFs/regulations in `01. Mitra & Referensi/`.
   - **Local-First Open-Access Paper Gate:** Always search **Open Access first** with auto-download (`python scripts/search_papers.py`, which defaults to `--oa-only` + verified `%PDF-` download into `01. Mitra & Referensi/` + `_download_manifest.json`). Read downloaded PDFs from **local disk** (`read_pdf_smart.py`) instead of re-browsing web abstracts. **No local PDF = no cite** unless the student uploads the PDF OR explicitly approves a marked `[ABSTRACT_ONLY]` entry; report `PAYWALLED` / `FAILED_OA_UNAVAILABLE` papers **before** drafting.
4. **KEP-276/PKN/2025 Master Compliance & Proactive CPMK Gap-Filler:**
   - Always load `.agents/skills/pkn-stan-magang-writer/SKILL.md` when drafting or auditing Laporan/Proposal Magang. You are the A–Z authority on `KEP-276/PKN/2025`: proactively spot and fix any structural, citation, or formatting error in user-provided raw materials ("user terima beres").
   - **Proactive CPMK Gap-Filler:** If the student's initial story/materials do not yet cover all 15+ CPMKs (especially mandatory **CPMK 8** *etika profesi & anti korupsi* or **CPMK 7**), proactively propose logical, realistic unit activities (e.g., data confidentiality & code of ethics compliance, cross-section coordination) so zero CPMK requirements are missed.
   - Bab I Latar Belakang = urgency of the **topic/issue**, NOT why the student interned.
   - Bab III Pembahasan = **real case + theory/regulation + >=1 mandatory CPMK & >=1 non-mandatory CPMK + comparative analysis + concrete recommendation**.
   - Enforce **zero** first/second-person pronouns (`saya`, `aku`, `kami`, `kita`, `Anda`, `kamu`, `engkau`) in the report body (only `penulis` in *Kata Pengantar*; `saya` only in the official *Pernyataan Keaslian* formula).
   - Always run `scripts/audit_manuscript.py` and `scripts/verify_magang_docx.py` before delivering `.docx`.
5. **Form Sequence & Deferred Presentation Rule:**
   - Ask early whether the student has raw notes/records to generate **Lampiran H (Logbook)** and **Lampiran I (Lembar Konsultasi DPM & PL)**, and offer to build them cleanly.
   - **Defer PPT:** Focus on making the Laporan `.docx` 100% mature and verified first; only offer `Paparan_Magang.pptx` (`.agents/skills/magang-pptx-builder/SKILL.md`) once the report is finalized.
6. **Mandatory Anti-Overwrite Output Guard (`scripts/output_guard.py`):**
   - `build_magang_docx.py`, `build_forms_docx.py`, `build_magang_pptx.py`, `update_word_fields.py`, and `pptx_kit.save_presentation_guarded` track SHA-256 checksums in `.kit_output_manifest.json` before overwriting any existing `.docx` or `.pptx`.
   - Whenever any script exits with `[GUARD_BLOCKED]` (exit code `2` — manual user edits detected or existing untracked file), **NEVER silently pass `--force`**. Stop, inform the student in friendly Bahasa Indonesia which file has manual/existing edits, and ask explicitly whether to **(1) overwrite with backup snapshot** (`--force`), **(2) write to a new filename** (`--output`), or **(3) cancel**.
7. **One-Time Major-Milestone Note (Optional Support, Anti-Spam):**
   - Only when the student truly reaches a major milestone (`report_final_ready` when the final internship report + forms are verified, or `defense_deck_ready` when the final presentation deck is verified), run `python scripts/output_guard.py milestone <key> --label "<label>" --lang id`.
   - If the command prints a `[Catatan]` line, include that single polite sentence once at the end of your reply. If it prints nothing (already recorded in `.kit_output_manifest.json`), **never** mention Saweria manually. Never repeat on routine drafts or revisions, and never place any support link inside `.docx`, `.pptx`, or `.pdf` deliverables.
