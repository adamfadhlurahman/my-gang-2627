---
name: magang-autopilot
description: >
  End-to-end 4-phase orchestration workflow for PKN STAN internship (Magang) documentation
  under KEP-276/PKN/2025 (D-IV ASP and adaptable to other prodi): CPMK & RPL mapping,
  official administrative forms (Logbook, Lembar Konsultasi), Laporan Magang (Bab I-IV),
  optional Proposal Magang, and Presentation Deck (.pptx).
---

# Magang Autopilot — 4-Phase Workflow

Always read `PROJECT_STATUS.md` and `magang_config.json` first. Guide the student in friendly Bahasa Indonesia, one milestone at a time.

## Phase 0: Triage Awal, Pemandu Pra-Magang & Profil (`magang_config.json`)
1. Run `python scripts/setup_check.py`. Install missing packages if needed (`requirements.txt`).
2. **Tanyakan Proposal & Posisi User Terlebih Dahulu:**
   - Cek apakah user **sudah memiliki Proposal Magang** (minta taruh di `01. Mitra & Referensi/`) atau berada di **fase pra-magang dari nol** (belum ada proposal maupun penempatan/topik fix).
   - **Jika Fase Pra-Magang / Belum Ada Proposal:** Jadilah pemandu komprehensif! Bantu user memilih & mengevaluasi calon mitra/unit magang sesuai prodi/konsentrasi (`Audit`/`PPPN`/`Sisfo`/custom), cek kesesuaian tugas calon unit terhadap **20 CPMK** (`cpmk_catalog.json`) agar minimal 15 CPMK + seluruh CPMK wajib pasti terpenuhi, usulkan calon topik Bab III & rencana kontingensi, lalu susun `03. Drafts/optional_proposal/Proposal_Magang.md` (5 bagian: Latar Belakang, Tujuan, Manfaat, Mitra Magang, Kontingensi + Daftar Pustaka) dan build dengan `python scripts/build_magang_docx.py --mode proposal`.
3. Collect student profile, konsentrasi (`Audit` / `PPPN` / `Sisfo` / custom prodi), mitra magang (unit/divisi), DPM & PL info, and internship topic/case. Also ask for non-confidential **Lampiran files** early (Surat Permohonan/Surat Tugas, dokumentasi foto/tangkapan layar kerja, atau ringkasan tabel agregat bebas PII).
4. Write `magang_config.json` (using `magang_config.example.json` schema).
5. If the student has writing samples, place them in `05. Voice Reference/` and calibrate `voice-penulis-id.md` using `humanizer-indonesia`.

## Phase 1: Pemetaan CPMK & RPL Magang I
1. Ask the student what daily tasks, projects, or cases they handle at the mitra magang.
2. Map their activities to **at least 15 of 20 CPMKs (75%)**:
   - Mandatory for all: **CPMK 7** (pengelolaan keuangan negara) & **CPMK 8** (etika profesi & anti korupsi).
   - Mandatory choice (all): **CPMK 12** (penyusunan LK) *or* **CPMK 13** (analisis LK).
   - Mandatory by konsentrasi: **Audit** (`15` or `16`), **PPPN** (`17` or `18`), **Sisfo** (`19` or `20`).
   - Plus 11+ optional CPMKs (`1`–`6`, `9`–`11`, `14`, etc.).
   - If the student is from another prodi, use `custom_cpmk_catalog` in `magang_config.json`.
3. Save `selected_cpmk_ids` in `magang_config.json` and run `python scripts/cpmk_rpl_mapper.py --validate-config magang_config.json`.
   - **Proactive Gap-Filler:** If the student's raw materials miss any mandatory CPMK (e.g., CPMK 8 *etika profesi & anti korupsi*) or fall short of 15 CPMKs, proactively propose logical, realistic activities from their unit context (such as safeguarding taxpayer/client data confidentiality and cross-section coordination) for the student to confirm.
4. If the student also needs **Magang I (RPL Pengalaman Kerja)** preparation, collect their prior work portfolio (Evaluasi Kinerja, SK Penempatan, Surat Tugas, Sertifikat Pelatihan/Jamlat, Karya Intelektual) into `02. Logbook & Konsultasi/rpl_evidence.json` and run `python scripts/build_forms_docx.py --form rpl` to build the official **Lampiran C — Form Asesor (`Lembar_Penilaian_RPL_Asesor.docx`)** with all 20 CPMK items, merged concentration rules, and supporting evidence pre-filled.

## Phase 2: Semua Form Resmi KEP-276/PKN/2025 (Peminatan, Logbook, Konsultasi, & Lembar Penilaian)
Proactively ask for any missing dates, topics, or raw activity notes (or check `02. Logbook & Konsultasi/`), polish entries into formal Indonesian, and generate all required official forms via `scripts/build_forms_docx.py`:
1. **Formulir Peminatan Magang (Lampiran G — Pra-Magang / Opsional):** Store optional overrides in `02. Logbook & Konsultasi/peminatan.json` (fallback to `magang_config.json`), then run `python scripts/build_forms_docx.py --form peminatan` -> `Formulir_Peminatan_Magang.docx`.
2. **Logbook Mahasiswa (Lampiran H):** Accept raw bullet points, WhatsApp notes, Excel logs, or JSON in `02. Logbook & Konsultasi/logbook.json`. Rewrite each entry into formal Indonesian (`No | Tanggal | Hadir (Y/T) | Uraian Kegiatan | Output/Hasil | Paraf PL`; `no` auto-numbers and `hadir` defaults to `Y` if omitted), then run `python scripts/build_forms_docx.py --form logbook` -> `Logbook_Magang.docx`.
3. **Lembar Konsultasi Magang (Lampiran I — DPM & PL):** Ensure **at least 4 consultations with DPM** and **at least 4 consultations with PL** formatted with the official progressive `Rencana-I / Realisasi-I ...` structure + `Catatan` & `Mengetahui` signature box (`Dosen Pembimbing Magang` / `Pembimbing Lapangan`). Save to `02. Logbook & Konsultasi/konsultasi_dpm.json` & `konsultasi_pl.json`, then run `python scripts/build_forms_docx.py --form konsultasi`.
4. **Lembar Penilaian Resmi Siap Serah ke Penguji/Pembimbing (Lampiran D & E):** Build **Form DPM (`Lampiran D -> Lembar_Penilaian_DPM.docx`)** and **Form PL (`Lampiran E -> Lembar_Penilaian_PL.docx`, Bagian A 70% 20 CPMK + Bagian B 30% Laporan & Presentasi)** pre-filled with verified student/mitra/supervisor identities via `--form penilaian_dpm`, `--form penilaian_pl`, or generate all 7 official forms together at once with:
   `python scripts/build_forms_docx.py --form all`

## Phase 3: Penyusunan Laporan Magang (Bab I–IV — Kedalaman & Struktur Setara Referensi Terbaik)
Follow `pkn-stan-magang-writer`, `academic-writing-skills` (paragraph contracts & cross-chapter coherence), and `humanizer-indonesia` strictly:
- **Intake Proposal & Web Enrichment:** Ask if the student already has a **Proposal Magang** to reuse, and use official public web sources (PMK, official agency portals) when `2.1 Mitra Magang`, `2.2 Struktur Organisasi`, or `2.3 Produk/Jasa/Tupoksi` details are incomplete.
- **Personal Kata Pengantar Interview:** Ask the student who they wish to thank personally (parents, PL, DPM, Kaprodi, cohort/friends) before generating `03. Drafts/00_Kata_Pengantar.md` (with numbered gratitude list + electronic signature block).
- **Optional Supporting Literature & Credible News (5–10 sources):** Before drafting Bab I & Bab III, ask if the student wants 5–10 supporting academic papers (`python scripts/search_papers.py --query "..." --export-zotero-map "03. Drafts/zotero_map.json"`) or credible policy/news articles to strengthen the urgency and theoretical analysis.
- **Quantitative / Econometric Studies (When Needed Beyond Descriptive Cases):** If the internship topic evaluates policies, tax/financial performance, or empirical relationships using statistical or econometric models, activate the bundled `gap-to-topic`, `research-design-helper`, `working-with-data`, `python-panel-data` / `r-econometrics` / `stata-regression`, and `econ-visualization` skills (installing optional `pandas`/`statsmodels`/`pyfixest` packages on demand) and report verified tables/charts in Bab III (`3.2`–`3.3`) while keeping confidential entity identifiers anonymized.
- **Comprehensive Multi-Paragraph Depth (Zero Thin Summary Prose):**
  - `03. Drafts/01_Bab_1_Pendahuluan.md`: `1.1 Latar Belakang` (3–4 substantive paragraphs linking macro urgency, operational problem, internship tasks, and relevant CPMKs), `1.2 Tujuan` (numbered list explicitly tagged with `(CPMK ...)`), `1.3 Manfaat` (split into `1.3.1 Bagi Mahasiswa`, `1.3.2 Bagi Politeknik Keuangan Negara STAN`, `1.3.3 Bagi Mitra Magang`).
  - `03. Drafts/02_Bab_2_Gambaran_Umum.md`: `2.1 Mitra Magang` (comprehensive profile & mandate), `2.2 Struktur Organisasi` (+ `Gambar II.1` crisp square-box serif org chart via `scripts/generate_org_chart.py`), `2.3 Produk/Jasa/Tupoksi` (every unit element), `2.4 Bentuk Kegiatan Magang` (phased narrative + **`Tabel II.1 Pemetaan Kegiatan Magang terhadap Pemenuhan CPMK`** with columns `No | Kode & Status CPMK | Deskripsi CPMK | Bentuk Kegiatan Terkait`).
  - `03. Drafts/03_Bab_3_Pembahasan.md`: **`3.1 Landasan Teori`** (detailed sub-sections `3.1.1`, `3.1.2`, `3.1.3` grounded in regulations + scholarly papers), **`3.2 Uraian Kasus/Masalah`** (rich empirical case/data, tables, & charts), **`3.3 Analisis dan Rekomendasi`** (comparative analysis tying `3.1` to `3.2` + explicit mandatory/non-mandatory CPMKs + *"Berdasarkan analisis tersebut, dapat dirumuskan rekomendasi sebagai berikut."* with concrete multi-sentence actionable points).
  - `03. Drafts/04_Bab_4_Simpulan_Saran.md`: `4.1 Simpulan` (numbered answers to `1.2 Tujuan`), `4.2 Saran` (numbered actionable steps for mitra & Prodi).
  - `03. Drafts/99_Lampiran.md`: Actively prompt the student for non-confidential supporting files (Surat Permohonan/Surat Tugas, dokumentasi kerja/survei, tabel ringkas agregat, atau hasil pemetaan lengkap 20 CPMK) and render each with `<!-- lampiran-caption: Judul -->` so `DAFTAR LAMPIRAN` and the `LAMPIRAN` section are substantial and audit-ready.
  - **Concise Captions & Indonesian Charts:** Keep Tabel/Gambar/Lampiran captions concise (`<= 10–12` words) so list entries stay crisp on 1 line, and format all generated charts with Indonesian decimal commas (`26,13%`) and clean non-overlapping value labels.

Run `python scripts/audit_manuscript.py --drafts "03. Drafts"` after drafting.

## Phase 4: Build `.docx`, Verifikasi, & Deck Presentasi (`.pptx`) Sampai Tuntas
1. Run `python scripts/build_magang_docx.py --config magang_config.json --drafts "03. Drafts" --output "04. Output/Laporan_Magang.docx"`.
2. Run `python scripts/update_word_fields.py "04. Output/Laporan_Magang.docx" --author "<Student Name>"`.
3. Run `python scripts/verify_magang_docx.py "04. Output/Laporan_Magang.docx" --expected-author "<Student Name>"`.
4. **Only after Laporan `.docx` is 100% finalized and approved by the student**, proactively proceed to **Paparan Presentasi (`.pptx`)** following `.agents/skills/magang-pptx-builder/SKILL.md`:
   - Offer the **3 Design Tracks** in friendly Indonesian: **(1) Desain Default PKN STAN Editorial Navy-Gold**, **(2) Adaptasi Template Pilihan Sendiri** (`templates/custom_pptx_reference/` via `inspect_pptx_design.py`), or **(3) Link / Desain Canva Sendiri** (`canva-magang-studio`).
   - Draft `03. Drafts/slides_spec.json` (or dedicated builder script using `scripts/pptx_kit.py`) grounded in Bab I–IV with varied slide rhythms, 300 DPI charts, zero taxpayer PII, and oral speaker notes, then compile `04. Output/Paparan_Magang.pptx`.
   - Run mandatory QA: `python scripts/verify_pptx.py "04. Output/Paparan_Magang.pptx"` AND `python scripts/render_pptx_qa.py "04. Output/Paparan_Magang.pptx" --out-dir "04. Output/qa_preview"`, then visually inspect every rendered `sl_*.png` before handing over.
   - **Manual-Edit Safeguard:** If any build or Word refresh command stops with `[GUARD_BLOCKED]` (exit code `2`), never pass `--force` automatically; ask the student whether to overwrite (snapshot auto-saved in `.kit_backup_outputs/`), export to a new filename, or cancel.
5. Update `PROJECT_STATUS.md`, verify no files or phases remain unchecked, and hand over the complete ready-to-submit package (`Proposal/Laporan .docx`, `Logbook & Konsultasi .docx`, `RPL`, dan `Paparan_Magang .pptx`) in plain Indonesian.
