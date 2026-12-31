# Quantitative & Qualitative App Integration (Verify-Your-Own-App + Optional Live MCPs)

This kit runs cleanly out of the box with Python. When you (or your advisor/reviewer) want to **cross-check every coefficient, p-value, assumption test, or qualitative coding directly inside your preferred app**, use either layer below:

---

## Layer 1 · Built-In Verification Bundles (Zero MCP Required)

### A. Quantitative Bundle (`scripts/export_quant_bundle.py`)
Generates ready-to-open datasets and runnable scripts in `02. Data & Analysis/verify_bundles/`:

```powershell
python scripts/export_quant_bundle.py "02. Data & Analysis/dataset.csv" --spec "02. Data & Analysis/model_spec.json" --apps all
```

| Software | Output Files | Notes |
| :--- | :--- | :--- |
| **Stata** | `verify_stata/data.dta` (or `.csv` fallback) + `verify_stata.do` | Runs `describe`, `summarize`, OLS/Panel FE-RE-Hausman/Logit + robust/clustered SE & log file. |
| **SPSS** | `verify_spss/data.sav` *(with `pyreadstat`)* + `data.csv` + `verify_spss.sps` | Includes variable labels (via `pyreadstat`), `DESCRIPTIVES`, `CORRELATIONS`, `REGRESSION`/`LOGISTIC REGRESSION`, collinearity & Durbin-Watson. |
| **EViews** | `verify_eviews/data.xlsx` (or `.csv` fallback) + `verify_eviews.prg` | Imports data, runs OLS/panel FE-RE-Hausman, VIF, White heteroskedasticity, serial correlation, saves `.wf1`. |
| **R / RStudio / Jamovi / JASP** | `verify_r/data.csv` + `verify_r.R` | Runs `lm`/`glm`/`plm` + `sandwich`/`lmtest` robust SE; `data.csv` also opens directly in Jamovi & JASP. |
| **SmartPLS** | `verify_smartpls/data_smartpls.csv` + `model_spec.md` | No open-source MCP/API exists for SmartPLS; import the CSV and follow the construct/path checklist (free cross-check via R `seminr`). |

*(Optional native `.sav`/`.dta` export: `pip install pyreadstat pandas`.)*

### B. Qualitative CAQDAS Bundle (`scripts/export_qual_bundle.py`, 100% stdlib)
Generates **REFI-QDA open-standard** packages (`urn:QDA-XML:project:1.0` & `codebook:1.0`) with **exact character-offset `PlainTextSelection` validation**, zero dangling GUID references, and flagged unmatched quotes (never silently dropped):

```powershell
python scripts/export_qual_bundle.py --dump-example "02. Data & Analysis/qual_project.json"
python scripts/export_qual_bundle.py --spec "02. Data & Analysis/qual_project.json" --out "02. Data & Analysis/verify_qual"
# Or bundle raw transcripts only:
python scripts/export_qual_bundle.py --transcripts-dir "02. Data & Analysis/transcripts" --out "02. Data & Analysis/verify_qual"
```

| Software | License | Import Support |
| :--- | :--- | :--- |
| **NVivo** | Commercial | Full `.qdpx` project & `.qdc` codebook (`Import > REFI-QDA Project`) |
| **ATLAS.ti** | Commercial | Full `.qdpx` project & `.qdc` codebook (`File > Import > REFI-QDA Project Bundle`) |
| **MAXQDA** | Commercial | Full `.qdpx` project & `.qdc` codebook (`Home > Import > REFI-QDA Project`) |
| **QualCoder** | Free (`LGPL-3.0`) | `.qdpx` project & `.qdc` codebook *(install separately; not bundled in MIT repos)* |
| **Taguette** | Free (`BSD-3-Clause`) | Use `codebook.qdc` / `coding_matrix.csv` *(Taguette exports `.qdc` only)* |
| **Dedoose / Excel** | Commercial / Office | Open or import `coding_matrix.csv` (UTF-8 BOM) |

---

## Layer 2 · Optional Live MCP Bridges (Opt-In Only)

> **Important License Honesty:** Proprietary apps (**Stata, SPSS, EViews, NVivo, ATLAS.ti, MAXQDA**) always require your own valid, legally installed desktop license. MCP servers are **only** bridges to your local installation. Run `python scripts/setup_check.py` to see which apps are already detected on your computer.

### Quantitative MCP Servers (All Verified **MIT License**)
| App | Repository | Notes |
| :--- | :--- | :--- |
| **Stata** | [`hanlulong/stata-mcp`](https://github.com/hanlulong/stata-mcp) | MIT. *(Avoid bundling `SepineTam/mcp-for-stata` or `tmonk/mcp-stata` in MIT repos due to AGPL-3.0.)* |
| **SPSS** | [`kinginsun/spss-mcp`](https://github.com/kinginsun/spss-mcp) *(Windows + macOS; based on `flupke91/spss-studio-mcp` & `Exekiel179/SPSS-MCP`)* | MIT. Uses `pyreadstat` + SPSS OMS output parsing. |
| **EViews** | [`merwanroudane/MCP_EVIEWS`](https://github.com/merwanroudane/MCP_EVIEWS) (`eviews-mcp`) | MIT. Windows only (EViews COM automation). |
| **R / RStudio** | [`posit-dev/mcptools`](https://github.com/posit-dev/mcptools) *(official Posit)* / [`wby0506/rstudio-mcp`](https://github.com/wby0506/rstudio-mcp) | MIT. Free & open-source. |
| **Jamovi** | [`yjm110517/jamovi-mcp`](https://github.com/yjm110517/jamovi-mcp) | MIT. Free SPSS alternative (`.omv` control). |
| **JASP** | [`jasp-stats/jasp-agent-instructions`](https://github.com/jasp-stats/jasp-agent-instructions) | Instruction/bridge repo using `r-mcptools`. |
| **SmartPLS** | *None established* | Use Layer 1 CSV + `model_spec.md` import above. |

### Qualitative CAQDAS MCP Options (Install Separately; Not Bundled)
| App | Option | License / Requirement |
| :--- | :--- | :--- |
| **ATLAS.ti** | Official ATLAS.ti MCP Server | Requires active ATLAS.ti license/subscription. |
| **NVivo** | [`youngiry/nvivo-headless-mcp`](https://github.com/youngiry/nvivo-headless-mcp) | Community Windows bridge; requires your own installed NVivo license. |
| **QualCoder** | QualCoder native MCP / `Exegete` (formerly `qualcoder-mcp`) | **`LGPL-3.0`** (standalone free app; do **not** vendor inside MIT repos). |
| **MAXQDA / Taguette / Dedoose** | Use Layer 1 `.qdpx` / `.qdc` / `.csv` | Clean, zero-dependency exchange. |
