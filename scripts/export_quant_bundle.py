#!/usr/bin/env python3
"""Export 'Verify-Your-Own-App' quantitative verification bundles (MIT).

Generates ready-to-open datasets + runnable scripts so researchers/students can
cross-check Python analysis results directly inside their preferred statistical
software:
  - Stata    : data.dta (if pandas/pyreadstat available) + data.csv + verify_stata.do
  - SPSS     : data.sav (if pyreadstat available) + data.csv + verify_spss.sps
  - EViews   : data.xlsx (if openpyxl/pandas available) + data.csv + verify_eviews.prg
  - R/Jamovi : data.csv + verify_r.R (also importable into RStudio, Jamovi, JASP)
  - SmartPLS : data_smartpls.csv + model_spec.md (constructs, indicators, paths + seminr cross-check)

Works with zero mandatory pip dependencies when input is CSV/JSON; uses pandas,
pyreadstat, and openpyxl automatically when installed to emit native .dta/.sav/.xlsx.
"""

from __future__ import annotations

import argparse
import csv
import json
import pathlib
import re
import sys


ALL_APPS = ("stata", "spss", "eviews", "r", "smartpls")


def _safe_name(name: str, fallback: str = "var") -> str:
    s = re.sub(r"[^A-Za-z0-9_]+", "_", str(name or "").strip())
    s = re.sub(r"_+", "_", s).strip("_")
    if not s or s[0].isdigit():
        s = f"{fallback}_{s}" if s else fallback
    return s[:32]


def _load_dataset(data_path: pathlib.Path) -> tuple[list[str], list[dict[str, object]], object | None]:
    """Return (columns, rows_as_dicts, optional_dataframe)."""
    ext = data_path.suffix.lower()

    # Try pandas first for rich format support (.xlsx, .dta, .sav, .parquet, .csv)
    try:
        import pandas as pd

        if ext in (".csv", ".tsv"):
            df = pd.read_csv(data_path, sep="\t" if ext == ".tsv" else ",")
        elif ext in (".xlsx", ".xls"):
            df = pd.read_excel(data_path)
        elif ext == ".dta":
            df = pd.read_stata(data_path)
        elif ext == ".sav":
            df = pd.read_spss(data_path)
        elif ext == ".json":
            df = pd.read_json(data_path)
        else:
            df = pd.read_csv(data_path)
        cols = [str(c) for c in df.columns]
        return cols, df.to_dict(orient="records"), df
    except ImportError:
        pass

    # Pure-stdlib fallback for CSV/TSV/JSON
    if ext in (".csv", ".tsv"):
        delim = "\t" if ext == ".tsv" else ","
        with data_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f, delimiter=delim)
            cols = list(reader.fieldnames or [])
            rows = list(reader)
        return cols, rows, None
    if ext == ".json":
        raw = json.loads(data_path.read_text(encoding="utf-8-sig"))
        if isinstance(raw, dict):
            raw = raw.get("rows") or raw.get("data") or []
        if not isinstance(raw, list) or not raw:
            raise ValueError("JSON input must be a non-empty array of row objects.")
        cols = list(dict.fromkeys(k for r in raw if isinstance(r, dict) for k in r.keys()))
        return cols, raw, None
    raise RuntimeError(
        f"Reading {ext} requires pandas (and openpyxl/pyreadstat). "
        "Install optional packages or export your dataset as CSV first."
    )


def _write_csv(path: pathlib.Path, cols: list[str], rows: list[dict[str, object]], col_map: dict[str, str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    headers = [col_map.get(c, c) for c in cols] if col_map else cols
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for r in rows:
            vals = []
            for c in cols:
                v = r.get(c, "")
                vals.append("" if v is None else v)
            w.writerow(vals)


def _try_write_dta(path: pathlib.Path, df: object | None, col_map: dict[str, str]) -> bool:
    if df is None:
        return False
    try:
        out_df = df.copy()
        out_df.columns = [col_map[str(c)] for c in out_df.columns]
        # pyreadstat handles modern Stata 15+ labels cleanly; pandas handles fallback
        try:
            import pyreadstat
            pyreadstat.write_dta(out_df, str(path))
        except ImportError:
            out_df.to_stata(path, write_index=False, version=118)
        return True
    except Exception:
        return False


def _try_write_sav(path: pathlib.Path, df: object | None, col_map: dict[str, str], var_labels: dict[str, str]) -> bool:
    if df is None:
        return False
    try:
        import pyreadstat
        out_df = df.copy()
        out_df.columns = [col_map[str(c)] for c in out_df.columns]
        labels = [var_labels.get(str(orig), str(orig)) for orig in df.columns]
        pyreadstat.write_sav(out_df, str(path), column_labels=labels)
        return True
    except Exception:
        return False


def _try_write_xlsx(path: pathlib.Path, df: object | None, cols: list[str], rows: list[dict[str, object]], col_map: dict[str, str]) -> bool:
    if df is not None:
        try:
            out_df = df.copy()
            out_df.columns = [col_map[str(c)] for c in out_df.columns]
            out_df.to_excel(path, index=False, sheet_name="data")
            return True
        except Exception:
            pass
    try:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "data"
        ws.append([col_map[c] for c in cols])
        for r in rows:
            ws.append([r.get(c, None) for c in cols])
        wb.save(path)
        return True
    except Exception:
        return False


def _infer_spec(cols: list[str], spec: dict | None) -> dict:
    s = dict(spec or {})
    col_map: dict[str, str] = {}
    used: set[str] = set()
    for c in cols:
        base = _safe_name(c)
        cand = base
        idx = 2
        while cand.lower() in used:
            suffix = f"_{idx}"
            cand = f"{base[:32 - len(suffix)]}{suffix}"
            idx += 1
        col_map[c] = cand
        used.add(cand.lower())

    def map_var(v: str | None) -> str:
        if not v:
            return ""
        return col_map.get(v, _safe_name(v))

    def map_list(vs: list[str] | None) -> list[str]:
        return [map_var(v) for v in (vs or []) if v]

    dep = map_var(s.get("dep_var") or (cols[0] if cols else ""))
    indep = map_list(s.get("indep_vars") or cols[1:4])
    controls = map_list(s.get("controls"))
    rhs = indep + controls
    return {
        "title": s.get("title") or "Quantitative Verification Bundle",
        "method": (s.get("method") or "ols").lower(),
        "dep_var": dep,
        "indep_vars": indep,
        "controls": controls,
        "rhs": rhs,
        "panel_id": map_var(s.get("panel_id")),
        "time_var": map_var(s.get("time_var")),
        "cluster_var": map_var(s.get("cluster_var")),
        "var_labels": s.get("var_labels") or {c: c for c in cols},
        "latent_constructs": s.get("latent_constructs") or {},
        "structural_paths": s.get("structural_paths") or [],
        "col_map": col_map,
    }


def _gen_stata(out_dir: pathlib.Path, cols: list[str], rows: list[dict[str, object]], df: object | None, cfg: dict) -> dict:
    d = out_dir / "verify_stata"
    d.mkdir(parents=True, exist_ok=True)
    csv_p = d / "data.csv"
    dta_p = d / "data.dta"
    do_p = d / "verify_stata.do"
    _write_csv(csv_p, cols, rows, cfg["col_map"])
    has_dta = _try_write_dta(dta_p, df, cfg["col_map"])

    load_cmd = 'use "data.dta", clear' if has_dta else 'import delimited "data.csv", clear varnames(1)'
    rhs = " ".join(cfg["rhs"])
    dep = cfg["dep_var"]
    lines = [
        "* ============================================================",
        f"* {cfg['title']} - Stata Verification Script",
        "* Generated by export_quant_bundle.py (compare vs Python output)",
        "* ============================================================",
        "clear all",
        "set more off",
        'capture log close',
        'log using "verify_stata.log", replace text',
        "",
        load_cmd,
        "describe",
        "summarize",
        "",
    ]
    if dep and rhs:
        if cfg["method"] in ("panel_fe", "panel_re", "panel") and cfg["panel_id"] and cfg["time_var"]:
            cl = f" vce(cluster {cfg['cluster_var']})" if cfg["cluster_var"] else " vce(robust)"
            lines += [
                f"* Panel setup ({cfg['panel_id']}, {cfg['time_var']})",
                f"capture confirm numeric variable {cfg['panel_id']}",
                f"if _rc encode {cfg['panel_id']}, gen(_panel_num)",
                f"else gen _panel_num = {cfg['panel_id']}",
                f"xtset _panel_num {cfg['time_var']}",
                "",
                f"xtreg {dep} {rhs}, fe",
                "estimates store fe_model",
                f"xtreg {dep} {rhs}, re",
                "estimates store re_model",
                "hausman fe_model re_model, sigmamore",
                f"xtreg {dep} {rhs}, fe{cl}",
                "",
            ]
        elif cfg["method"] in ("logit", "logistic"):
            cl = f", vce(cluster {cfg['cluster_var']})" if cfg["cluster_var"] else ", vce(robust)"
            lines += [f"logit {dep} {rhs}{cl}", "margins, dydx(*)", ""]
        else:
            cl = f", vce(cluster {cfg['cluster_var']})" if cfg["cluster_var"] else ", vce(robust)"
            lines += [
                f"regress {dep} {rhs}",
                "estat vif",
                "estat hettest",
                f"regress {dep} {rhs}{cl}",
                "",
            ]
    lines += ["log close", "exit, clear", ""]
    do_p.write_text("\n".join(lines), encoding="utf-8")
    return {"app": "stata", "dir": str(d), "native_file": "data.dta" if has_dta else "data.csv (fallback)", "script": "verify_stata.do"}


def _gen_spss(out_dir: pathlib.Path, cols: list[str], rows: list[dict[str, object]], df: object | None, cfg: dict) -> dict:
    d = out_dir / "verify_spss"
    d.mkdir(parents=True, exist_ok=True)
    csv_p = d / "data.csv"
    sav_p = d / "data.sav"
    sps_p = d / "verify_spss.sps"
    _write_csv(csv_p, cols, rows, cfg["col_map"])
    has_sav = _try_write_sav(sav_p, df, cfg["col_map"], cfg["var_labels"])

    dep = cfg["dep_var"]
    rhs = " ".join(cfg["rhs"])
    all_vars = " ".join([dep] + cfg["rhs"]) if dep else "ALL"
    if has_sav:
        load_block = ['GET FILE="data.sav".', "DATASET NAME verify_ds WINDOW=FRONT."]
    else:
        load_block = [
            "* Native .sav requires pyreadstat. Import data.csv via File > Import Data > CSV,",
            "* or install pyreadstat (pip install pyreadstat pandas) and re-run export_quant_bundle.py.",
        ]
    lines = [
        "* ============================================================.",
        f"* {cfg['title']} - SPSS Verification Syntax.",
        "* Open in IBM SPSS Statistics and press Run > All.",
        "* ============================================================.",
        *load_block,
        "",
        f"DESCRIPTIVES VARIABLES={all_vars}",
        "  /STATISTICS=MEAN STDDEV MIN MAX.",
        "",
        f"CORRELATIONS /VARIABLES={all_vars}",
        "  /PRINT=TWOTAIL NOSIG.",
        "",
    ]
    if dep and rhs:
        if cfg["method"] in ("logit", "logistic"):
            lines += [
                f"LOGISTIC REGRESSION VARIABLES {dep}",
                f"  /METHOD=ENTER {rhs}",
                "  /PRINT=GOODFIT CI(95).",
            ]
        else:
            lines += [
                "REGRESSION",
                "  /STATISTICS COEFF OUTS CI(95) R ANOVA COLLIN TOL",
                "  /RESIDUALS DURBIN HISTOGRAM(ZRESID)",
                f"  /DEPENDENT {dep}",
                f"  /METHOD=ENTER {rhs}.",
            ]
    lines.append("")
    sps_p.write_text("\n".join(lines), encoding="utf-8")
    return {"app": "spss", "dir": str(d), "native_file": "data.sav" if has_sav else "data.csv (install pyreadstat for .sav)", "script": "verify_spss.sps"}


def _gen_eviews(out_dir: pathlib.Path, cols: list[str], rows: list[dict[str, object]], df: object | None, cfg: dict) -> dict:
    d = out_dir / "verify_eviews"
    d.mkdir(parents=True, exist_ok=True)
    csv_p = d / "data.csv"
    xlsx_p = d / "data.xlsx"
    prg_p = d / "verify_eviews.prg"
    _write_csv(csv_p, cols, rows, cfg["col_map"])
    has_xlsx = _try_write_xlsx(xlsx_p, df, cols, rows, cfg["col_map"])

    imp_file = "data.xlsx" if has_xlsx else "data.csv"
    dep = cfg["dep_var"]
    rhs = " ".join(cfg["rhs"])
    lines = [
        f"' {cfg['title']} - EViews Verification Program",
        "' Open in EViews and click Run (ensure working directory matches this folder).",
        f"import \"{imp_file}\"",
        "summary",
    ]
    if dep and rhs:
        if cfg["method"] in ("panel_fe", "panel_re", "panel") and cfg["panel_id"] and cfg["time_var"]:
            lines += [
                f"pagestruct {cfg['panel_id']} @date({cfg['time_var']})",
                f"equation eq_fe.ls(cx=f, cov=cxwhite) {dep} c {rhs}",
                f"equation eq_re.ls(cx=r) {dep} c {rhs}",
                "eq_re.hausman",
            ]
        else:
            lines += [
                f"equation eq_ols.ls {dep} c {rhs}",
                "eq_ols.varinf",
                "eq_ols.hettest(type=white)",
                "eq_ols.auto(2)",
                f"equation eq_rob.ls(cov=white) {dep} c {rhs}",
            ]
    lines += ['save "verify_eviews.wf1"', ""]
    prg_p.write_text("\n".join(lines), encoding="utf-8")
    return {"app": "eviews", "dir": str(d), "native_file": imp_file, "script": "verify_eviews.prg"}


def _gen_r(out_dir: pathlib.Path, cols: list[str], rows: list[dict[str, object]], cfg: dict) -> dict:
    d = out_dir / "verify_r"
    d.mkdir(parents=True, exist_ok=True)
    csv_p = d / "data.csv"
    r_p = d / "verify_r.R"
    _write_csv(csv_p, cols, rows, cfg["col_map"])

    dep = cfg["dep_var"]
    rhs = " + ".join(cfg["rhs"]) if cfg["rhs"] else "1"
    lines = [
        f"# {cfg['title']} - R / RStudio Verification Script",
        "# data.csv also opens directly in Jamovi and JASP for GUI cross-checking.",
        'df <- read.csv("data.csv", stringsAsFactors = FALSE)',
        "str(df)",
        "summary(df)",
        "",
    ]
    if dep and cfg["rhs"]:
        if cfg["method"] in ("panel_fe", "panel_re", "panel") and cfg["panel_id"] and cfg["time_var"]:
            lines += [
                "# Requires: install.packages(c('plm', 'lmtest', 'sandwich'))",
                "library(plm); library(lmtest); library(sandwich)",
                f'pdata <- pdata.frame(df, index = c("{cfg["panel_id"]}", "{cfg["time_var"]}"))',
                f'fe <- plm({dep} ~ {rhs}, data = pdata, model = "within")',
                f're <- plm({dep} ~ {rhs}, data = pdata, model = "random")',
                "print(summary(fe))",
                "print(summary(re))",
                "print(phtest(fe, re))  # Hausman test",
                'print(coeftest(fe, vcov = vcovHC(fe, type = "HC1", cluster = "group")))',
            ]
        elif cfg["method"] in ("logit", "logistic"):
            lines += [
                f"m <- glm({dep} ~ {rhs}, data = df, family = binomial(link = 'logit'))",
                "print(summary(m))",
            ]
        else:
            lines += [
                f"m <- lm({dep} ~ {rhs}, data = df)",
                "print(summary(m))",
                "if (requireNamespace('car', quietly = TRUE)) print(car::vif(m))",
                "if (requireNamespace('sandwich', quietly = TRUE) && requireNamespace('lmtest', quietly = TRUE)) {",
                "  print(lmtest::coeftest(m, vcov = sandwich::vcovHC(m, type = 'HC1')))",
                "}",
            ]
    lines.append("")
    r_p.write_text("\n".join(lines), encoding="utf-8")
    return {"app": "r", "dir": str(d), "native_file": "data.csv", "script": "verify_r.R"}


def _gen_smartpls(out_dir: pathlib.Path, cols: list[str], rows: list[dict[str, object]], cfg: dict) -> dict:
    d = out_dir / "verify_smartpls"
    d.mkdir(parents=True, exist_ok=True)
    csv_p = d / "data_smartpls.csv"
    spec_p = d / "model_spec.md"
    _write_csv(csv_p, cols, rows, cfg["col_map"])

    constructs = cfg["latent_constructs"]
    paths = cfg["structural_paths"]
    md = [
        f"# SmartPLS Import Specification: {cfg['title']}",
        "",
        "SmartPLS does not have a public open-source MCP/CLI bridge, so import `data_smartpls.csv` directly into SmartPLS:",
        "1. Open SmartPLS -> **New Project** -> **Import data file** -> pick `data_smartpls.csv`.",
        "2. Verify missing-value markers and scale types (metric/ordinal).",
        "3. Build the latent constructs and paths listed below, then run **PLS-SEM Algorithm** and **Bootstrapping (5,000 subsamples)**.",
        "4. Compare outer loadings, Cronbach's Alpha, CR, AVE, HTMT, R-squared, path coefficients, and t-stats against your Python/R report.",
        "",
        "## Latent Constructs & Indicators",
    ]
    if constructs:
        for cname, inds in constructs.items():
            md.append(f"- **{cname}**: {', '.join(f'`{i}`' for i in inds)}")
    else:
        avail = ", ".join("`" + cfg["col_map"][c] + "`" for c in cols[:20])
        md.append(f"- *(Define constructs from available columns: {avail})*")
    md += ["", "## Structural Paths"]
    if paths:
        for p in paths:
            md.append(f"- {p}")
    elif cfg["dep_var"] and cfg["rhs"]:
        for x in cfg["rhs"]:
            md.append(f"- `{x}` -> `{cfg['dep_var']}`")
    else:
        md.append("- *(Add hypothesis paths `X -> Y` here.)*")
    md += [
        "",
        "## Free Cross-Check Alternative (R `seminr`)",
        "If you do not hold a SmartPLS license, replicate PLS-SEM in R using the open-source `seminr` package on `data_smartpls.csv`.",
        "",
    ]
    spec_p.write_text("\n".join(md), encoding="utf-8")
    return {"app": "smartpls", "dir": str(d), "native_file": "data_smartpls.csv", "script": "model_spec.md"}


def main() -> int:
    parser = argparse.ArgumentParser(description="Export Verify-Your-Own-App quantitative bundles (Stata, SPSS, EViews, R/Jamovi, SmartPLS).")
    parser.add_argument("data", type=pathlib.Path, help="Input dataset (.csv, .tsv, .json, .xlsx, .dta, .sav)")
    parser.add_argument("--spec", type=pathlib.Path, default=None, help="Optional JSON model spec (dep_var, indep_vars, controls, panel_id, time_var, method)")
    parser.add_argument("--apps", default="all", help="Comma-separated apps: stata,spss,eviews,r,smartpls or 'all'")
    parser.add_argument("--out", type=pathlib.Path, default=pathlib.Path("02. Data & Analysis/verify_bundles"), help="Output folder")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args()

    if not args.data.exists():
        print(f"[ERROR] Dataset not found: {args.data}", file=sys.stderr)
        return 1

    apps = list(ALL_APPS) if args.apps.strip().lower() == "all" else [a.strip().lower() for a in args.apps.split(",") if a.strip()]
    unknown = [a for a in apps if a not in ALL_APPS]
    if unknown:
        print(f"[ERROR] Unknown app(s): {', '.join(unknown)}. Valid: {', '.join(ALL_APPS)}", file=sys.stderr)
        return 1

    spec = json.loads(args.spec.read_text(encoding="utf-8-sig")) if args.spec and args.spec.exists() else None
    cols, rows, df = _load_dataset(args.data)
    cfg = _infer_spec(cols, spec)
    args.out.mkdir(parents=True, exist_ok=True)

    results = []
    for a in apps:
        if a == "stata":
            results.append(_gen_stata(args.out, cols, rows, df, cfg))
        elif a == "spss":
            results.append(_gen_spss(args.out, cols, rows, df, cfg))
        elif a == "eviews":
            results.append(_gen_eviews(args.out, cols, rows, df, cfg))
        elif a == "r":
            results.append(_gen_r(args.out, cols, rows, cfg))
        elif a == "smartpls":
            results.append(_gen_smartpls(args.out, cols, rows, cfg))

    readme_lines = [
        f"# Quantitative Verification Bundles: {cfg['title']}",
        "",
        f"Source dataset: `{args.data.name}` ({len(rows)} rows, {len(cols)} columns)",
        "",
        "| App | Folder | Data File | Script / Spec |",
        "|---|---|---|---|",
    ]
    for res in results:
        readme_lines.append(f"| {res['app'].upper()} | `{pathlib.Path(res['dir']).name}/` | `{res['native_file']}` | `{res['script']}` |")
    readme_lines += [
        "",
        "## Cross-Check Checklist",
        "- Verify sample size (`N`) and missing-value handling match Python output.",
        "- Compare coefficient signs, magnitudes, standard errors (robust/clustered), and `p`-values.",
        "- Save log/output files from your chosen software alongside the script for advisor auditability.",
        "",
    ]
    (args.out / "README_VERIFY.md").write_text("\n".join(readme_lines), encoding="utf-8")

    payload = {"source": str(args.data), "rows": len(rows), "cols": len(cols), "out": str(args.out), "bundles": results}
    if args.json:
        print(json.dumps(payload, indent=2, ensure_ascii=False))
    else:
        print(f"[OK] Exported {len(results)} quantitative verification bundle(s) -> {args.out}")
        for res in results:
            print(f"  - {res['app']:9s} | {res['native_file']} + {res['script']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
