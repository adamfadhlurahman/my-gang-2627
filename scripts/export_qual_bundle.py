#!/usr/bin/env python3
"""Export open-standard REFI-QDA qualitative verification bundles (MIT, stdlib-only).

Creates interoperability bundles compatible with major CAQDAS tools without
requiring any proprietary library or paid license:
  - project.qdpx       : REFI-QDA Project ZIP (XML + UTF-8 plain-text sources +
                         hierarchical codes + exact-offset PlainTextSelection codings + memos).
                         Opens in NVivo, ATLAS.ti, MAXQDA, and QualCoder.
  - codebook.qdc       : REFI-QDA standalone codebook XML (codes, hierarchy, colors, descriptions).
                         Compatible with NVivo, ATLAS.ti, MAXQDA, QualCoder, and Taguette workflows.
  - coding_matrix.csv  : UTF-8 BOM flat table of coded segments (for Excel / Dedoose).
  - coding_summary.md  : Audit summary including exact match rate & any unmatched quotes.

Zero external pip dependencies (100% Python stdlib).
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import pathlib
import sys
import uuid
import xml.etree.ElementTree as ET
import zipfile


NS_PROJECT = "urn:QDA-XML:project:1.0"
NS_CODEBOOK = "urn:QDA-XML:codebook:1.0"

DEFAULT_COLORS = [
    "#1D4ED8", "#B45309", "#0F766E", "#7C3AED",
    "#BE123C", "#0369A1", "#15803D", "#C2410C",
]

EXAMPLE_PROJECT = {
    "project_title": "Sample Qualitative Study",
    "author": "Researcher",
    "sources": [
        {
            "name": "Interview_P01.txt",
            "text": "Informant P01 explained that clear SOP guidance reduced compliance confusion during rollout. However, training schedules remained tight across regional offices.",
            "memo": "Senior policy officer, interviewed online.",
        },
        {
            "name": "Interview_P02.txt",
            "text": "Informant P02 emphasized leadership feedback and dashboard monitoring as key factors supporting consistent adoption.",
            "memo": "Operational manager.",
        },
    ],
    "codes": [
        {"name": "Implementation Drivers", "color": "#1D4ED8", "description": "Factors enabling adoption"},
        {"name": "SOP Clarity", "parent": "Implementation Drivers", "color": "#0F766E", "description": "Clarity of written procedures"},
        {"name": "Leadership Support", "parent": "Implementation Drivers", "color": "#0369A1", "description": "Active monitoring & sponsorship"},
        {"name": "Challenges", "color": "#BE123C", "description": "Barriers encountered during implementation"},
        {"name": "Training Constraint", "parent": "Challenges", "color": "#C2410C", "description": "Tight training window or limited capacity"},
    ],
    "codings": [
        {"source": "Interview_P01.txt", "code": "SOP Clarity", "quote": "clear SOP guidance reduced compliance confusion during rollout"},
        {"source": "Interview_P01.txt", "code": "Training Constraint", "quote": "training schedules remained tight across regional offices"},
        {"source": "Interview_P02.txt", "code": "Leadership Support", "quote": "leadership feedback and dashboard monitoring"},
    ],
    "memos": [
        {"name": "Analyst Reflection 01", "text": "Compare regional training bottlenecks across remaining informants before finalizing axial themes."},
    ],
}


def _guid() -> str:
    return str(uuid.uuid4()).upper()


def _iso_now() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _build_code_tree(codes: list[dict]) -> tuple[list[dict], dict[str, dict]]:
    """Assign GUIDs/colors and return (root_nodes, by_name_map)."""
    by_name: dict[str, dict] = {}
    for idx, c in enumerate(codes):
        name = str(c.get("name", "")).strip()
        if not name or name in by_name:
            continue
        by_name[name] = {
            "guid": _guid(),
            "name": name,
            "color": str(c.get("color") or DEFAULT_COLORS[idx % len(DEFAULT_COLORS)]),
            "description": str(c.get("description") or "").strip(),
            "parent": str(c.get("parent") or "").strip(),
            "children": [],
        }
    roots: list[dict] = []
    for node in by_name.values():
        p = node["parent"]
        if p and p in by_name and p != node["name"]:
            by_name[p]["children"].append(node)
        else:
            roots.append(node)
    return roots, by_name


def _emit_code_xml(parent_el: ET.Element, node: dict) -> None:
    el = ET.SubElement(
        parent_el,
        "Code",
        {
            "guid": node["guid"],
            "name": node["name"],
            "isCodable": "true",
            "color": node["color"],
        },
    )
    if node["description"]:
        desc = ET.SubElement(el, "Description")
        desc.text = node["description"]
    for ch in node["children"]:
        _emit_code_xml(el, ch)


def _find_quote_offsets(text: str, quote: str) -> tuple[int, int] | None:
    if not quote:
        return None
    idx = text.find(quote)
    if idx >= 0:
        return idx, idx + len(quote)
    # Case-insensitive fallback if whitespace matches
    low_idx = text.lower().find(quote.lower())
    if low_idx >= 0:
        return low_idx, low_idx + len(quote)
    return None


def _load_project_spec(spec_path: pathlib.Path | None, transcripts_dir: pathlib.Path | None) -> dict:
    if spec_path:
        data = json.loads(spec_path.read_text(encoding="utf-8-sig"))
        base = spec_path.parent
        for src in data.get("sources", []):
            if not src.get("text") and src.get("file"):
                fp = pathlib.Path(src["file"])
                if not fp.is_absolute():
                    fp = base / fp
                src["text"] = fp.read_text(encoding="utf-8-sig")
                if not src.get("name"):
                    src["name"] = fp.name
        return data

    if transcripts_dir:
        sources = []
        for p in sorted(transcripts_dir.iterdir()):
            if p.is_file() and p.suffix.lower() in (".txt", ".md"):
                sources.append({"name": p.name, "text": p.read_text(encoding="utf-8-sig")})
        return {
            "project_title": transcripts_dir.name,
            "author": "Researcher",
            "sources": sources,
            "codes": [],
            "codings": [],
            "memos": [],
        }

    raise ValueError("Provide either --spec <qual_project.json> or --transcripts-dir <folder>.")


def validate_qdpx_xml(qde_bytes: bytes) -> dict:
    """Parse generated project.qde and verify GUID integrity across references."""
    root = ET.fromstring(qde_bytes)
    ns = {"q": NS_PROJECT}
    defined_guids: set[str] = set()
    for el in root.iter():
        g = el.attrib.get("guid")
        if g:
            defined_guids.add(g)
    dangling = []
    for ref_el in root.findall(".//q:CodeRef", ns) + root.findall(".//q:NoteRef", ns):
        tg = ref_el.attrib.get("targetGUID", "")
        if tg not in defined_guids:
            dangling.append(tg)
    return {
        "valid_xml": True,
        "defined_guids": len(defined_guids),
        "dangling_refs": dangling,
    }


def export_qual_bundle(spec: dict, out_dir: pathlib.Path) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    now = _iso_now()
    user_guid = _guid()
    author = str(spec.get("author") or "Researcher")
    title = str(spec.get("project_title") or "Qualitative Project")

    # 1. Codebook hierarchy (shared by both .qdpx and .qdc)
    roots, codes_by_name = _build_code_tree(spec.get("codes", []))
    # Auto-register any codes referenced in codings[] that weren't declared in codes[]
    for cd in spec.get("codings", []):
        cname = str(cd.get("code") or "").strip()
        if cname and cname not in codes_by_name:
            node = {
                "guid": _guid(),
                "name": cname,
                "color": DEFAULT_COLORS[len(codes_by_name) % len(DEFAULT_COLORS)],
                "description": "",
                "parent": "",
                "children": [],
            }
            codes_by_name[cname] = node
            roots.append(node)

    # 2. Build standalone codebook.qdc
    cb_root = ET.Element(
        "CodeBook",
        {"xmlns": NS_CODEBOOK, "origin": "export_qual_bundle.py"},
    )
    cb_codes = ET.SubElement(cb_root, "Codes")
    for rnode in roots:
        _emit_code_xml(cb_codes, rnode)
    qdc_bytes = ET.tostring(cb_root, encoding="utf-8", xml_declaration=True)
    qdc_path = out_dir / "codebook.qdc"
    qdc_path.write_bytes(qdc_bytes)

    # 3. Build REFI-QDA project.qde + sources/*.txt inside project.qdpx
    ET.register_namespace("", NS_PROJECT)
    proj = ET.Element(
        f"{{{NS_PROJECT}}}Project",
        {
            "name": title,
            "origin": "export_qual_bundle.py",
            "creatingUserGUID": user_guid,
            "creationDateTime": now,
            "modifyingUserGUID": user_guid,
            "modifiedDateTime": now,
        },
    )
    users_el = ET.SubElement(proj, f"{{{NS_PROJECT}}}Users")
    ET.SubElement(users_el, f"{{{NS_PROJECT}}}User", {"guid": user_guid, "name": author})

    cb_el = ET.SubElement(proj, f"{{{NS_PROJECT}}}CodeBook")
    proj_codes = ET.SubElement(cb_el, f"{{{NS_PROJECT}}}Codes")
    for rnode in roots:
        _emit_code_xml(proj_codes, rnode)

    # Prepare sources and map codings by source name
    codings_by_src: dict[str, list[dict]] = {}
    for cd in spec.get("codings", []):
        sname = str(cd.get("source") or "").strip()
        codings_by_src.setdefault(sname, []).append(cd)

    sources_el = ET.SubElement(proj, f"{{{NS_PROJECT}}}Sources")
    notes_el = ET.SubElement(proj, f"{{{NS_PROJECT}}}Notes")
    zip_sources: list[tuple[str, bytes]] = []
    matched_rows: list[dict] = []
    unmatched: list[dict] = []

    for s in spec.get("sources", []):
        sname = str(s.get("name") or f"source_{len(zip_sources) + 1}.txt")
        text = str(s.get("text") or "").replace("\r\n", "\n")
        s_guid = _guid()
        internal_name = f"internal://{s_guid}.txt"
        zip_sources.append((f"sources/{s_guid}.txt", text.encode("utf-8")))

        ts_el = ET.SubElement(
            sources_el,
            f"{{{NS_PROJECT}}}TextSource",
            {
                "guid": s_guid,
                "name": sname,
                "plainTextPath": internal_name,
                "creatingUser": user_guid,
                "creationDateTime": now,
                "modifyingUser": user_guid,
                "modifiedDateTime": now,
            },
        )
        if s.get("memo"):
            m_guid = _guid()
            note = ET.SubElement(
                notes_el,
                f"{{{NS_PROJECT}}}Note",
                {
                    "guid": m_guid,
                    "name": f"Memo - {sname}",
                    "creatingUser": user_guid,
                    "creationDateTime": now,
                },
            )
            pt = ET.SubElement(note, f"{{{NS_PROJECT}}}PlainTextContent")
            pt.text = str(s["memo"])
            ET.SubElement(ts_el, f"{{{NS_PROJECT}}}NoteRef", {"targetGUID": m_guid})

        for cd in codings_by_src.get(sname, []):
            cname = str(cd.get("code") or "").strip()
            quote = str(cd.get("quote") or "")
            if "start" in cd and "end" in cd and isinstance(cd["start"], int) and isinstance(cd["end"], int):
                span = (cd["start"], cd["end"])
                if not quote:
                    quote = text[span[0]:span[1]]
            else:
                span = _find_quote_offsets(text, quote)

            if span is None or span[0] < 0 or span[1] > len(text) or span[1] <= span[0]:
                unmatched.append({"source": sname, "code": cname, "quote": quote[:120]})
                continue

            sel_el = ET.SubElement(
                ts_el,
                f"{{{NS_PROJECT}}}PlainTextSelection",
                {
                    "guid": _guid(),
                    "name": quote[:60],
                    "startPosition": str(span[0]),
                    "endPosition": str(span[1]),
                    "creatingUser": user_guid,
                    "creationDateTime": now,
                },
            )
            coding_el = ET.SubElement(
                sel_el,
                f"{{{NS_PROJECT}}}Coding",
                {
                    "guid": _guid(),
                    "creatingUser": user_guid,
                    "creationDateTime": now,
                },
            )
            ET.SubElement(coding_el, f"{{{NS_PROJECT}}}CodeRef", {"targetGUID": codes_by_name[cname]["guid"]})
            matched_rows.append({
                "source": sname,
                "code": cname,
                "parent_code": codes_by_name[cname]["parent"],
                "start": span[0],
                "end": span[1],
                "quote": text[span[0]:span[1]],
                "memo": str(cd.get("memo") or ""),
            })

    # Project-level memos
    for m in spec.get("memos", []):
        note = ET.SubElement(
            notes_el,
            f"{{{NS_PROJECT}}}Note",
            {
                "guid": _guid(),
                "name": str(m.get("name") or "Memo"),
                "creatingUser": user_guid,
                "creationDateTime": now,
            },
        )
        pt = ET.SubElement(note, f"{{{NS_PROJECT}}}PlainTextContent")
        pt.text = str(m.get("text") or "")

    qde_bytes = ET.tostring(proj, encoding="utf-8", xml_declaration=True)
    xml_check = validate_qdpx_xml(qde_bytes)
    assert not xml_check["dangling_refs"], f"Dangling REFI-QDA GUID refs: {xml_check['dangling_refs']}"

    qdpx_path = out_dir / "project.qdpx"
    with zipfile.ZipFile(qdpx_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("project.qde", qde_bytes)
        for arcname, payload in zip_sources:
            zf.writestr(arcname, payload)

    # 4. Excel / Dedoose CSV matrix (UTF-8 BOM so Excel opens Indonesian accents cleanly)
    csv_path = out_dir / "coding_matrix.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["source", "parent_code", "code", "start", "end", "quote", "memo"])
        w.writeheader()
        w.writerows(matched_rows)

    # 5. Summary & import guide
    summary_md = [
        f"# Qualitative Verification Bundle: {title}",
        "",
        f"- **Sources exported:** {len(zip_sources)}",
        f"- **Codes defined:** {len(codes_by_name)}",
        f"- **Coded segments matched:** {len(matched_rows)}",
        f"- **Unmatched quotes (flagged, NOT dropped silently):** {len(unmatched)}",
        f"- **REFI-QDA XML check:** `valid_xml={xml_check['valid_xml']}`, `dangling_refs={len(xml_check['dangling_refs'])}`",
        "",
        "## How to Open in Your Preferred App",
        "- **NVivo:** `File / Share > Import > REFI-QDA Project` -> select `project.qdpx` (or `codebook.qdc` for codes only).",
        "- **ATLAS.ti:** `File > Import > REFI-QDA Project Bundle` -> select `project.qdpx`.",
        "- **MAXQDA:** `Home > Team / Import > REFI-QDA Project` -> select `project.qdpx` (or `codebook.qdc`).",
        "- **QualCoder (Free, LGPL-3.0):** `Project > Import > REFI-QDA Project` -> select `project.qdpx`.",
        "- **Taguette (Free, BSD-3):** Reference `codebook.qdc` / `coding_matrix.csv` (Taguette exports `.qdc` only, no full `.qdpx` import).",
        "- **Dedoose / Excel:** Open or import `coding_matrix.csv`.",
        "",
    ]
    if unmatched:
        summary_md += ["## Unmatched Quotes (Fix Exact Text in Source Spec)", ""]
        for u in unmatched:
            summary_md.append(f"- `{u['source']}` / `{u['code']}`: \"{u['quote']}\"")
        summary_md.append("")
    (out_dir / "coding_summary.md").write_text("\n".join(summary_md), encoding="utf-8")

    return {
        "out": str(out_dir),
        "qdpx": str(qdpx_path),
        "qdc": str(qdc_path),
        "csv": str(csv_path),
        "sources": len(zip_sources),
        "codes": len(codes_by_name),
        "codings_matched": len(matched_rows),
        "codings_unmatched": len(unmatched),
        "xml_check": xml_check,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Export REFI-QDA (.qdpx / .qdc) qualitative bundles for NVivo, ATLAS.ti, MAXQDA, QualCoder, Dedoose/Excel.")
    parser.add_argument("--spec", type=pathlib.Path, default=None, help="Structured qualitative project JSON")
    parser.add_argument("--transcripts-dir", type=pathlib.Path, default=None, help="Folder of .txt/.md transcripts (creates project.qdpx ready for manual coding)")
    parser.add_argument("--dump-example", type=pathlib.Path, default=None, help="Write starter qual_project.example.json and exit")
    parser.add_argument("--out", type=pathlib.Path, default=pathlib.Path("02. Data & Analysis/verify_qual"), help="Output directory")
    parser.add_argument("--json", action="store_true", help="Print JSON summary")
    args = parser.parse_args()

    if args.dump_example:
        args.dump_example.parent.mkdir(parents=True, exist_ok=True)
        args.dump_example.write_text(json.dumps(EXAMPLE_PROJECT, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        print(f"[OK] Wrote example qualitative project spec -> {args.dump_example}")
        return 0

    spec = _load_project_spec(args.spec, args.transcripts_dir)
    res = export_qual_bundle(spec, args.out)
    if args.json:
        print(json.dumps(res, indent=2, ensure_ascii=False))
    else:
        print(
            f"[OK] Exported REFI-QDA bundle -> {res['out']} "
            f"(sources={res['sources']}, codes={res['codes']}, matched={res['codings_matched']}, unmatched={res['codings_unmatched']})"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
