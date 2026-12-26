"""Open-Access-first academic paper finder & verified local PDF downloader.

Zero API keys, zero MCP servers required (Python 3.10+ standard library only).

Default behavior (strictly anti-paywall & local-first):
1. Restricts search to legal Open-Access works (`--oa-only` ON by default).
2. Auto-downloads verified full-text PDFs into `01. Mitra & Referensi/` (`--download` ON by default).
3. Uses a 5-layer legal OA waterfall (OpenAlex locations, repo URL transforms for
   arXiv/PMC/bioRxiv/medRxiv/HAL/Zenodo, Semantic Scholar Graph API, optional
   Unpaywall when `--unpaywall-email` / `UNPAYWALL_EMAIL` is set, and OJS/DSpace
   `<meta name="citation_pdf_url">` discovery on OA landing pages).
   Never uses piracy sites or CAPTCHA/paywall bypasses.
4. Strictly verifies every downloaded file is a real binary PDF (`%PDF-` magic header,
   >= 10 KB, atomic temp-file replace) and rejects HTML/login/paywall error pages.
5. Writes `01. Mitra & Referensi/_download_manifest.json` marking each paper honestly as
   `DOWNLOADED_OK`, `LOCAL_CACHED`, `FAILED_OA_UNAVAILABLE`, or `PAYWALLED`.
6. By default, exports ONLY verified local PDFs to `zotero_map.json` / `.ris` / `.bib`
   so undownloadable abstracts never sneak into manuscript citations.
"""

from __future__ import annotations

import argparse
import datetime
import html
import json
import os
import pathlib
import re
import sys
import tempfile
import unicodedata
import urllib.error
import urllib.parse
import urllib.request

UA = "AGY-OpenAccess-ResearchClient/2.0 (+https://github.com/adamfadhlurahman)"
CSL_SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"
MANIFEST_NAME = "_download_manifest.json"
MIN_PDF_BYTES = 10_000
MAX_PDF_BYTES = 30 * 1024 * 1024
LOCAL_OK_STATUSES = ("DOWNLOADED_OK", "LOCAL_CACHED")


def _http_get_bytes(url: str, accept: str = "*/*", timeout: int = 20, max_bytes: int = MAX_PDF_BYTES) -> tuple[bytes, str, str]:
    """Fetch URL bytes, Content-Type, and final resolved URL."""
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": UA,
            "Accept": accept,
            "Accept-Language": "en-US,en;q=0.9,id;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        ctype = (resp.headers.get("Content-Type") or "").lower()
        final_url = resp.geturl() or url
        blob = resp.read(max_bytes + 1)
        if len(blob) > max_bytes:
            raise ValueError(f"File exceeds {max_bytes // (1024 * 1024)} MB safety cap")
        return blob, ctype, final_url


def _http_json(url: str, timeout: int = 18) -> dict:
    blob, _, _ = _http_get_bytes(url, accept="application/json", timeout=timeout, max_bytes=8 * 1024 * 1024)
    return json.loads(blob.decode("utf-8", errors="replace"))


def _reconstruct_abstract(inv_idx: dict | None) -> str:
    if not isinstance(inv_idx, dict) or not inv_idx:
        return ""
    max_pos = 0
    for positions in inv_idx.values():
        if positions:
            max_pos = max(max_pos, max(positions))
    words = [""] * (max_pos + 1)
    for word, positions in inv_idx.items():
        for pos in positions:
            if 0 <= pos < len(words):
                words[pos] = word
    return re.sub(r"\s+", " ", " ".join(w for w in words if w)).strip()


def _split_author_name(full_name: str) -> dict:
    parts = [p for p in full_name.strip().split() if p]
    if not parts:
        return {"literal": full_name}
    if len(parts) == 1:
        return {"family": parts[0]}
    return {"family": parts[-1], "given": " ".join(parts[:-1])}


def _clean_doi(raw: str | None) -> str:
    if not raw:
        return ""
    s = raw.strip()
    s = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", s, flags=re.I)
    return s.strip()


def _norm_title(title: str) -> str:
    nfkd = unicodedata.normalize("NFKD", title or "")
    plain = "".join(c for c in nfkd if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", " ", plain).strip()


def _make_item_key(csl_item: dict, existing: set[str]) -> str:
    authors = csl_item.get("author", [])
    fam = ""
    if authors:
        fam = authors[0].get("family") or authors[0].get("literal") or ""
    nfkd = unicodedata.normalize("NFKD", fam)
    ascii_fam = re.sub(r"[^A-Za-z]", "", "".join(c for c in nfkd if not unicodedata.combining(c))).upper()
    if not ascii_fam:
        ascii_fam = "REF"
    yr = ""
    dp = csl_item.get("issued", {}).get("date-parts", [[]])
    if dp and dp[0]:
        yr = str(dp[0][0])[:4]
    base = f"{ascii_fam[:12]}{yr or '0000'}"
    key = base
    idx = 2
    while key in existing:
        key = f"{base}_{idx}"
        idx += 1
    return key


def _safe_filename(name: str, max_len: int = 85) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", name or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned[:max_len].strip(" .")


def _is_valid_pdf_bytes(blob: bytes) -> bool:
    if not blob or len(blob) < MIN_PDF_BYTES:
        return False
    return blob[:1024].lstrip().startswith(b"%PDF-")


def _is_valid_pdf_file(path: pathlib.Path) -> bool:
    try:
        if not path.is_file() or path.stat().st_size < MIN_PDF_BYTES:
            return False
        with path.open("rb") as fh:
            head = fh.read(1024)
        return head.lstrip().startswith(b"%PDF-")
    except OSError:
        return False


def _add_unique(urls: list[str], url: str | None) -> None:
    u = (url or "").strip()
    if u and u.startswith(("http://", "https://")) and u not in urls:
        urls.append(u)


def _derive_repo_pdf_urls(raw_url: str) -> list[str]:
    """Derive direct legal PDF URLs from known Open-Access repository landing URLs."""
    out: list[str] = []
    u = (raw_url or "").strip()
    if not u:
        return out
    low = u.lower()

    # arXiv abs/html -> pdf
    m_ax = re.search(r"arxiv\.org/(?:abs|html|pdf)/([0-9]{4}\.[0-9]{4,5}(?:v\d+)?|[a-z\-]+/[0-9]{7}(?:v\d+)?)", u, re.I)
    if m_ax:
        ax_id = re.sub(r"\.pdf$", "", m_ax.group(1), flags=re.I)
        _add_unique(out, f"https://arxiv.org/pdf/{ax_id}.pdf")

    # PubMed Central / Europe PMC -> Europe PMC PDF renderer
    m_pmc = re.search(r"(?:pmc\.ncbi\.nlm\.nih\.gov|ncbi\.nlm\.nih\.gov/pmc|europepmc\.org)/(?:articles|article/PMC)/?(PMC\d+)", u, re.I)
    if m_pmc:
        pmcid = m_pmc.group(1).upper()
        _add_unique(out, f"https://europepmc.org/backend/ptpmcrender.fcgi?accid={pmcid}&blobtype=pdf")

    # bioRxiv / medRxiv -> .full.pdf
    if ("biorxiv.org/content/" in low or "medrxiv.org/content/" in low) and not low.endswith(".pdf"):
        clean = u.split("?")[0].rstrip("/")
        _add_unique(out, f"{clean}.full.pdf")

    # HAL open archive -> /document
    if re.match(r"^https?://hal(?:\.science|-archives-ouvertes\.fr)/hal-\d+(?:v\d+)?/?$", u, re.I):
        _add_unique(out, u.rstrip("/") + "/document")

    # OJS view URL -> download hint
    m_ojs = re.search(r"^(https?://[^/]+.*?/article/view/\d+/\d+)/?$", u, re.I)
    if m_ojs:
        _add_unique(out, m_ojs.group(1).replace("/article/view/", "/article/download/"))

    return out


def _collect_openalex_oa(work: dict) -> tuple[bool, list[str], list[str]]:
    """Collect (is_oa, pdf_candidates, landing_candidates) across ALL OpenAlex locations."""
    pdf_candidates: list[str] = []
    landing_candidates: list[str] = []
    oa_info = work.get("open_access") or {}
    is_oa = bool(oa_info.get("is_oa"))

    # Prioritize best_oa_location first, then all remaining locations
    locs = []
    if isinstance(work.get("best_oa_location"), dict):
        locs.append(work["best_oa_location"])
    for loc in work.get("locations") or []:
        if isinstance(loc, dict) and loc is not work.get("best_oa_location"):
            locs.append(loc)

    for loc in locs:
        if not (loc.get("is_oa") or loc is work.get("best_oa_location")):
            continue
        is_oa = True
        p_url = loc.get("pdf_url") or ""
        l_url = loc.get("landing_page_url") or ""
        if p_url:
            _add_unique(pdf_candidates, p_url)
            for derived in _derive_repo_pdf_urls(p_url):
                _add_unique(pdf_candidates, derived)
        if l_url:
            for derived in _derive_repo_pdf_urls(l_url):
                _add_unique(pdf_candidates, derived)
            _add_unique(landing_candidates, l_url)

    oa_url = oa_info.get("oa_url") or ""
    if oa_url:
        if oa_url.lower().split("?")[0].endswith(".pdf"):
            _add_unique(pdf_candidates, oa_url)
        else:
            for derived in _derive_repo_pdf_urls(oa_url):
                _add_unique(pdf_candidates, derived)
            _add_unique(landing_candidates, oa_url)

    return is_oa, pdf_candidates, landing_candidates


def _parse_openalex_work(w: dict) -> dict:
    title = (w.get("title") or "").strip()
    yr = w.get("publication_year") or ""
    doi = _clean_doi(w.get("doi"))
    authors_raw = [
        au.get("author", {}).get("display_name", "")
        for au in w.get("authorships", [])
        if au.get("author", {}).get("display_name")
    ]
    best_loc = w.get("best_oa_location") or w.get("primary_location") or {}
    src = (w.get("primary_location") or {}).get("source") or {}
    journal = src.get("display_name") or (best_loc.get("source") or {}).get("display_name") or ""
    biblio = w.get("biblio") or {}
    is_oa, pdf_candidates, landing_candidates = _collect_openalex_oa(w)

    pages = ""
    if biblio.get("first_page"):
        pages = f"{biblio['first_page']}-{biblio['last_page']}" if biblio.get("last_page") else str(biblio["first_page"])

    csl = {
        "type": "article-journal" if journal else "article",
        "title": title,
        "container-title": journal,
        "volume": str(biblio.get("volume") or ""),
        "issue": str(biblio.get("issue") or ""),
        "page": pages,
        "DOI": doi,
        "URL": f"https://doi.org/{doi}" if doi else (w.get("id") or ""),
        "author": [_split_author_name(a) for a in authors_raw],
        "issued": {"date-parts": [[int(yr)]]} if yr else {},
    }
    return {
        "source": "openalex",
        "title": title,
        "year": yr,
        "authors": authors_raw,
        "journal": journal,
        "doi": doi,
        "citations": w.get("cited_by_count", 0),
        "is_oa": is_oa,
        "oa_status": (w.get("open_access") or {}).get("oa_status") or ("oa" if is_oa else "closed"),
        "pdf_url": pdf_candidates[0] if pdf_candidates else "",
        "pdf_candidates": pdf_candidates,
        "landing_candidates": landing_candidates,
        "abstract": _reconstruct_abstract(w.get("abstract_inverted_index")),
        "csl": csl,
    }


def fetch_openalex_doi(doi: str) -> dict | None:
    clean = _clean_doi(doi)
    if not clean:
        return None
    url = f"https://api.openalex.org/works/https://doi.org/{urllib.parse.quote(clean, safe='/')}"
    try:
        data = _http_json(url, timeout=16)
    except Exception:
        return None
    if not isinstance(data, dict) or not data.get("title"):
        return None
    return _parse_openalex_work(data)


def fetch_semantic_scholar_oa(doi: str) -> tuple[bool, list[str]]:
    clean = _clean_doi(doi)
    if not clean:
        return False, []
    fields = "isOpenAccess,openAccessPdf,externalIds"
    url = f"https://api.semanticscholar.org/graph/v1/paper/DOI:{urllib.parse.quote(clean, safe='/')}?fields={fields}"
    try:
        data = _http_json(url, timeout=12)
    except Exception:
        return False, []
    urls: list[str] = []
    is_oa = bool(data.get("isOpenAccess"))
    oa_pdf = data.get("openAccessPdf") or {}
    if isinstance(oa_pdf, dict) and oa_pdf.get("url"):
        is_oa = True
        _add_unique(urls, oa_pdf["url"])
        for d in _derive_repo_pdf_urls(oa_pdf["url"]):
            _add_unique(urls, d)
    ext = data.get("externalIds") or {}
    if ext.get("ArXiv"):
        is_oa = True
        _add_unique(urls, f"https://arxiv.org/pdf/{ext['ArXiv']}.pdf")
    if ext.get("PubMedCentral"):
        pmc = str(ext["PubMedCentral"]).upper()
        if not pmc.startswith("PMC"):
            pmc = "PMC" + pmc
        is_oa = True
        _add_unique(urls, f"https://europepmc.org/backend/ptpmcrender.fcgi?accid={pmc}&blobtype=pdf")
    return is_oa, urls


def fetch_unpaywall_oa(doi: str, email: str) -> tuple[bool, list[str], list[str]]:
    """Query legal Unpaywall API only when caller explicitly supplies a contact email."""
    clean = _clean_doi(doi)
    if not clean or not email:
        return False, [], []
    url = f"https://api.unpaywall.org/v2/{urllib.parse.quote(clean, safe='/')}?email={urllib.parse.quote(email)}"
    try:
        data = _http_json(url, timeout=12)
    except Exception:
        return False, [], []
    is_oa = bool(data.get("is_oa"))
    pdf_urls: list[str] = []
    landing_urls: list[str] = []
    locs = []
    if isinstance(data.get("best_oa_location"), dict):
        locs.append(data["best_oa_location"])
    for loc in data.get("oa_locations") or []:
        if isinstance(loc, dict):
            locs.append(loc)
    for loc in locs:
        if loc.get("url_for_pdf"):
            _add_unique(pdf_urls, loc["url_for_pdf"])
        if loc.get("url_for_landing_page"):
            l_url = loc["url_for_landing_page"]
            for d in _derive_repo_pdf_urls(l_url):
                _add_unique(pdf_urls, d)
            _add_unique(landing_urls, l_url)
    return is_oa, pdf_urls, landing_urls


def probe_landing_page_pdf_urls(landing_url: str) -> list[str]:
    """Read legal OA meta tags (citation_pdf_url) from OJS/DSpace/ePrints HTML pages."""
    urls: list[str] = []
    try:
        blob, ctype, final_url = _http_get_bytes(landing_url, accept="text/html,application/xhtml+xml", timeout=12, max_bytes=750_000)
    except Exception:
        return urls
    if "pdf" in ctype and _is_valid_pdf_bytes(blob):
        _add_unique(urls, final_url)
        return urls
    if "html" not in ctype and "<meta" not in blob[:20_000].decode("latin-1", errors="ignore").lower():
        return urls
    text = blob.decode("utf-8", errors="ignore")
    for pattern in (
        r'<meta[^>]+name=["\']citation_pdf_url["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']citation_pdf_url["\']',
        r'<meta[^>]+name=["\']eprints\.document_url["\'][^>]+content=["\']([^"\']+)["\']',
    ):
        for m in re.finditer(pattern, text, re.I):
            cand = urllib.parse.urljoin(final_url, html.unescape(m.group(1).strip()))
            _add_unique(urls, cand)
    return urls


def fetch_crossref_doi(doi: str) -> dict | None:
    clean = _clean_doi(doi)
    if not clean:
        return None
    oa_paper = fetch_openalex_doi(clean)
    cr_paper: dict | None = None
    try:
        url = f"https://api.crossref.org/works/{urllib.parse.quote(clean, safe='/')}"
        data = _http_json(url, timeout=16)
        msg = data.get("message", {})
        if msg:
            authors = []
            for a in msg.get("author", []):
                fam = a.get("family")
                giv = a.get("given")
                if fam:
                    entry = {"family": fam}
                    if giv:
                        entry["given"] = giv
                    authors.append(entry)
                elif a.get("name"):
                    authors.append({"literal": a["name"]})
            yr = None
            for k in ("published-print", "published-online", "issued", "created"):
                dp = msg.get(k, {}).get("date-parts", [[]])
                if dp and dp[0] and dp[0][0]:
                    yr = int(dp[0][0])
                    break
            title = html.unescape((msg.get("title") or [""])[0])
            journal = html.unescape((msg.get("container-title") or [""])[0])
            abstract = html.unescape(re.sub(r"<[^>]+>", " ", msg.get("abstract") or ""))
            abstract = re.sub(r"\s+", " ", abstract).strip()
            cr_links = []
            for lk in msg.get("link") or []:
                if isinstance(lk, dict) and "pdf" in (lk.get("content-type") or "").lower() and lk.get("URL"):
                    _add_unique(cr_links, lk["URL"])
            csl = {
                "type": "article-journal" if journal else "article",
                "title": title,
                "container-title": journal,
                "volume": str(msg.get("volume") or ""),
                "issue": str(msg.get("issue") or ""),
                "page": str(msg.get("page") or ""),
                "DOI": clean,
                "URL": f"https://doi.org/{clean}",
                "author": authors,
                "issued": {"date-parts": [[yr]]} if yr else {},
            }
            cr_paper = {
                "source": "crossref",
                "title": title,
                "year": yr or "",
                "authors": [
                    f"{a.get('given', '')} {a.get('family', a.get('literal', ''))}".strip()
                    for a in authors
                ],
                "journal": journal,
                "doi": clean,
                "citations": msg.get("is-referenced-by-count", 0),
                "is_oa": False,
                "oa_status": "unknown",
                "pdf_url": cr_links[0] if cr_links else "",
                "pdf_candidates": cr_links,
                "landing_candidates": [f"https://doi.org/{clean}"],
                "abstract": abstract,
                "csl": csl,
            }
    except Exception:
        cr_paper = None

    if oa_paper and cr_paper:
        # Keep authoritative CrossRef bibliographic CSL fields, merge OpenAlex OA URLs + abstract
        merged = dict(oa_paper)
        for field in ("volume", "issue", "page"):
            if cr_paper["csl"].get(field):
                merged["csl"][field] = cr_paper["csl"][field]
        if not merged.get("abstract") and cr_paper.get("abstract"):
            merged["abstract"] = cr_paper["abstract"]
        for u in cr_paper.get("pdf_candidates", []):
            _add_unique(merged["pdf_candidates"], u)
        return merged
    return oa_paper or cr_paper


def search_openalex(
    query: str,
    limit: int = 8,
    year_from: int | None = None,
    year_to: int | None = None,
    oa_only: bool = True,
) -> list[dict]:
    params = {
        "search": query,
        "per-page": str(min(max(limit, 1), 40)),
        "sort": "relevance_score:desc",
    }
    filters = []
    if year_from and year_to:
        filters.append(f"publication_year:{year_from}-{year_to}")
    elif year_from:
        filters.append(f"publication_year:>={year_from}")
    elif year_to:
        filters.append(f"publication_year:<={year_to}")
    if oa_only:
        filters.append("is_oa:true")
    if filters:
        params["filter"] = ",".join(filters)

    url = "https://api.openalex.org/works?" + urllib.parse.urlencode(params)
    data = _http_json(url)
    return [_parse_openalex_work(w) for w in data.get("results", [])]


def search_crossref(query: str, limit: int = 8, year_from: int | None = None) -> list[dict]:
    params = {"query": query, "rows": str(min(max(limit, 1), 20))}
    if year_from:
        params["filter"] = f"from-pub-date:{year_from}"
    url = "https://api.crossref.org/works?" + urllib.parse.urlencode(params)
    data = _http_json(url)
    out = []
    for msg in data.get("message", {}).get("items", []):
        doi = _clean_doi(msg.get("DOI"))
        authors = []
        authors_raw = []
        for a in msg.get("author", []):
            fam = a.get("family")
            giv = a.get("given")
            if fam:
                entry = {"family": fam}
                if giv:
                    entry["given"] = giv
                authors.append(entry)
                authors_raw.append(f"{giv or ''} {fam}".strip())
        yr = ""
        dp = msg.get("issued", {}).get("date-parts", [[]])
        if dp and dp[0] and dp[0][0]:
            yr = int(dp[0][0])
        title = html.unescape((msg.get("title") or [""])[0])
        journal = html.unescape((msg.get("container-title") or [""])[0])
        csl = {
            "type": "article-journal" if journal else "article",
            "title": title,
            "container-title": journal,
            "volume": str(msg.get("volume") or ""),
            "issue": str(msg.get("issue") or ""),
            "page": str(msg.get("page") or ""),
            "DOI": doi,
            "URL": f"https://doi.org/{doi}" if doi else "",
            "author": authors,
            "issued": {"date-parts": [[yr]]} if yr else {},
        }
        out.append(
            {
                "source": "crossref",
                "title": title,
                "year": yr,
                "authors": authors_raw,
                "journal": journal,
                "doi": doi,
                "citations": msg.get("is-referenced-by-count", 0),
                "is_oa": False,
                "oa_status": "unknown",
                "pdf_url": "",
                "pdf_candidates": [],
                "landing_candidates": [f"https://doi.org/{doi}"] if doi else [],
                "abstract": "",
                "csl": csl,
            }
        )
    return out


def _load_manifest(out_dir: pathlib.Path) -> dict:
    mpath = out_dir / MANIFEST_NAME
    if not mpath.exists():
        return {"version": 2, "papers": {}}
    try:
        data = json.loads(mpath.read_text(encoding="utf-8-sig"))
        if isinstance(data, dict) and isinstance(data.get("papers"), dict):
            return data
    except Exception:
        pass
    return {"version": 2, "papers": {}}


def _save_manifest(out_dir: pathlib.Path, manifest: dict) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    mpath = out_dir / MANIFEST_NAME
    mpath.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _paper_manifest_key(paper: dict) -> str:
    doi = _clean_doi(paper.get("doi")).lower()
    if doi:
        return f"doi:{doi}"
    return f"title:{_norm_title(paper.get('title', ''))}"


def _build_pdf_filename(paper: dict) -> str:
    first_auth = "Unknown"
    if paper.get("authors"):
        first_auth = paper["authors"][0].split()[-1]
    yr = str(paper.get("year") or "n.d.")
    short_t = _safe_filename(paper.get("title", "Paper"), max_len=60)
    return _safe_filename(f"{first_auth} ({yr}) - {short_t}", max_len=100) + ".pdf"


def _find_cached_pdf(paper: dict, out_dir: pathlib.Path, manifest: dict) -> pathlib.Path | None:
    key = _paper_manifest_key(paper)
    entry = manifest.get("papers", {}).get(key)
    if entry and entry.get("local_pdf"):
        p = pathlib.Path(entry["local_pdf"])
        if _is_valid_pdf_file(p):
            return p
    candidate = out_dir / _build_pdf_filename(paper)
    if _is_valid_pdf_file(candidate):
        return candidate
    return None


def _try_download_candidate(url: str, target: pathlib.Path) -> tuple[bool, int, str]:
    """Attempt downloading a single PDF URL. Returns (ok, bytes, error_reason)."""
    for accept in ("application/pdf,*/*;q=0.8", "*/*"):
        try:
            blob, ctype, _ = _http_get_bytes(url, accept=accept, timeout=22, max_bytes=MAX_PDF_BYTES)
        except urllib.error.HTTPError as e:
            if e.code in (403, 406) and accept != "*/*":
                continue
            return False, 0, f"HTTP {e.code}"
        except Exception as e:
            return False, 0, type(e).__name__

        if not _is_valid_pdf_bytes(blob):
            if "html" in ctype or blob[:200].lstrip().lower().startswith((b"<!doctype", b"<html")):
                return False, 0, "HTML/paywall page instead of PDF"
            return False, 0, f"Invalid/stub PDF ({len(blob)} bytes)"

        target.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".dl_", suffix=".pdf.part", dir=str(target.parent))
        try:
            with os.fdopen(fd, "wb") as fh:
                fh.write(blob)
            os.replace(tmp_name, target)
        except Exception:
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
            raise
        return True, len(blob), ""
    return False, 0, "Rejected"


def download_oa_pdf(
    paper: dict,
    out_dir: pathlib.Path,
    manifest: dict,
    unpaywall_email: str = "",
    use_external_fallbacks: bool = True,
) -> tuple[str, pathlib.Path | None, str, str]:
    """Try legal OA mirrors in priority order and verify real PDF bytes.

    Returns (status, local_path, source_url, reason).
    """
    cached = _find_cached_pdf(paper, out_dir, manifest)
    if cached:
        return "LOCAL_CACHED", cached, "", ""

    pdf_urls: list[str] = list(paper.get("pdf_candidates") or [])
    if paper.get("pdf_url"):
        _add_unique(pdf_urls, paper["pdf_url"])
    landing_urls: list[str] = list(paper.get("landing_candidates") or [])

    target = out_dir / _build_pdf_filename(paper)
    last_err = ""

    # Tier 1: Try OpenAlex / CrossRef direct PDF URLs
    for url in pdf_urls:
        ok, _, err = _try_download_candidate(url, target)
        if ok:
            return "DOWNLOADED_OK", target, url, ""
        last_err = err

    # Tier 2: Semantic Scholar & optional Unpaywall OA discovery
    doi = _clean_doi(paper.get("doi"))
    extra_pdfs: list[str] = []
    if use_external_fallbacks and doi:
        s2_oa, s2_urls = fetch_semantic_scholar_oa(doi)
        if s2_oa:
            paper["is_oa"] = True
        for u in s2_urls:
            if u not in pdf_urls:
                _add_unique(extra_pdfs, u)
        if unpaywall_email:
            up_oa, up_pdfs, up_landings = fetch_unpaywall_oa(doi, unpaywall_email)
            if up_oa:
                paper["is_oa"] = True
            for u in up_pdfs:
                if u not in pdf_urls:
                    _add_unique(extra_pdfs, u)
            for lu in up_landings:
                _add_unique(landing_urls, lu)

    for url in extra_pdfs:
        ok, _, err = _try_download_candidate(url, target)
        if ok:
            return "DOWNLOADED_OK", target, url, ""
        last_err = err

    # Tier 3: Probe legal OA landing pages (OJS/DSpace/ePrints citation_pdf_url)
    if use_external_fallbacks and paper.get("is_oa"):
        for l_url in landing_urls[:3]:
            for cand in probe_landing_page_pdf_urls(l_url):
                if cand in pdf_urls or cand in extra_pdfs:
                    continue
                ok, _, err = _try_download_candidate(cand, target)
                if ok:
                    return "DOWNLOADED_OK", target, cand, ""
                last_err = err

    if not paper.get("is_oa"):
        return "PAYWALLED", None, "", last_err or "No legal Open-Access PDF found"
    return "FAILED_OA_UNAVAILABLE", None, "", last_err or "OA URLs blocked or non-PDF"


def _record_manifest(manifest: dict, paper: dict, status: str, local_pdf: pathlib.Path | None, source_url: str, reason: str) -> None:
    key = _paper_manifest_key(paper)
    manifest.setdefault("papers", {})[key] = {
        "status": status,
        "title": paper.get("title", ""),
        "year": paper.get("year", ""),
        "doi": _clean_doi(paper.get("doi")),
        "is_oa": bool(paper.get("is_oa")),
        "local_pdf": str(local_pdf) if local_pdf else "",
        "pdf_size_bytes": int(local_pdf.stat().st_size) if (local_pdf and local_pdf.exists()) else 0,
        "source_url": source_url,
        "reason": reason,
        "checked_at": datetime.datetime.now().isoformat(timespec="seconds"),
    }


def export_to_zotero_map(papers: list[dict], map_path: pathlib.Path, enrich_crossref: bool = True) -> int:
    if map_path.exists():
        zmap = json.loads(map_path.read_text(encoding="utf-8"))
    else:
        zmap = {
            "collection_key": "",
            "user_uri_prefix": "http://zotero.org/users/0/items/",
            "csl_schema": CSL_SCHEMA,
            "items": {},
        }
    items = zmap.setdefault("items", {})
    prefix = zmap.get("user_uri_prefix", "http://zotero.org/users/0/items/")
    existing_dois = {_clean_doi(v.get("DOI")).lower(): k for k, v in items.items() if v.get("DOI")}

    added = 0
    for p in papers:
        csl = dict(p.get("csl") or {})
        doi = _clean_doi(csl.get("DOI") or p.get("doi"))
        if enrich_crossref and doi and (not csl.get("page") or not csl.get("volume")):
            try:
                cr = fetch_crossref_doi(doi)
                if cr and cr.get("csl"):
                    csl = cr["csl"]
            except Exception:
                pass
        if doi and doi.lower() in existing_dois:
            continue
        key = _make_item_key(csl, set(items.keys()))
        csl["id"] = f"{prefix}{key}"
        items[key] = csl
        if doi:
            existing_dois[doi.lower()] = key
        added += 1

    map_path.parent.mkdir(parents=True, exist_ok=True)
    map_path.write_text(json.dumps(zmap, ensure_ascii=False, indent=2), encoding="utf-8")
    return added


def export_to_ris(papers: list[dict], ris_path: pathlib.Path) -> int:
    blocks = []
    for p in papers:
        csl = p.get("csl") or {}
        lines = ["TY  - JOUR" if csl.get("type") == "article-journal" else "TY  - GEN"]
        if csl.get("title"):
            lines.append(f"TI  - {csl['title']}")
        for a in csl.get("author", []):
            fam = a.get("family") or a.get("literal") or ""
            giv = a.get("given") or ""
            lines.append(f"AU  - {fam}, {giv}".strip(", ") if giv else f"AU  - {fam}")
        dp = csl.get("issued", {}).get("date-parts", [[]])
        if dp and dp[0]:
            lines.append(f"PY  - {dp[0][0]}")
        if csl.get("container-title"):
            lines.append(f"JO  - {csl['container-title']}")
        if csl.get("volume"):
            lines.append(f"VL  - {csl['volume']}")
        if csl.get("issue"):
            lines.append(f"IS  - {csl['issue']}")
        if csl.get("page"):
            pgs = str(csl["page"]).split("-")
            lines.append(f"SP  - {pgs[0].strip()}")
            if len(pgs) > 1 and pgs[1].strip():
                lines.append(f"EP  - {pgs[1].strip()}")
        if csl.get("DOI"):
            lines.append(f"DO  - {csl['DOI']}")
        if csl.get("URL"):
            lines.append(f"UR  - {csl['URL']}")
        lines.append("ER  - ")
        blocks.append("\n".join(lines))
    ris_path.parent.mkdir(parents=True, exist_ok=True)
    ris_path.write_text("\n\n".join(blocks) + "\n", encoding="utf-8")
    return len(blocks)


def export_to_bibtex(papers: list[dict], bib_path: pathlib.Path) -> int:
    used: set[str] = set()
    entries = []
    for p in papers:
        csl = p.get("csl") or {}
        key = _make_item_key(csl, used)
        used.add(key)
        auth_parts = []
        for a in csl.get("author", []):
            fam = a.get("family") or a.get("literal") or ""
            giv = a.get("given") or ""
            auth_parts.append(f"{fam}, {giv}" if giv else fam)
        dp = csl.get("issued", {}).get("date-parts", [[]])
        yr = str(dp[0][0]) if dp and dp[0] else ""
        lines = [f"@article{{{key},"]
        if auth_parts:
            lines.append(f"  author = {{{' and '.join(auth_parts)}}},")
        if csl.get("title"):
            lines.append(f"  title = {{{{{csl['title']}}}}},")
        if csl.get("container-title"):
            lines.append(f"  journal = {{{csl['container-title']}}},")
        if yr:
            lines.append(f"  year = {{{yr}}},")
        if csl.get("volume"):
            lines.append(f"  volume = {{{csl['volume']}}},")
        if csl.get("issue"):
            lines.append(f"  number = {{{csl['issue']}}},")
        if csl.get("page"):
            lines.append(f"  pages = {{{str(csl['page']).replace('-', '--')}}},")
        if csl.get("DOI"):
            lines.append(f"  doi = {{{csl['DOI']}}},")
        if csl.get("URL"):
            lines.append(f"  url = {{{csl['URL']}}},")
        lines.append("}")
        entries.append("\n".join(lines))
    bib_path.parent.mkdir(parents=True, exist_ok=True)
    bib_path.write_text("\n\n".join(entries) + "\n", encoding="utf-8")
    return len(entries)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Open-Access-first academic paper finder & verified local PDF downloader (zero MCP needed)."
    )
    parser.add_argument("query_pos", nargs="?", default="", help="Search keywords")
    parser.add_argument("--query", "-q", dest="query_flag", default="", help="Search keywords (alternative flag)")
    parser.add_argument("--doi", default="", help="Look up a single exact DOI (OpenAlex + CrossRef + OA PDF)")
    parser.add_argument("--limit", type=int, default=8, help="Target number of verified papers (default: 8, max: 25)")
    parser.add_argument("--year-from", "--from-year", dest="year_from", type=int, default=None, help="Minimum publication year")
    parser.add_argument("--year-to", "--to-year", dest="year_to", type=int, default=None, help="Maximum publication year")
    parser.add_argument("--oa-only", action="store_true", default=True, help="Open-Access only (DEFAULT: ON)")
    parser.add_argument("--include-paywalled", action="store_true", help="Also list non-OA metadata (marked PAYWALLED, never auto-exported)")
    parser.add_argument("--source", choices=["auto", "openalex", "crossref"], default="auto", help="Primary API source")
    parser.add_argument("--download", "--download-oa", dest="download", nargs="?", const="01. Mitra & Referensi", default="01. Mitra & Referensi", help="Target folder for verified OA PDFs (default: '01. Mitra & Referensi')")
    parser.add_argument("--no-download", action="store_true", help="Search metadata only without downloading PDFs")
    parser.add_argument("--unpaywall-email", default=os.environ.get("UNPAYWALL_EMAIL", ""), help="Optional real email for Unpaywall OA lookup")
    parser.add_argument("--export-zotero-map", "--export-zotero", dest="export_zotero_map", type=pathlib.Path, default=None, help="Merge verified local-PDF references into zotero_map.json")
    parser.add_argument("--export-ris", type=pathlib.Path, default=None, help="Export verified references as .ris")
    parser.add_argument("--export-bib", type=pathlib.Path, default=None, help="Export verified references as BibTeX .bib")
    parser.add_argument("--export-unverified", action="store_true", help="Explicitly allow exporting non-downloaded/paywalled metadata")
    parser.add_argument("--json", action="store_true", help="Print full JSON results")
    args = parser.parse_args()
    args.query = (args.query_flag or args.query_pos or "").strip()

    if not args.query and not args.doi:
        parser.error("Provide either a search query or --doi.")

    oa_only = not args.include_paywalled
    do_download = not args.no_download
    target_limit = min(max(args.limit, 1), 25)
    fetch_limit = min(max(target_limit * 3, 12), 40) if (do_download and not args.doi) else target_limit

    candidates: list[dict] = []
    if args.doi:
        item = fetch_crossref_doi(args.doi)
        if item:
            candidates = [item]
    else:
        if args.source in ("auto", "openalex"):
            try:
                candidates = search_openalex(
                    args.query,
                    limit=fetch_limit,
                    year_from=args.year_from,
                    year_to=args.year_to,
                    oa_only=oa_only,
                )
            except urllib.error.URLError as e:
                if args.source == "openalex":
                    raise SystemExit(f"OpenAlex request failed: {e}") from e
        if (not candidates and args.source == "auto") or args.source == "crossref":
            if not oa_only:
                candidates = search_crossref(args.query, limit=target_limit, year_from=args.year_from)
            else:
                # Enrich CrossRef fallback items via OpenAlex/S2 so OA filtering stays strict
                raw_cr = search_crossref(args.query, limit=min(fetch_limit, 15), year_from=args.year_from)
                for p in raw_cr:
                    if p.get("doi"):
                        oa_p = fetch_openalex_doi(p["doi"])
                        if oa_p and oa_p.get("is_oa"):
                            candidates.append(oa_p)

    verified_papers: list[dict] = []
    failed_papers: list[dict] = []

    if do_download and candidates:
        dl_dir = pathlib.Path(args.download)
        manifest = _load_manifest(dl_dir)
        for p in candidates:
            if len(verified_papers) >= target_limit:
                break
            status, saved, src_url, reason = download_oa_pdf(
                p,
                dl_dir,
                manifest,
                unpaywall_email=args.unpaywall_email,
            )
            p["download_status"] = status
            p["downloaded_pdf"] = str(saved) if saved else ""
            p["download_source_url"] = src_url
            p["download_reason"] = reason
            _record_manifest(manifest, p, status, saved, src_url, reason)
            if status in LOCAL_OK_STATUSES:
                verified_papers.append(p)
            else:
                failed_papers.append(p)
        _save_manifest(dl_dir, manifest)
    else:
        for p in candidates[:target_limit]:
            p["download_status"] = "METADATA_ONLY" if p.get("is_oa") else "PAYWALLED"
            verified_papers.append(p) if p.get("is_oa") or args.include_paywalled else failed_papers.append(p)

    export_pool = (verified_papers + failed_papers) if args.export_unverified else [
        p for p in verified_papers if (not do_download) or p.get("download_status") in LOCAL_OK_STATUSES
    ]

    added_zot = export_to_zotero_map(export_pool, args.export_zotero_map) if (args.export_zotero_map and export_pool) else 0
    added_ris = export_to_ris(export_pool, args.export_ris) if (args.export_ris and export_pool) else 0
    added_bib = export_to_bibtex(export_pool, args.export_bib) if (args.export_bib and export_pool) else 0

    if args.json:
        print(
            json.dumps(
                {
                    "oa_only": oa_only,
                    "downloaded": do_download,
                    "manifest": str(pathlib.Path(args.download) / MANIFEST_NAME) if do_download else "",
                    "verified_local": verified_papers,
                    "unavailable_or_paywalled": failed_papers,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    print(f"=== VERIFIED LOCAL PDFs (SAFE TO READ & CITE): {len(verified_papers)} ===")
    for idx, p in enumerate(verified_papers, 1):
        auths = ", ".join(p["authors"][:3]) + (" et al." if len(p["authors"]) > 3 else "")
        print(f"\n[{idx}] {p['title']} ({p['year']})")
        print(f"    Authors  : {auths or '-'}")
        print(f"    Journal  : {p['journal'] or '-'} | Citations: {p['citations']} | Status: {p.get('download_status')}")
        print(f"    DOI      : {p['doi'] or '-'}")
        if p.get("downloaded_pdf"):
            print(f"    LocalPDF : {p['downloaded_pdf']}")
        elif p.get("pdf_url"):
            print(f"    OA URL   : {p['pdf_url']}")

    if failed_papers:
        print(f"\n=== NOT ON DISK / PAYWALLED (DO NOT CITE WITHOUT LOCAL PDF OR USER APPROVAL): {len(failed_papers)} ===")
        for idx, p in enumerate(failed_papers, 1):
            print(f"  - [{p.get('download_status')}] {p['title']} ({p['year']}) | DOI: {p['doi'] or '-'} | Reason: {p.get('download_reason') or 'closed access'}")

    if do_download:
        print(f"\nManifest saved -> {pathlib.Path(args.download) / MANIFEST_NAME}")
        if verified_papers:
            print("Next step: Read verified PDFs locally via `python scripts/read_pdf_smart.py \"<LocalPDF>\" --toc` (do NOT re-browse web abstracts).")
    if args.export_zotero_map:
        print(f"Merged {added_zot} verified reference(s) into {args.export_zotero_map}.")
    if args.export_ris:
        print(f"Exported {added_ris} verified reference(s) -> {args.export_ris}.")
    if args.export_bib:
        print(f"Exported {added_bib} verified reference(s) -> {args.export_bib}.")


if __name__ == "__main__":
    main()
