#!/usr/bin/env python3
"""Weekly paper digest.

Searches top-tier venues (via OpenAlex) and preprint servers (arXiv, optionally
bioRxiv/medRxiv) for the keywords in config.yaml, writes an .xlsx spreadsheet,
and emails it to the configured recipients.

Usage:
    python digest.py                 # full run: search, build xlsx, send email
    python digest.py --no-email      # build the spreadsheet only
    python digest.py --dry-run       # search + xlsx, don't email, don't update seen.json
    python digest.py --config other.yaml

Environment variables (set as GitHub secrets in CI):
    SMTP_USER, SMTP_PASSWORD   Gmail address + app password (required for email)
    SMTP_HOST, SMTP_PORT       default smtp.gmail.com / 587
    OPENALEX_API_KEY           optional, raises OpenAlex rate limits
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import os
import re
import smtplib
import sys
import time
import xml.etree.ElementTree as ET
from email.message import EmailMessage
from pathlib import Path

import requests
import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
OPENALEX = "https://api.openalex.org"
ARXIV = "https://export.arxiv.org/api/query"
BIORXIV = "https://api.biorxiv.org/details"
UA = "weekly-paper-digest/1.0"

log = logging.getLogger("digest")

COLUMNS = [
    ("Title", 70),
    ("Authors", 40),
    ("Venue", 30),
    ("Date", 12),
    ("Relevance", 11),
    ("Why relevant", 60),
    ("Best-matching query", 35),
    ("Topics", 25),
    ("Matched keywords", 25),
    ("DOI / URL", 45),
    ("Open access PDF", 45),
    ("Citations", 10),
    ("Abstract", 100),
]


# --------------------------------------------------------------------------- helpers
def session() -> requests.Session:
    s = requests.Session()
    s.headers["User-Agent"] = UA
    return s


def get_json(s: requests.Session, url: str, params: dict, retries: int = 4) -> dict:
    for attempt in range(retries):
        r = s.get(url, params=params, timeout=60)
        if r.status_code == 429 or r.status_code >= 500:
            wait = int(r.headers.get("Retry-After") or 0) or 5 * 2 ** attempt
            log.warning("HTTP %s from %s, retrying in %ss", r.status_code, url, wait)
            time.sleep(min(wait, 120))
            continue
        r.raise_for_status()
        return r.json()
    if r.status_code == 429:
        sys.exit("OpenAlex rate limit exhausted (HTTP 429). Without an API key the free budget is shared "
                 "by everyone on your IP; set OPENALEX_API_KEY (free at https://openalex.org/settings/api).")
    r.raise_for_status()
    return {}


def load_json(path: Path, default):
    if path.exists():
        return json.loads(path.read_text())
    return default


def save_json(path: Path, obj) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, sort_keys=True))


def strip_quotes(kw: str) -> str:
    return kw.strip().strip('"').strip("'")


def inverted_to_text(inv: dict | None) -> str:
    if not inv:
        return ""
    positions: list[tuple[int, str]] = []
    for word, idxs in inv.items():
        for i in idxs:
            positions.append((i, word))
    positions.sort()
    return " ".join(w for _, w in positions)


def _term_re(term: str) -> re.Pattern:
    # Word-start boundary, suffix-tolerant: "network" matches "networks", "LLM" doesn't match "Bellman".
    return re.compile(r"(?<![a-z0-9])" + re.escape(term.lower()))


def keyword_matches(kw: str, text: str) -> bool:
    """Quoted keyword: exact phrase must appear. Unquoted: every word must appear.
    (Search APIs are loose — OpenAlex ORs words and stems them — so we re-check locally.)"""
    low = text.lower()
    if kw.strip()[:1] in "\"'":
        return bool(_term_re(strip_quotes(kw)).search(low))
    return all(_term_re(w).search(low) for w in kw.split())


def load_topics(cfg: dict) -> tuple[list[str], dict[str, list[str]]]:
    """Return (all keywords, keyword -> topic names). Supports `topics:` and a flat `keywords:`."""
    kw_topics: dict[str, list[str]] = {}
    for topic, kws in (cfg.get("topics") or {}).items():
        for kw in kws or []:
            kw_topics.setdefault(str(kw), []).append(str(topic))
    for kw in cfg.get("keywords") or []:
        kw_topics.setdefault(str(kw), [])
    if not kw_topics:
        sys.exit("config.yaml has no topics/keywords.")
    return list(kw_topics), kw_topics


def add_topic(config_path: Path, name: str, keywords: list[str]) -> None:
    """Append a topic to config.yaml's `topics:` block, preserving comments."""
    if not keywords:
        sys.exit("add-topic needs at least one keyword.")
    lines = config_path.read_text().splitlines(keepends=True)
    try:
        i = next(i for i, l in enumerate(lines) if l.startswith("topics:"))
    except StopIteration:
        lines.append("\ntopics:\n")
        i = len(lines) - 1
    # Insert right after the `topics:` line so it's independent of what follows.
    block = [f"  {name}:\n"] + [f"    - {json.dumps(k)}\n" for k in keywords]
    lines[i + 1:i + 1] = block
    config_path.write_text("".join(lines))
    print(f"Added topic {name!r} with {len(keywords)} keyword(s) to {config_path}")


def matched_keywords(keywords: list[str], text: str) -> list[str]:
    return [k for k in keywords if keyword_matches(k, text)]


# --------------------------------------------------------------------------- OpenAlex
def resolve_venues(s: requests.Session, venues: list, api_key: str | None) -> list[dict]:
    """Return [{name, id, resolved_name}] using an on-disk cache for name lookups."""
    cache_path = DATA / "sources.json"
    cache = load_json(cache_path, {})
    out = []
    for v in venues:
        if isinstance(v, dict):
            name, sid = v["name"], v.get("id")
        else:
            name, sid = str(v), None
        if sid:
            out.append({"name": name, "id": sid, "resolved_name": name})
            continue
        if name in cache:
            out.append(cache[name])
            continue
        params = {"search": name, "per-page": 5, "select": "id,display_name,type,works_count"}
        if api_key:
            params["api_key"] = api_key
        res = get_json(s, f"{OPENALEX}/sources", params).get("results", [])
        if not res:
            log.warning("Venue not found in OpenAlex: %r (skipped)", name)
            continue
        # Prefer an exact name match, else the one with most works.
        exact = [r for r in res if r["display_name"].lower() == name.lower()]
        best = exact[0] if exact else max(res, key=lambda r: r.get("works_count", 0))
        entry = {"name": name, "id": best["id"].rsplit("/", 1)[-1], "resolved_name": best["display_name"]}
        if not exact:
            log.warning("Venue %r resolved to %r (%s) — verify in config.yaml", name, entry["resolved_name"], entry["id"])
        cache[name] = entry
        out.append(entry)
    save_json(cache_path, cache)
    return out


def search_openalex(s: requests.Session, keywords: list[str], venues: list[dict],
                    since: dt.date, api_key: str | None) -> list[dict]:
    if not venues:
        return []
    by_id = {v["id"]: v for v in venues}
    papers: dict[str, dict] = {}
    source_filter = "|".join(by_id)  # OR across sources
    # One boolean query for all keywords (OpenAlex supports OR / quoted phrases), paged by cursor;
    # exact keyword attribution is done locally, which also drops OpenAlex's fuzzy extras.
    query = " OR ".join(kw if kw.strip()[:1] in "\"'" else f'({" AND ".join(kw.split())})' for kw in keywords)
    # Page-based paging (works without an API key; cursor paging doesn't). Max 50 x 200 = 10,000 works.
    page, count = 1, None
    while page <= 50:
        params = {
            "filter": f"primary_location.source.id:{source_filter},from_publication_date:{since.isoformat()}",
            "search": query,
            "per-page": 200,
            "page": page,
            "select": "id,title,publication_date,doi,authorships,primary_location,open_access,"
                      "cited_by_count,abstract_inverted_index",
        }
        if api_key:
            params["api_key"] = api_key
        try:
            data = get_json(s, f"{OPENALEX}/works", params)
        except requests.HTTPError as e:
            if api_key and e.response is not None and e.response.status_code in (401, 403):
                log.warning("OpenAlex rejected OPENALEX_API_KEY (HTTP %s) — not activated yet? Retrying without it.",
                            e.response.status_code)
                api_key = None
                continue
            raise
        results = data.get("results", [])
        if page == 1:
            count = (data.get("meta") or {}).get("count")
            log.info("OpenAlex: %s candidate works in %d venues since %s", count, len(by_id), since)
            if count and count > 10000:
                log.warning("More than 10,000 candidates; only the first 10,000 are scanned. "
                            "Reduce days_back or use fewer broad keywords.")
        page += 1
        for w in results:
            wid = w["id"]
            src = (w.get("primary_location") or {}).get("source") or {}
            sid = (src.get("id") or "").rsplit("/", 1)[-1]
            venue = by_id.get(sid, {}).get("name") or src.get("display_name", "")
            abstract = inverted_to_text(w.get("abstract_inverted_index"))
            hits = matched_keywords(keywords, f"{w.get('title') or ''} {abstract}")
            if hits:
                p = papers.setdefault(wid, {
                    "id": wid,
                    "title": w.get("title") or "",
                    "authors": ", ".join(a["author"]["display_name"] for a in w.get("authorships", [])[:8])
                               + (" et al." if len(w.get("authorships", [])) > 8 else ""),
                    "venue": venue,
                    "date": w.get("publication_date") or "",
                    "keywords": set(),
                    "url": w.get("doi") or wid,
                    "pdf": (w.get("open_access") or {}).get("oa_url") or "",
                    "citations": w.get("cited_by_count", 0),
                    "abstract": abstract,
                })
                p["keywords"].update(hits)
        if len(results) < 200:
            break
    log.info("OpenAlex: %d matching papers after local keyword check", len(papers))
    return list(papers.values())


# --------------------------------------------------------------------------- arXiv
def search_arxiv(s: requests.Session, keywords: list[str], since: dt.date,
                 max_results: int, categories: list[str]) -> list[dict]:
    ns = {"a": "http://www.w3.org/2005/Atom", "arxiv": "http://arxiv.org/schemas/atom"}
    papers: dict[str, dict] = {}
    for kw in keywords:
        q = f'all:{kw}' if kw.startswith('"') else f'all:"{kw}"'
        if categories:
            q = f"({q}) AND ({' OR '.join('cat:' + c for c in categories)})"
        params = {"search_query": q, "sortBy": "submittedDate", "sortOrder": "descending",
                  "max_results": max_results}
        root = None
        for attempt in range(5):
            try:
                r = s.get(ARXIV, params=params, timeout=60)
                if r.ok and "<feed" in r.text[:2000]:
                    root = ET.fromstring(r.text)
                    break
                log.warning("arXiv: unexpected response (HTTP %s) for %r, retrying", r.status_code, kw)
            except (requests.RequestException, ET.ParseError) as e:
                log.warning("arXiv: %s for %r, retrying", type(e).__name__, kw)
            time.sleep(5 * (attempt + 1))
        if root is None:
            log.warning("arXiv: giving up on %r this week", kw)
            continue
        for e in root.findall("a:entry", ns):
            published = e.findtext("a:published", "", ns)[:10]
            if published and dt.date.fromisoformat(published) < since:
                continue
            aid = e.findtext("a:id", "", ns)
            title = " ".join(e.findtext("a:title", "", ns).split())
            summary = " ".join(e.findtext("a:summary", "", ns).split())
            if not keyword_matches(kw, f"{title} {summary}"):
                continue
            pdf = next((l.get("href") for l in e.findall("a:link", ns) if l.get("title") == "pdf"), "")
            cats = ", ".join(c.get("term", "") for c in e.findall("a:category", ns))
            p = papers.setdefault(aid, {
                "id": aid,
                "title": title,
                "authors": ", ".join(a.findtext("a:name", "", ns) for a in e.findall("a:author", ns)[:8]),
                "venue": f"arXiv ({cats})",
                "date": published,
                "keywords": set(),
                "url": aid,
                "pdf": pdf,
                "citations": "",
                "abstract": summary,
            })
            p["keywords"].add(kw)
        log.info("arXiv: %r -> %d total so far", kw, len(papers))
        time.sleep(3)  # arXiv asks for >=3s between requests
    return list(papers.values())


def search_biorxiv(s: requests.Session, keywords: list[str], since: dt.date) -> list[dict]:
    """bioRxiv has no search API: pull everything in the window and filter locally."""
    papers: dict[str, dict] = {}
    today = dt.date.today().isoformat()
    for server in ("biorxiv", "medrxiv"):
        cursor = 0
        while True:
            data = get_json(s, f"{BIORXIV}/{server}/{since.isoformat()}/{today}/{cursor}", {})
            coll = data.get("collection", [])
            for w in coll:
                text = f"{w.get('title','')} {w.get('abstract','')}"
                hits = matched_keywords(keywords, text)
                if not hits:
                    continue
                doi = w.get("doi", "")
                p = papers.setdefault(doi, {
                    "id": doi, "title": w.get("title", ""), "authors": w.get("authors", ""),
                    "venue": server, "date": w.get("date", ""), "keywords": set(),
                    "url": f"https://doi.org/{doi}", "pdf": f"https://www.{server}.org/content/{doi}v{w.get('version','1')}.full.pdf",
                    "citations": "", "abstract": w.get("abstract", ""),
                })
                p["keywords"].update(hits)
            if len(coll) < 100:
                break
            cursor += 100
        log.info("%s: %d matches", server, len(papers))
    return list(papers.values())


# --------------------------------------------------------------------------- LLM (Gemini)
GEMINI = "https://generativelanguage.googleapis.com/v1beta"


def gemini_json(prompt: str, schema: dict, api_key: str, model: str, retries: int = 4) -> dict:
    """One Gemini generateContent call that must answer with JSON matching `schema`."""
    url = f"{GEMINI}/models/{model}:generateContent"
    body = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"responseMimeType": "application/json", "responseJsonSchema": schema,
                             "temperature": 0},
    }
    for attempt in range(retries):
        r = requests.post(url, headers={"x-goog-api-key": api_key}, json=body, timeout=120)
        if r.status_code in (429, 500, 502, 503, 504):
            wait = 10 * (attempt + 1)
            log.warning("Gemini HTTP %s, retrying in %ss", r.status_code, wait)
            time.sleep(wait)
            continue
        if r.status_code in (400, 404) and "responseJsonSchema" in body["generationConfig"]:
            # Older API surface: fall back to responseSchema, then to free-form JSON.
            cfg_ = body["generationConfig"]
            cfg_["responseSchema"] = cfg_.pop("responseJsonSchema")
            continue
        r.raise_for_status()
        data = r.json()
        try:
            text = data["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(text)
        except (KeyError, IndexError, json.JSONDecodeError) as e:
            raise RuntimeError(f"Gemini returned no usable JSON ({e}): {str(data)[:300]}")
    raise RuntimeError(f"Gemini request failed after {retries} attempts (last HTTP {r.status_code}): {r.text[:300]}")


def gemini_model(api_key: str, wanted: str) -> str:
    """Use the configured model if it exists; otherwise fall back to a current Flash model."""
    try:
        r = requests.get(f"{GEMINI}/models", headers={"x-goog-api-key": api_key},
                         params={"pageSize": 200}, timeout=60)
        r.raise_for_status()
        names = [m["name"].split("/", 1)[-1] for m in r.json().get("models", [])
                 if "generateContent" in m.get("supportedGenerationMethods", [])]
    except requests.RequestException as e:
        log.warning("Could not list Gemini models (%s); using %r as configured", e, wanted)
        return wanted
    if wanted in names:
        return wanted
    flash = sorted((n for n in names if "flash" in n and "preview" not in n and "lite" not in n), reverse=True)
    pick = (flash or sorted(names, reverse=True) or [wanted])[0]
    log.warning("Gemini model %r not available for this key; using %r instead", wanted, pick)
    return pick


def research_description(cfg: dict) -> str:
    desc = (cfg.get("research_description") or "").strip()
    if desc:
        return desc
    queries = (cfg.get("relevance") or {}).get("queries") or []
    return "Research interests: " + "; ".join(str(q) for q in queries)


def llm_judge(sheets: dict[str, list[dict]], cfg: dict) -> None:
    """Second stage after the local reranker: Gemini scores each remaining paper 0-100 against the
    research description and explains why in one sentence. Runs only when LLM_API_KEY is set."""
    llm = cfg.get("llm") or {}
    api_key = os.environ.get("LLM_API_KEY", "").strip()
    if not llm.get("enabled", True) or not api_key:
        return
    papers = [p for rows in sheets.values() for p in rows]
    if not papers:
        return
    papers.sort(key=lambda p: (p.get("relevance") or 0), reverse=True)
    cap = int(llm.get("max_papers") or 200)
    if len(papers) > cap:
        log.warning("LLM judge: %d candidates, only the top %d by local score are sent (llm.max_papers)", len(papers), cap)
    judged, skipped = papers[:cap], papers[cap:]
    model = gemini_model(api_key, str(llm.get("model") or "gemini-3.8-flash"))
    desc = research_description(cfg)
    schema = {"type": "object", "required": ["ratings"], "properties": {"ratings": {"type": "array", "items": {
        "type": "object", "required": ["n", "score", "why"],
        "properties": {"n": {"type": "integer"}, "score": {"type": "integer"}, "why": {"type": "string"}}}}}}
    batch = int(llm.get("batch_size") or 15)
    log.info("LLM judge: scoring %d papers with %s", len(judged), model)
    for i in range(0, len(judged), batch):
        chunk = judged[i:i + batch]
        listing = "\n\n".join(f"[{n}] {p['title']}\n{p['abstract'][:1200]}" for n, p in enumerate(chunk, 1))
        prompt = (
            "You help a researcher triage new papers. Their research is described as:\n\n"
            f"{desc}\n\n"
            "For each paper below give a relevance score from 0 to 100 (100 = squarely about their research; "
            "50 = useful methods or data they would likely want to see; 0 = unrelated even if it shares buzzwords) "
            "and one short sentence saying why, written for the researcher. Rate every paper.\n\n" + listing)
        try:
            out = gemini_json(prompt, schema, api_key, model)
        except Exception as e:  # keep the digest going on a single bad batch
            log.warning("LLM judge: batch %d failed (%s); keeping local scores for it", i // batch + 1, e)
            continue
        for r in out.get("ratings", []):
            n = int(r.get("n", 0))
            if 1 <= n <= len(chunk):
                p = chunk[n - 1]
                p["relevance"] = max(0, min(100, int(r.get("score", 0))))
                p["why"] = str(r.get("why", "")).strip()
                p["relevance_to"] = "LLM judge"
    for p in skipped:
        p["why"] = "(not sent to the LLM: over llm.max_papers)"
    min_rel = int(llm.get("min_relevance") or 0)
    if min_rel:
        for name, rows in sheets.items():
            kept = [p for p in rows if p.get("why") is None or p.get("relevance", 0) >= min_rel]
            log.info("%s: %d/%d papers at LLM relevance >= %d", name, len(kept), len(rows), min_rel)
            sheets[name] = kept


def generate_config(config_path: Path, description: str, cfg: dict) -> None:
    """Turn a plain-language research description into topics, keywords, relevance queries and venues,
    written into config.yaml between the `# --- generated:` markers (everything else is preserved)."""
    api_key = os.environ.get("LLM_API_KEY", "").strip()
    if not api_key:
        sys.exit("generate-config needs the LLM_API_KEY environment variable (a Gemini API key).")
    llm = cfg.get("llm") or {}
    model = gemini_model(api_key, str(llm.get("model") or "gemini-3.8-flash"))
    schema = {"type": "object", "required": ["topics", "queries", "venues"], "properties": {
        "topics": {"type": "array", "items": {"type": "object", "required": ["name", "keywords"], "properties": {
            "name": {"type": "string"}, "keywords": {"type": "array", "items": {"type": "string"}}}}},
        "queries": {"type": "array", "items": {"type": "string"}},
        "venues": {"type": "array", "items": {"type": "string"}}}}
    prompt = (
        "A researcher describes their work as:\n\n" + description.strip() + "\n\n"
        "Design a literature-alert configuration for them.\n"
        "1. topics: 6-12 topics. Each has 2-5 search keywords: short phrases that would appear verbatim in a "
        "relevant paper's title or abstract (e.g. 'gene regulatory network', 'Kupffer cell'); avoid single "
        "generic words like 'model' or 'analysis'.\n"
        "2. queries: 4-6 short sentences, one per facet of their research, used to judge relevance "
        "(e.g. 'causal inference methods applied to single-cell data').\n"
        "3. venues: 10-20 top-tier journals and conferences for this field, full official names "
        "(e.g. 'Nature Methods', 'Neural Information Processing Systems'), no abbreviations.\n")
    out = gemini_json(prompt, schema, api_key, model)
    topics = {t["name"].strip(): [k.strip() for k in t["keywords"] if k.strip()] for t in out["topics"] if t.get("name")}
    queries = [q.strip() for q in out["queries"] if q.strip()]
    venues = [v.strip() for v in out["venues"] if v.strip()]
    if not topics or not queries:
        sys.exit("The model returned an empty configuration; try a more detailed description.")

    def q(s: str) -> str:  # YAML double-quoted scalar
        return json.dumps(s, ensure_ascii=False)

    topics_block = ["topics:"] + [f"  {q(n) if ':' in n else n}:\n" + "\n".join(f"    - {q(chr(34) + k + chr(34)) if ' ' in k else q(k)}" for k in kws)
                                  for n, kws in topics.items()]
    queries_block = ["  queries:"] + [f"    - {q(x)}" for x in queries]
    venues_block = ["venues:"] + [f"  - {q(v)}" for v in venues]
    blocks = {"topics": "\n".join(topics_block), "queries": "\n".join(queries_block),
              "venues": "\n".join(venues_block),
              "description": "research_description: " + q(" ".join(description.split()))}
    text = config_path.read_text()
    for key, block in blocks.items():
        start, end = f"# --- generated: {key} start", f"# --- generated: {key} end"
        if start not in text or end not in text:
            sys.exit(f"config.yaml is missing the '{start}' / '{end}' marker lines.")
        pre, rest = text.split(start, 1)
        _, post = rest.split(end, 1)
        text = f"{pre}{start}\n{block}\n{end}{post}"
    yaml.safe_load(text)  # make sure what we wrote is valid before saving
    config_path.write_text(text)
    print(f"Wrote {len(topics)} topics, {len(queries)} relevance queries and {len(venues)} venues to {config_path}")


# --------------------------------------------------------------------------- output
def topics_of(p: dict, kw_topics: dict[str, list[str]]) -> list[str]:
    return sorted({t for k in p["keywords"] for t in kw_topics.get(k, [])})


def ranked(rows: list[dict]) -> list[dict]:
    """Most relevant first (if scored), then newest first."""
    return sorted(rows, key=lambda p: (p.get("relevance") or 0, p["date"]), reverse=True)


# --------------------------------------------------------------------------- relevance
def score_relevance(sheets: dict[str, list[dict]], rel: dict) -> None:
    """Score each paper 0-100 against the research-focus queries with a local cross-encoder
    reranker (fastembed, CPU, free). A paper's relevance is its best score over all queries,
    so a paper only needs to fit one facet of the focus. Drops papers below min_relevance."""
    queries = rel.get("queries") or ([rel["focus"]] if rel.get("focus") else [])
    bad = [q for q in queries if not isinstance(q, str)]
    if bad:  # e.g. an unquoted `- topic: detail` line, which YAML reads as a mapping
        sys.exit(f"relevance.queries must be plain strings; wrap entries containing ':' in quotes. Offending: {bad}")
    queries = [q.strip() for q in queries if q.strip()]
    if not rel.get("enabled") or not queries:
        return
    try:
        import numpy as np
        from fastembed.rerank.cross_encoder import TextCrossEncoder
    except ImportError:
        log.warning("fastembed/numpy not installed; skipping relevance scoring (pip install fastembed).")
        return
    papers = [p for rows in sheets.values() for p in rows]
    if not papers:
        return
    model_name = rel.get("model", "Xenova/ms-marco-MiniLM-L-12-v2")
    log.info("Scoring relevance of %d papers against %d queries with %s", len(papers), len(queries), model_name)
    model = TextCrossEncoder(model_name)
    # Cross-encoder cost grows with text length; title + the opening of the abstract carries
    # nearly all the signal (the first ~800 chars state the problem and approach).
    texts = [f"{p['title']}. {p['abstract'][:800]}" for p in papers]
    scores = np.array([list(model.rerank(q, texts, batch_size=32)) for q in queries])  # (queries, papers)
    best = scores.argmax(axis=0)
    for i, p in enumerate(papers):
        p["relevance"] = int(round(100 / (1 + np.exp(-scores[best[i], i]))))  # sigmoid of the best logit
        p["relevance_to"] = queries[best[i]]
    min_rel = int(rel.get("min_relevance") or 0)
    if min_rel:
        for name, rows in sheets.items():
            kept = [p for p in rows if p["relevance"] >= min_rel]
            log.info("%s: %d/%d papers at relevance >= %d", name, len(kept), len(rows), min_rel)
            sheets[name] = kept


def write_xlsx(path: Path, sheets: dict[str, list[dict]], kw_topics: dict[str, list[str]]) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        ws.append([c for c, _ in COLUMNS])
        for i, (_, width) in enumerate(COLUMNS, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
            cell = ws.cell(row=1, column=i)
            cell.font, cell.fill = header_font, header_fill
        for p in ranked(rows):
            ws.append([
                p["title"], p["authors"], p["venue"], p["date"], p.get("relevance", ""),
                p.get("why", ""), p.get("relevance_to", ""),
                "; ".join(topics_of(p, kw_topics)),
                "; ".join(sorted(strip_quotes(k) for k in p["keywords"])),
                p["url"], p["pdf"], p["citations"], p["abstract"][:2000],
            ])
            r = ws.max_row
            for col in (10, 11):
                c = ws.cell(row=r, column=col)
                if c.value:
                    c.hyperlink, c.font = c.value, Font(color="0563C1", underline="single")
            for col in (6, 13):
                ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def html_body(sheets: dict[str, list[dict]], venues: list[dict], kw_topics: dict[str, list[str]],
              max_rows: int, week: str) -> str:
    parts = [f"<p>Weekly paper digest for <b>{week}</b>. Full details in the attached spreadsheet.</p>"]
    all_rows = [p for rows in sheets.values() for p in rows]
    topic_counts: dict[str, int] = {}
    for p in all_rows:
        for t in topics_of(p, kw_topics) or ["(no topic)"]:
            topic_counts[t] = topic_counts.get(t, 0) + 1
    if topic_counts:
        parts.append("<p><b>By topic:</b> " + " · ".join(
            f"{t} ({n})" for t, n in sorted(topic_counts.items(), key=lambda x: -x[1])) + "</p>")
    for name, rows in sheets.items():
        parts.append(f"<h3>{name} — {len(rows)} paper(s)</h3>")
        if not rows:
            parts.append("<p><i>No new papers this week.</i></p>")
            continue
        parts.append("<ol>")
        for p in ranked(rows)[:max_rows]:
            topics = ", ".join(topics_of(p, kw_topics))
            rel = f'relevance {p["relevance"]} · ' if p.get("relevance") is not None else ""
            why = f'<br><i>{p["why"]}</i>' if p.get("why") else ""
            parts.append(f'<li><a href="{p["url"]}">{p["title"]}</a><br>'
                         f'<small>{rel}{p["venue"]} · {p["date"]} · {topics} · {p["authors"][:120]}{why}</small></li>')
        parts.append("</ol>")
        if len(rows) > max_rows:
            parts.append(f"<p><i>… and {len(rows) - max_rows} more in the spreadsheet.</i></p>")
    resolved = [v for v in venues if v["resolved_name"] != v["name"]]
    if resolved:
        parts.append("<h4>Venue name lookups (verify once)</h4><ul>")
        parts += [f"<li>{v['name']} → {v['resolved_name']} ({v['id']})</li>" for v in resolved]
        parts.append("</ul>")
    parts.append("<p><small>Searched venues: " + "; ".join(v["name"] for v in venues) + "</small></p>")
    return "\n".join(parts)


def markdown_body(sheets: dict[str, list[dict]], kw_topics: dict[str, list[str]], max_rows: int, week: str) -> str:
    """Same content as the email, as Markdown (used for the GitHub issue when email isn't configured)."""
    out = [f"Weekly paper digest for **{week}**. The full spreadsheet is attached to the release linked below.", ""]
    for name, rows in sheets.items():
        out.append(f"### {name} — {len(rows)} paper(s)")
        if not rows:
            out += ["_No new papers this week._", ""]
            continue
        for i, p in enumerate(ranked(rows)[:max_rows], 1):
            topics = ", ".join(topics_of(p, kw_topics))
            rel = f"**{p['relevance']}** · " if p.get("relevance") is not None else ""
            why = f"  \n   _{p['why']}_" if p.get("why") else ""
            out.append(f"{i}. [{p['title']}]({p['url']})  \n   {rel}{p['venue']} · {p['date']} · {topics}{why}")
        if len(rows) > max_rows:
            out.append(f"\n_… and {len(rows) - max_rows} more in the spreadsheet._")
        out.append("")
    return "\n".join(out)


def send_email(recipients: list[str], subject: str, html: str, attachment: Path) -> None:
    user, pwd = os.environ.get("SMTP_USER"), os.environ.get("SMTP_PASSWORD")
    if not user or not pwd:
        sys.exit("SMTP_USER and SMTP_PASSWORD must be set to send email (or use --no-email).")
    host = os.environ.get("SMTP_HOST", "smtp.gmail.com")
    port = int(os.environ.get("SMTP_PORT", "587"))
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = user, ", ".join(recipients), subject
    msg.set_content("Your weekly paper digest is attached (HTML version available).")
    msg.add_alternative(html, subtype="html")
    msg.add_attachment(attachment.read_bytes(),
                       maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       filename=attachment.name)
    with smtplib.SMTP(host, port, timeout=60) as smtp:
        smtp.starttls()
        smtp.login(user, pwd)
        smtp.send_message(msg)
    log.info("Email sent to %s", recipients)


# --------------------------------------------------------------------------- main
def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default=str(ROOT / "config.yaml"))
    ap.add_argument("--no-email", action="store_true", help="build spreadsheet only")
    ap.add_argument("--dry-run", action="store_true", help="no email, don't record papers as seen")
    ap.add_argument("--seed", action="store_true",
                    help="first run: mark everything currently found as seen, send nothing")
    ap.add_argument("--out", help="spreadsheet path (default data/digest-<date>.xlsx)")
    ap.add_argument("command", nargs="*",
                    help='optional: add-topic "Topic name" \'"keyword"\' ... (appends to config.yaml)')
    args = ap.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

    if args.command:
        if args.command[0] == "add-topic" and len(args.command) >= 2:
            add_topic(Path(args.config), args.command[1], args.command[2:])
        elif args.command[0] == "generate-config" and len(args.command) == 2:
            generate_config(Path(args.config), args.command[1], yaml.safe_load(Path(args.config).read_text()))
        else:
            sys.exit('usage: digest.py add-topic "Topic name" keyword [keyword ...]\n'
                     '       digest.py generate-config "a few sentences describing your research"')
        return

    cfg = yaml.safe_load(Path(args.config).read_text())
    keywords, kw_topics = load_topics(cfg)
    today = dt.date.today()
    week = today.strftime("%G-W%V")
    api_key = os.environ.get("OPENALEX_API_KEY")
    s = session()

    seen_path = DATA / "seen.json"
    seen: dict[str, str] = load_json(seen_path, {})

    venues = resolve_venues(s, cfg.get("venues", []), api_key)
    since = today - dt.timedelta(days=int(cfg.get("days_back", 60)))
    venue_papers = [p for p in search_openalex(s, keywords, venues, since, api_key) if p["id"] not in seen]
    sheets = {"Top venues": venue_papers}

    pre = cfg.get("preprints") or {}
    if pre.get("enabled", True):
        psince = today - dt.timedelta(days=int(pre.get("days_back", 7)))
        preprints = search_arxiv(s, keywords, psince, int(pre.get("max_per_keyword", 100)),
                                 pre.get("arxiv_categories") or [])
        if pre.get("biorxiv"):
            preprints += search_biorxiv(s, keywords, psince)
        sheets["Preprints"] = [p for p in preprints if p["id"] not in seen]

    score_relevance(sheets, cfg.get("relevance") or {})
    llm_judge(sheets, cfg)

    out = Path(args.out) if args.out else DATA / f"digest-{today.isoformat()}.xlsx"
    write_xlsx(out, sheets, kw_topics)
    total = sum(len(r) for r in sheets.values())
    log.info("Wrote %s (%d papers)", out, total)
    max_rows = int(cfg.get("email", {}).get("max_rows_in_body", 25))
    summary = out.with_suffix(".md")
    summary.write_text(markdown_body(sheets, kw_topics, max_rows, week))
    log.info("Wrote summary %s", summary)

    if not (args.no_email or args.dry_run or args.seed):
        subject = cfg.get("email", {}).get("subject", "Weekly paper digest — {date}").format(date=today.isoformat(), week=week)
        html = html_body(sheets, venues, kw_topics, max_rows, week)
        send_email(cfg["recipients"], subject, html, out)

    if not args.dry_run:
        for rows in sheets.values():
            for p in rows:
                seen[p["id"]] = today.isoformat()
        # Forget entries older than a year so the file doesn't grow forever.
        cutoff = (today - dt.timedelta(days=365)).isoformat()
        seen = {k: v for k, v in seen.items() if v >= cutoff}
        save_json(seen_path, seen)


if __name__ == "__main__":
    main()
