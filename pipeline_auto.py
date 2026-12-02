"""pipeline_auto.py - company (+ product, + optional questionnaire) -> final schema json, fully automatic.

Flow (all existing modules of this project):
  questionnaire (optional) -> detect missing fields -> find official domain -> targeted web search
  -> identity filter -> crawl -> chunk -> relevance filter -> LLM web extraction -> merge -> final schema json
"""
from __future__ import annotations

import json
import re
from pathlib import Path


def _norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def _name_of(data: dict):
    return (data.get("company") or {}).get("company_name") or data.get("company_name")


def find_existing(company: str, out_root: Path):
    """A finished schema under output/ whose company name equals the query (so reruns are instant)."""
    for p in sorted(Path(out_root).rglob("*.json")):
        if p.stem.endswith(("_clean", "_with_logos")) or ".cache" in str(p) or "logos" in p.parts:
            continue
        try:
            d = json.load(open(p, encoding="utf-8"))
            if _norm(_name_of(d) or "") == _norm(company) and _filled(d) >= 3:  # empty schemas are never reused
                return p
        except Exception:
            pass
    return None


def _filled(data: dict) -> int:
    """How many fields of a schema actually hold a value."""
    return sum(1 for sec in ("company", "product") for k, v in (data.get(sec) or {}).items()
               if v not in (None, "", [], {}) and k not in ("company_name", "product_name", "website"))


def questionnaire_text_of(qfile) -> str:
    """Text of an uploaded questionnaire: pdf / docx / pptx via the project reader, txt / md / json as is."""
    if qfile is None:
        return ""
    if Path(qfile.name).suffix.lower() in (".pdf", ".docx", ".pptx"):
        from document_processing.questionnaire_reader import read_questionnaire
        return read_questionnaire(qfile) or ""
    return qfile.getvalue().decode("utf-8", "ignore")


def run_search_and_extract(company: str, product: str, questionnaire_text: str, log) -> dict:
    # imported here so the UI starts even before the heavy dependencies are needed
    from crawling.crawl4ai_extractor import crawl_search_results
    from crawling.text_chunker import chunk_crawled_pages
    from llm.ollama_client import check_ollama
    from llm.questionnaire_extractor import extract_from_questionnaire
    from llm.web_extractor import extract_from_web
    from processing.company_identity import filter_search_results_by_identity
    from processing.merge_results import merge_extractions
    from processing.missing_fields_detector import detect_missing_fields
    from processing.relevance_filter import filter_chunks_for_missing_fields
    from search.ddgs_search import find_official_domain, search_missing_fields

    log("Checking the local LLM (Ollama) ...")
    check_ollama()

    # every schema field must exist (as None): merge_extractions only fills keys that are already present
    from schemas.field_definitions import get_field_definitions
    base = {sec: {k: None for k in fields} for sec, fields in get_field_definitions().items()}
    base.setdefault("company", {})["company_name"] = company
    base.setdefault("product", {})["product_name"] = product or None
    if questionnaire_text.strip():
        log("Reading the questionnaire ...")
        base = extract_from_questionnaire(questionnaire_text, company, product or "")

    missing = detect_missing_fields(base)
    log(f"{len(missing['all_missing_fields'])} fields still to find on the web")

    log("Finding the official website ...")
    domain = find_official_domain(company, product or None)
    log(f"Official domain: {domain or 'not found (results will not be auto-trusted)'}")

    web_results = {}
    if missing["all_missing_fields"]:
        log("Searching the web for the missing fields ...")
        found = search_missing_fields(company, product or None, missing, official_domain=domain)
        n_raw = sum(len(v.get("results", [])) for v in found.values())
        found = filter_search_results_by_identity(found, company, official_domain=domain)
        n_ok = sum(len(v.get("results", [])) for v in found.values())
        log(f"Search: {n_raw} results, {n_ok} kept after the identity check")
        if n_ok == 0:
            raise RuntimeError("Web search gave no usable results (search engine blocked / rate-limited on this network, "
                               "or the identity check rejected everything). Try again later, another network, or give the product name.")
        log("Crawling the pages ...")
        pages = crawl_search_results(found)
        chunks = chunk_crawled_pages(pages)
        log(f"Crawled {len(pages)} pages -> {len(chunks)} text chunks")
        if not chunks:
            raise RuntimeError("No page text could be crawled. Install the crawler browser once:  uv run crawl4ai-setup  "
                               "(or  uv run playwright install chromium)")
        evidence = filter_chunks_for_missing_fields(chunks, missing)
        log(f"Evidence found for {sum(1 for v in evidence.values() if v.get('evidence'))} of {len(evidence)} fields")
        log("Extracting the answers with the LLM ...")
        web_results = extract_from_web(evidence, company_name=company, product_name=product or None, official_domain=domain)
        n_ext = sum(1 for v in web_results.values() if v.get("status") == "extracted")
        log(f"LLM extracted {n_ext} of {len(web_results)} fields")

    final, _provenance = merge_extractions(base, web_results)
    log(f"Merged result: {_filled(final)} fields filled")
    final["company"]["company_name"] = final["company"].get("company_name") or company
    if _filled(final) == 0:
        raise RuntimeError("Nothing could be extracted for this company, so no schema was saved (it would give an all-N/A page). "
                           "See the status lines above to find which step produced 0.")
    if domain and not final["company"].get("website"):
        final["company"]["website"] = "https://" + domain  # logos are fetched from this official site
    return final


def build_schema(company: str, product: str, qfile, out_root, log, force: bool = False) -> Path:
    out_root = Path(out_root)
    if not force:
        found = find_existing(company, out_root)
        if found:
            log(f"Using the existing schema {found.relative_to(out_root)} (tick 're-run research' to rebuild)")
            return found
    data = run_search_and_extract(company, product, questionnaire_text_of(qfile), log)
    p = out_root / "auto" / f"{_norm(company)}.json"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    log(f"Schema saved -> {p}")
    return p
