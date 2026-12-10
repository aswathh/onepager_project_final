"""
run_onepager.py - the whole backend in ONE file (the UI is app.py).

    company name + product + questionnaire  ->  extract questionnaire -> detect missing fields -> web enrichment for the gaps
                                            ->  merge + validate -> final structured json              (build_schema)
    final json -> field rules -> logos from the official websites -> combined json -> LLM -> final json   (prepare_pipeline)
    final json -> filled one-pager .pptx                                                               (build_pipeline)
    Sections below: merge helpers | review helpers | research workflow | template map | pipeline | command line.

Command line (same as before):

    final schema  ->  field rules (funding/revenue value only, models names only, descriptions fitted to the blocks)
                  ->  logos from the official websites (company + partners + customers + competitors)
                  ->  filled one-pager (.pptx, optional PNG preview)

First time with a template:   uv run run_onepager.py --init-map --template admin_template.pptx
(writes admin_template.map.json with YOUR section keys: company.headquarters, product.models ...; review it once)

Every company:                uv run run_onepager.py --schema final_one_pager.json --template admin_template.pptx --out out/assessli.pptx
                              [--company-website https://assessli.com] [--preview] [--refresh-logos]

The schema is the sectioned one from the extraction step: {"company": {...}, "product": {...}}.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

from rendering import fill_template as ft
from schemas.field_definitions import apply_rules_to_sections, get_block_limits
from llm.finalizer import EXPLICIT_ONLY, keep_explicit_items
from rendering.logo_extractor import http_get, resolve_website, run_batch, slug

# names used by the template map builder  ->  keys of the extraction schema
TO_SECTION_KEYS = {
    "hq": "company.headquarters", "employees": "company.employee_count", "funding": "company.funding",
    "revenue": "company.revenue", "company_name": "company.company_name", "website": "company.website",
    "company_description": "company.overview", "gtm_partners": "company.gtm_partners",
    "key_customers": "company.key_customers", "main_competitors": "company.competitors",
    "product_name": "product.product_name", "product_description": "product.description",
    "vertical_market": "product.vertical_market", "route_to_market": "product.route_to_market",
    "inference_hardware": "product.inference_hardware", "training_hardware": "product.training_hardware",
    "deployment_type": "product.deployment_type", "models": "product.models", "ai_framework": "product.ai_framework",
    "serving_framework": "product.serving_framework", "additional_ai_stack": "product.additional_ai_software_stack",
}


# ====================================================================== merge helpers (several schema files -> one)
EMPTY = (None, "", [], {})


def _names(v):
    """['OpenAI', {'name': 'Mistral AI', 'logo_path': ..}] -> 'OpenAI, Mistral AI'"""
    if isinstance(v, list):
        out = [x.get("name") if isinstance(x, dict) else str(x) for x in v]
        return ", ".join(n for n in out if n)
    return v


def _normalize_schema(d):
    d = json.loads(json.dumps(d))  # work on a copy
    d = d.get("final_data", d)
    for sec in ("company", "product"):
        d[sec] = {k: _names(v) for k, v in (d.get(sec) or {}).items() if k != "company_logo"}
    return d


def _load_schema_file(path):
    return _normalize_schema(json._load_schema_file(open(path, encoding="utf-8")))


def merge_dicts(items):
    """items = [(label, dict), ...] in priority order -> (merged, conflicts)."""
    out, conflicts = {"company": {}, "product": {}}, []
    for p, raw in items:
        d = _normalize_schema(raw)
        for sec in out:
            for k, v in d[sec].items():
                cur = out[sec].get(k)
                if cur in EMPTY:
                    out[sec][k] = v
                elif v not in EMPTY and str(v).strip().lower() != str(cur).strip().lower():
                    conflicts.append((f"{sec}.{k}", cur, v, Path(p).name))
    return out, conflicts


# ====================================================================== review helpers (used by app.py)
def get_path(data: dict, key: str):
    sec, _, field = key.partition(".")
    return (data.get(sec) or {}).get(field)


def set_path(data: dict, key: str, value):
    sec, _, field = key.partition(".")
    data.setdefault(sec, {})[field] = value if value not in ("", None) else None


def template_fields(mapping: dict) -> list[str]:
    """The text fields the template will show (section keys such as company.headquarters), logo rows excluded."""
    keys = []
    for part in ("labels", "shapes"):
        for v in (mapping.get(part) or {}).values():
            if isinstance(v, str) and not v.startswith("logo:") and v not in keys:
                keys.append(v)
    return keys


def is_blank(v) -> bool:
    """True for an empty value and for 'N/A', 'unknown', 'not applicable' ... : the user is asked to fill these in."""
    return v in (None, "", [], {}) or (isinstance(v, str) and _real(v) is None)


ROW_KEYS = ("company.gtm_partners", "company.key_customers", "company.competitors")


def current_names(data: dict, key: str) -> str:
    """Names of a partner / customer / competitor row as 'A, B, C' (the row can be a string or a list of entries)."""
    v = get_path(data, key)
    if isinstance(v, list):
        return ", ".join(str(e.get("name") if isinstance(e, dict) else e) for e in v if e)
    return v or ""


def field_rows(data: dict, mapping: dict, origin: dict | None = None) -> list[dict]:
    rows = []
    for k in template_fields(mapping):
        v = get_path(data, k)
        if isinstance(v, (list, dict)):  # partner / customer / competitor rows are reviewed as logos
            continue
        blank = is_blank(v)
        rows.append({"field": k, "value": "" if blank else v, "source": "" if blank else (origin or {}).get(k, ""),
                     "status": "❌ empty (N/A on the slide)" if blank else "✅"})
    return rows


def load_user_values(work: Path) -> dict:
    """Answers typed by the user in the review step; reused on the next run of the same company."""
    f = Path(work) / "user_values.json"
    return json.load(open(f, encoding="utf-8")) if f.exists() else {}


def save_user_values(work: Path, values: dict):
    json.dump(values, open(Path(work) / "user_values.json", "w", encoding="utf-8"), indent=1, ensure_ascii=False)


def schema_with_rows(schema_path: Path, work: Path, user_values: dict) -> Path:
    """Partner / customer / competitor names typed (or removed) by the user must be known BEFORE the logo step: write them into a copy of the schema."""
    rows = {k: v for k, v in user_values.items() if k in ROW_KEYS}  # an EMPTY value is a real answer: the user removed every name
    if not rows:
        return Path(schema_path)
    data = json.load(open(schema_path, encoding="utf-8"))
    for k, v in rows.items():
        set_path(data, k, v)
    p = Path(work) / "_schema_with_your_names.json"
    json.dump(data, open(p, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    return p


def logo_flag(row: dict) -> tuple[str, str]:
    """('ok'|'warn'|'missing', why) for one logo row of run_batch."""
    note = row.get("note", "")
    if not row.get("website"):
        return "missing", "official website not verified - enter it under Fix"
    if not row.get("logo_file"):
        return "missing", "no logo found - the name is written instead"
    if "not from the company site" in note or "Wikimedia" in note:
        return "warn", "fallback source, NOT the company site - check it is the right brand"
    if "LOW-RES" in note:
        return "warn", "low resolution"
    if row.get("ambiguous"):
        return "warn", "several possible websites - pick the right one under Fix"
    if row.get("website_verified") is None and "unreadable" in str(row.get("website_from", "")):
        return "warn", "domain equals the name but its homepage could not be read - check the website"
    if row.get("website_verified") is False:
        return "warn", "website title does not mention the name - check the website"
    if not row.get("website"):
        return "warn", "no website"
    return "ok", "from the official website"


def save_manual_logo(work: Path, name: str, data: bytes) -> str:
    d = Path(work) / "logos" / "manual"
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"{slug(name)}-{hashlib.md5(data).hexdigest()[:6]}.png"
    p.write_bytes(data)
    return str(p.resolve())


def load_fixes(work: Path) -> dict:
    f = Path(work) / "fixes.json"
    return json.load(open(f, encoding="utf-8")) if f.exists() else {}


def save_fixes(work: Path, fixes: dict):
    json.dump(fixes, open(Path(work) / "fixes.json", "w", encoding="utf-8"), indent=1, ensure_ascii=False)


# ====================================================================== research workflow (name + questionnaire -> final json)
DERIVED = ("_clean", "_with_logos", "_final", ".sources")


def _norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def _name_of(data: dict):
    return (data.get("company") or {}).get("company_name") or data.get("company_name")


def _filled(data: dict) -> int:
    """How many fields of a schema actually hold a value."""
    return sum(1 for sec in ("company", "product") for k, v in (data.get(sec) or {}).items()
               if v not in (None, "", [], {}) and k not in ("company_name", "product_name", "website", "company_logo"))


def find_saved(company: str, out_root: Path) -> list[tuple[str, dict]]:
    """Earlier schemas of this company under output/ (newest first). Derived files, logo helper files and earlier auto results are skipped, so a bad earlier run never comes back."""
    found = []
    for p in Path(out_root).rglob("*.json"):
        if p.stem.endswith(DERIVED) or "logos" in p.parts or "auto" in p.parts or ".cache" in str(p):  # auto = our own earlier output
            continue
        try:
            d = json.load(open(p, encoding="utf-8"))
            if isinstance(d, dict) and _norm(_name_of(d) or "") == _norm(company) and _filled(d) >= 3:
                found.append((p.stat().st_mtime, p.name, d))
        except Exception:
            pass
    return [(n, d) for _, n, d in sorted(found, key=lambda x: -x[0])]


def questionnaire_text_of(qfile) -> str:
    """Text of an uploaded questionnaire: pdf / docx / pptx via the project reader, txt / md / json as is."""
    if qfile is None:
        return ""
    if Path(qfile.name).suffix.lower() in (".pdf", ".docx", ".pptx"):
        from document_processing.questionnaire_reader import read_questionnaire
        res = read_questionnaire(qfile)  # {"file_name", "file_type", "extracted_text"}
        return (res.get("extracted_text") if isinstance(res, dict) else res) or ""
    return qfile.getvalue().decode("utf-8", "ignore")


# label (lower case, no colon) -> schema key. "@" = Training / Inference column pair (see parse_questionnaire_pairs)
QUESTION_LABELS = {
    "product name": "product.product_name", "solution name": "product.product_name",
    "product description": "product.description", "product overview": "product.description",
    "vertical market": "product.vertical_market", "vertical": "product.vertical_market", "target market": "product.vertical_market",
    "route to market": "product.route_to_market", "go to market": "product.route_to_market", "go-to-market": "product.route_to_market",
    "current ai framework": "product.ai_framework", "ai framework": "product.ai_framework",
    "current serving framework": "product.serving_framework", "serving framework": "product.serving_framework",
    "current ai software stack": "product.additional_ai_software_stack", "ai software stack": "product.additional_ai_software_stack",
    "additional ai software stack": "product.additional_ai_software_stack", "software stack": "product.additional_ai_software_stack",
    "model/s": "product.models", "models": "product.models", "model": "product.models", "model/s used": "product.models",
    "current inference hardware": "product.inference_hardware", "inference hardware": "product.inference_hardware",
    "current training hardware": "product.training_hardware", "training hardware": "product.training_hardware",
    "deployment type": "@product.deployment_type", "hardware": "@product.hardware", "current hardware": "@product.hardware",
    "headquarters": "company.headquarters", "hq": "company.headquarters", "employee count": "company.employee_count",
    "employees": "company.employee_count", "funding": "company.funding", "revenue": "company.revenue",
    "company overview": "company.overview", "company description": "company.overview", "about the company": "company.overview",
    "main competitors": "company.competitors", "competitors": "company.competitors", "key customers": "company.key_customers",
    "gtm partners": "company.gtm_partners", "partners": "company.gtm_partners",
}
NULL_WORDS = {"", "na", "n/a", "n.a", "n.a.", "none", "null", "nil", "-", "--", "tbd", "not applicable", "not available", "unknown",
              "not specified", "not provided", "not found"}


def _label_key(cell: str):
    """Schema key of a label / question cell, or None. Handles 'Label:', numbering ('1.', 'Q2:'), questions ('What is your annual
    revenue?') and small spelling differences ('Current AI Frameworks')."""
    import difflib
    raw = re.sub(r"\s+", " ", (cell or "").strip())
    if not raw or len(raw) > 140:
        return None
    k = re.sub(r"^(q?\d+\s*[\).:\-]|[a-z]\s*[\).])\s*", "", raw.rstrip(":?").strip().lower()).strip()
    if k in QUESTION_LABELS:
        return QUESTION_LABELS[k]
    if ":" in k:  # 'Label: value' in ONE cell is handled by the inline rule, never as a label-only cell
        return None
    if (raw.endswith("?") or (len(k) <= 70 and re.match(r"^(what|which|who|where|how|please|list|describe|provide)\b", k))):
        for alias in sorted(QUESTION_LABELS, key=len, reverse=True):  # question wording: the longest known label inside it
            if re.search(r"\b" + re.escape(alias) + r"\b", k):
                return QUESTION_LABELS[alias]
    if len(k) <= 40:
        m = difflib.get_close_matches(k, list(QUESTION_LABELS), n=1, cutoff=0.88)
        if m:
            return QUESTION_LABELS[m[0]]
    return None


def _real(v: str):
    v = (v or "").strip()
    if v.lower().strip(" .") in NULL_WORDS or (len(v) <= 60 and re.match(r"^(n/?a|not applicable|none|nil)\b", v, re.I)):
        return None  # "NA", "Not applicable (no training workload)." = no answer
    return v


def questionnaire_rows(qfile=None, text: str = "") -> list[list[str]]:
    """The questionnaire as rows of cells. pptx / docx are read STRUCTURALLY (real table cells, a line break inside a label
    can not split a row); every other file (pdf, txt ...) is read from its text, where ' | ' separates table cells."""
    name = (getattr(qfile, "name", "") or "").lower()
    data = qfile.getvalue() if qfile is not None and hasattr(qfile, "getvalue") else None
    clean = lambda s: re.sub(r"\s+", " ", s or "").strip()
    rows: list[list[str]] = []
    try:
        if data and name.endswith(".pptx"):
            import io
            from pptx import Presentation

            def walk(shapes):
                for sh in shapes:
                    if sh.shape_type == 6:  # group
                        walk(sh.shapes)
                    elif getattr(sh, "has_table", False) and sh.has_table:
                        rows.extend([clean(c.text_frame.text) for c in row.cells] for row in sh.table.rows)
                    elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                        rows.extend([clean(p.text)] for p in sh.text_frame.paragraphs if clean(p.text))
            for slide in Presentation(io.BytesIO(data)).slides:
                walk(slide.shapes)
        elif data and name.endswith(".docx"):
            import io
            from docx import Document
            doc = Document(io.BytesIO(data))
            for p in doc.paragraphs:
                if clean(p.text):
                    rows.append([clean(p.text)])
            for t in doc.tables:
                rows.extend([clean(c.text) for c in row.cells] for row in t.rows)
    except Exception:
        rows = []
    if not rows:
        for line in (text or "").splitlines():
            if line.strip():
                rows.append([c.strip() for c in line.split(" | ")] if " | " in line else [line.strip()])
    return rows


def _parse_rows(rows: list[list[str]]) -> dict:
    out, cols = {}, None
    for n, cells in enumerate(rows):
        low = [c.lower() for c in cells]
        if "training" in low and "inference" in low:  # header row of a Training / Inference table
            cols = (low.index("training"), low.index("inference"))
            continue
        for i, c in enumerate(cells):
            key = _label_key(c) if c else None
            if not key:
                # 'Label: value' inside one cell
                m = re.match(r"^\s*[-*\u2022]?\s*([A-Za-z][A-Za-z /&'()\-]{1,40}?)\s*:\s*(\S.*)$", c or "")
                k2 = _label_key(m.group(1)) if m else None
                if k2 and _real(m.group(2)):  # 'Hardware: ...' / 'Deployment type: ...' on one line = the inference side
                    out.setdefault({"@product.hardware": "product.inference_hardware"}.get(k2, k2.lstrip("@")), _real(m.group(2)))
                continue
            vals = [(j, v) for j, v in enumerate(cells) if j > i and v.strip() and not _label_key(v)]
            if key.startswith("@"):
                tr = inf = None
                if cols and len(cells) > 2:  # a value right of (or at) the Inference column is inference, anything left of it is training
                    for j, v in vals:
                        if j >= cols[1]:
                            inf = inf or _real(v)
                        else:
                            tr = tr or _real(v)
                elif vals:
                    tr, inf = (_real(vals[0][1]), _real(vals[-1][1])) if len(vals) > 1 else (None, _real(vals[0][1]))
                if key == "@product.hardware":
                    for k2, v2 in (("product.training_hardware", tr), ("product.inference_hardware", inf)):
                        if v2:
                            out.setdefault(k2, v2)
                elif inf or tr:
                    out.setdefault(key[1:], inf or tr)
            else:
                nxt = next((v for j, v in vals[:1] if j == i + 1 or all(not x.strip() for x in cells[i + 1:j])), None)
                if nxt is None and not vals and len(cells) == 1 and n + 1 < len(rows):
                    # label alone in its own paragraph / row: the answer is the next row
                    nxt = " ".join(x for x in rows[n + 1] if x.strip()) if not any(_label_key(x) for x in rows[n + 1]) else None
                if _real(nxt):
                    out.setdefault(key, _real(nxt))
    return out


def parse_questionnaire_pairs(text: str, qfile=None) -> dict:
    """Read the questionnaire's own labelled answers word for word - no LLM, no guessing. Works on real table cells (pptx, docx),
    on 'Label: value' lines and on question / answer layouts. 'NA' answers are skipped.
    -> {"product.models": "Yolo26", ...}"""
    return _parse_rows(questionnaire_rows(qfile, text))


def unrecognised_labels(qfile=None, text: str = "", limit: int = 12) -> list[str]:
    """Cells that look like a label or question (end with ':' or '?') but match no known label: shown when too few answers are found."""
    seen = []
    for cells in questionnaire_rows(qfile, text):
        for c in cells:
            if c and len(c) <= 90 and c.rstrip().endswith((":", "?")) and not _label_key(c) and c not in seen:
                seen.append(c)
    return seen[:limit]


def questionnaire_pairs_as_schema(pairs: dict) -> dict:
    d = {"company": {}, "product": {}}
    for k, v in pairs.items():
        sec, f = k.split(".", 1)
        d[sec][f] = v
    return d


def find_official_site(company: str, website: str = "", log=print) -> str | None:
    """Official domain of the company under the strict policy (rendering.logo_extractor.resolve_website). A website typed by
    the user is trusted; otherwise the domain must match the name AND the homepage (and look like an AI / tech company)."""
    from urllib.parse import urlparse
    if website.strip():
        site = website.strip() if website.strip().startswith("http") else "https://" + website.strip()
        return urlparse(site).netloc.lower().removeprefix("www.")
    overrides = {}
    try:
        overrides = {_norm(k): v for k, v in json.load(open("company_domains.json", encoding="utf-8")).items()}
    except Exception:
        pass
    site, how, _verified = resolve_website(company, http_get, overrides)
    log(f"   official website: {site or '-'}  ({how})")
    return urlparse(site).netloc.lower().removeprefix("www.") if site else None


def run_search_and_extract(company: str, product: str, questionnaire_text: str, log, saved=(), website: str = "", pairs: dict | None = None) -> dict:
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
    from schemas.field_definitions import get_field_definitions
    from search.ddgs_search import search_missing_fields

    defs = get_field_definitions()
    # every schema field must exist (as None): merge_extractions only fills keys that are already present
    empty = {sec: {k: None for k in fields} for sec, fields in defs.items()}
    empty["company"]["company_name"] = company
    empty["product"]["product_name"] = product or None

    log("Checking the local LLM (Ollama) ...")
    check_ollama()

    sources = []
    if questionnaire_text.strip():
        pairs = parse_questionnaire_pairs(questionnaire_text) if pairs is None else pairs
        log(f"1. Questionnaire: {len(pairs)} labelled answers read word for word ({', '.join(sorted(pairs))})")
        sources.append(("questionnaire", questionnaire_pairs_as_schema(pairs)))
        log("   LLM is reading the rest of the questionnaire ...")
        skip = {k.split(".", 1)[1] for k in (pairs or {})}  # fields already read word for word from a cell: no LLM call for them
        log(f"   {len(skip)} fields skip the LLM (answered by label cells)")
        q = extract_from_questionnaire(questionnaire_text, company, product or "", skip_fields=skip)
        sources.append(("questionnaire (LLM)", q.model_dump() if hasattr(q, "model_dump") else q))
    sources += [(f"saved: {n}", d) for n, d in saved]
    if saved:
        log(f"2. Using what is already known about {company}: {', '.join(n for n, _ in saved)}")
    sources.append(("template", empty))
    base, conflicts = merge_dicts(sources)  # questionnaire first, then saved data
    base = {sec: {k: base.get(sec, {}).get(k) for k in defs[sec]} for sec in defs}  # only real schema fields
    base["company"]["company_name"] = base["company"]["company_name"] or company
    if product and not base["product"].get("product_name"):
        base["product"]["product_name"] = product
    origin = {}  # field -> where its value came from (shown in the review table)
    for label, d in sources:
        for sec in ("company", "product"):
            for k, v in (_normalize_schema(d).get(sec) or {}).items():
                if v not in EMPTY and f"{sec}.{k}" not in origin and base[sec].get(k) not in EMPTY:
                    origin[f"{sec}.{k}"] = label

    # EXPLICIT-ONLY fields (vertical market): no assumptions. A value stays only if the questionnaire states it (label cell, or an LLM
    # answer whose words are in the questionnaire text); saved data and guesses are dropped, so the web is searched for it.
    q_llm = next((d for lab, d in sources if lab == "questionnaire (LLM)"), {})
    for key in EXPLICIT_ONLY:
        sec, fld = key.split(".", 1)
        keep = (pairs or {}).get(key)
        if not keep:
            v = (q_llm.get(sec) or {}).get(fld)
            if isinstance(v, str) and re.search(r"vertical|industr|sector|market|segment|domain", questionnaire_text or "", re.I):
                keep = keep_explicit_items(v, questionnaire_text) or None
        if base[sec].get(fld) and base[sec][fld] != keep:
            log(f"   {key}: a value from saved data / an assumption was dropped - it must be stated in the questionnaire or on the web")
        base[sec][fld] = keep

    missing = detect_missing_fields(base)
    n_missing = len(missing["all_missing_fields"])
    log(f"3. {n_missing} fields still missing")

    log("Finding the official website (strict name check) ...")
    domain = find_official_site(company, website, log)
    log(f"Official domain: {domain or 'not verified - web results will NOT be auto-trusted; type the website in the sidebar'}")

    web_results = {}
    if n_missing:
        log("4. Web enrichment for the missing fields only ...")
        found = search_missing_fields(company, product or None, missing, official_domain=domain)
        n_raw = sum(len(v.get("results", [])) for v in found.values())
        found = filter_search_results_by_identity(found, company, official_domain=domain)
        n_ok = sum(len(v.get("results", [])) for v in found.values())
        log(f"Search: {n_raw} results, {n_ok} kept after the identity check")
        if n_ok == 0:
            raise RuntimeError("Web search gave no usable results (search engine blocked / rate-limited on this network, "
                               "or the identity check rejected everything). Try again later or another network.")
        pages = crawl_search_results(found)
        chunks = chunk_crawled_pages(pages)
        log(f"Crawled {len(pages)} pages -> {len(chunks)} text chunks")
        if not chunks:
            raise RuntimeError("No page text could be crawled. Install the crawler browser once:  uv run crawl4ai-setup")
        evidence = filter_chunks_for_missing_fields(chunks, missing)
        log(f"Evidence found for {sum(1 for v in evidence.values() if v.get('evidence'))} of {len(evidence)} fields")
        web_results = extract_from_web(evidence, company_name=company, product_name=product or None, official_domain=domain)
        for key in EXPLICIT_ONLY:  # the web answer must be stated in the quoted evidence, item by item
            wd = web_results.get(key.split(".", 1)[1])
            if wd and wd.get("status") == "extracted":
                kept = keep_explicit_items(wd.get("answer") or "", wd.get("evidence") or "")
                if kept:
                    wd["answer"] = kept
                else:
                    wd.update(answer=None, status="rejected: not stated explicitly in the evidence")
                    log(f"   {key}: the web answer was an assumption (not stated in the evidence) - left empty")
        log(f"LLM extracted {sum(1 for v in web_results.values() if v.get('status') == 'extracted')} of {len(web_results)} fields")
    else:
        log("4. Nothing missing - no web search needed")

    final, _provenance = merge_extractions(base, web_results)
    log(f"5. Merged and validated: {_filled(final)} fields filled")
    if _filled(final) == 0:
        raise RuntimeError("Nothing could be extracted for this company, so no schema was saved. "
                           "See the status lines above to find which step produced 0.")
    if domain and not final["company"].get("website"):
        final["company"]["website"] = "https://" + domain  # logos are fetched from this official site
    for sec in ("company", "product"):
        for k, v in final[sec].items():
            if v not in EMPTY and f"{sec}.{k}" not in origin:
                origin[f"{sec}.{k}"] = "web"
    return final, origin


def build_schema(company: str, product: str, qfile, out_root, log, force: bool = False, website: str = "") -> Path:
    """force = ignore everything saved from earlier runs (research from scratch)."""
    out_root = Path(out_root)
    saved = [] if force else find_saved(company, out_root)
    qtext = questionnaire_text_of(qfile)
    (out_root / "auto").mkdir(parents=True, exist_ok=True)
    qpath = out_root / "auto" / f"{_norm(company)}.questionnaire.txt"
    pairs = None
    if qtext.strip() or qfile is not None:
        pairs = parse_questionnaire_pairs(qtext, qfile)
        qpath.write_text(qtext, encoding="utf-8")  # what was really read from the uploaded file (shown in the app's Data tab)
        json.dump(pairs, open(qpath.with_suffix(".pairs.json"), "w", encoding="utf-8"), indent=1, ensure_ascii=False)
        if len(pairs) < 3:
            seen = unrecognised_labels(qfile, qtext)
            log(f"   WARNING: only {len(pairs)} labelled answers found in {len(qtext)} characters of questionnaire text. "
                + (f"Labels seen but not recognised: {seen}. " if seen else "No label-like cells ('Something:') were found. ")
                + "The LLM will still read the text; add the missing wording to QUESTION_LABELS in run_onepager.py.")
    elif qpath.exists():
        qpath.unlink()
    data, origin = run_search_and_extract(company, product, qtext, log, saved, website, pairs)
    (out_root / "auto").mkdir(parents=True, exist_ok=True)
    json.dump(origin, open(out_root / "auto" / f"{_norm(company)}.sources.json", "w", encoding="utf-8"), indent=1)
    p = out_root / "auto" / f"{_norm(company)}.json"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    log(f"Final structured json saved -> {p}")
    return p


def placement_checks(pptx: Path, final_json: dict, mapping: dict) -> list:
    """Is every value of the final json really ON the slide? One PASS / FAIL line per template field - catches fields that were
    fetched but not placed (wrong map, rule dropped it, text cut)."""
    from rendering.validate_output import Check
    prs = Presentation(str(pptx))
    texts = []
    for sh, _box in ft._iter_shapes(prs.slides[0].shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            texts.append(sh.text_frame.text)
        if getattr(sh, "has_table", False) and sh.has_table:
            texts += [c.text_frame.text for row in sh.table.rows for c in row.cells]
    slide = re.sub(r"[^a-z0-9]+", "", " ".join(texts).lower())
    checks = []
    for key in template_fields(mapping):
        v = get_path(final_json, key)
        if isinstance(v, (list, dict)) or not v:
            continue
        want = re.sub(r"[^a-z0-9]+", "", str(v).lower())[:30]
        ok = want and want in slide
        checks.append(Check("placement", key, "PASS" if ok else "FAIL",
                            "on the slide" if ok else f"value '{str(v)[:50]}' is in the json but NOT on the slide"))
    return checks


def section_key(key: str) -> str:
    if key.startswith("logo:"):
        inner = key[5:]
        return "logo:" + ("company.company_logo" if inner == "company_logo" else TO_SECTION_KEYS.get(inner, inner))
    return TO_SECTION_KEYS.get(key, key)


def rules_for_sections() -> dict:
    """The per-key validation rules of fill_template, under the keys of the sectioned schema."""
    base = ft.DEFAULT_RULES
    rules = {}
    for flat, full in TO_SECTION_KEYS.items():
        if flat in base:
            rules[full] = base[flat]
    for row in ("gtm_partners", "key_customers", "competitors"):
        rules[f"company.{row}[*].name"] = base["gtm_partners[*].name"]
    # a short but real description (e.g. "Aicuda application solution oriented analytic platform.") must still be shown,
    # not replaced by N/A because it is under the default 60 characters
    import dataclasses
    for key in ("company.overview", "product.description"):
        if key in rules:
            rules[key] = dataclasses.replace(rules[key], min_len=10)
    return rules


def repair_map(template, mapping: dict) -> dict:
    """Map every {{token}} text box of the template that the map does not know yet. The guesser skipped short placeholders such as
    {{company_description}} / {{product_description}}, so the two description blocks stayed blank."""
    import re
    shapes = mapping.setdefault("shapes", {})
    prs = Presentation(str(template))
    for sh, _box in ft._iter_shapes(prs.slides[0].shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and not (getattr(sh, "has_table", False) and sh.has_table):
            m = re.fullmatch(r"\s*\{\{(\w+)\}\}\s*", sh.text_frame.text)
            key = TO_SECTION_KEYS.get(m.group(1)) if m else None
            if key and sh.name not in shapes and key not in shapes.values():
                shapes[sh.name] = key
    return mapping


def init_map(template: str | Path, map_path: str | Path | None = None) -> Path:
    mp, msgs = ft.build_map(Presentation(str(template)))
    mp = {
        "labels": {k: section_key(v) for k, v in mp["labels"].items()},
        "logo_rows": {k: section_key(v) for k, v in mp["logo_rows"].items()},
        "shapes": {k: section_key(v) for k, v in mp["shapes"].items()},
    }
    mp = repair_map(template, mp)
    dest = Path(map_path) if map_path else Path(template).with_suffix(".map.json")
    json.dump(mp, open(dest, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    print("\n".join(msgs))
    print(f"\nmap written -> {dest}\nCheck the GUESS lines (which shape is the company name, overview ...) and fix them in the json.")
    return dest


def render_png(pptx: Path, dpi: int = 110, timeout: int = 45) -> Path | None:
    """Exact picture of the slide through LibreOffice. Never blocks longer than `timeout` seconds: returns None instead."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe or not shutil.which("pdftoppm"):
        print("preview skipped: needs LibreOffice (soffice) and pdftoppm installed")
        return None
    try:
        with tempfile.TemporaryDirectory() as tmp:
            subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(pptx)], check=True, capture_output=True, timeout=timeout)
            out = pptx.with_suffix("")
            subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-singlefile", str(Path(tmp) / (pptx.stem + ".pdf")), str(out)], check=True, timeout=timeout)
        return out.with_suffix(".png")
    except (subprocess.TimeoutExpired, subprocess.CalledProcessError, OSError) as e:
        print(f"preview skipped: LibreOffice did not finish ({type(e).__name__})")
        return None


def _apply_fixes(cleaned: dict, fixes: dict) -> dict:
    """Manual corrections from the review screen: {name: {"website":..., "logo_url":..., "logo_path":...}} are written into
    the partner / customer / competitor entries (and the company itself) so the logo step uses exactly that."""
    from rendering.logo_extractor import NAME_KEYS, ROWS, SITE_KEYS, _find, norm, split_entries
    fx = {norm(k): {a: b for a, b in v.items() if b} for k, v in fixes.items()}
    for keys in ROWS.values():
        container, key = _find(cleaned, keys)
        if container is None:
            continue
        entries = split_entries(container[key])
        for e in entries:
            e.update(fx.get(norm(e["name"]), {}))
        container[key] = entries
    nc, nk = _find(cleaned, NAME_KEYS)
    own = fx.get(norm((nc or {}).get(nk) or ""), {})
    if own.get("website"):
        sc, sk = _find(cleaned, SITE_KEYS)
        (sc or nc)[sk or "website"] = own["website"]
    return cleaned


def prepare_pipeline(schema_path, template, out_pptx, *, mapping=None, company_website=None, domains="company_domains.json",
                     refresh_logos=False, fetch=http_get, log=print, fixes=None, finalize=True) -> dict:
    """STEP A (before anything is built): field rules + logos. Returns everything the review screen needs."""
    out_pptx = Path(out_pptx)
    work = out_pptx.parent
    work.mkdir(parents=True, exist_ok=True)
    stem = out_pptx.stem
    if mapping is None:
        mp_file = Path(template).with_suffix(".map.json")
        mapping = json.load(open(mp_file, encoding="utf-8")) if mp_file.exists() else {}
    elif not isinstance(mapping, dict):
        mapping = json.load(open(mapping, encoding="utf-8"))
    mapping = repair_map(template, mapping)

    schema = json.load(open(schema_path, encoding="utf-8"))
    limits = get_block_limits(template, mapping=mapping)
    cleaned, notes = apply_rules_to_sections(schema, limits)
    if fixes:
        cleaned = _apply_fixes(cleaned, fixes)
    cleaned_path = work / f"{stem}_clean.json"
    json.dump(cleaned, open(cleaned_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    for n in notes:
        log(f"field rule: {n}")

    with_logos = work / f"{stem}_with_logos.json"
    logos = run_batch(cleaned_path, with_logos, work / "logos", company_website, domains,
                      refresh=refresh_logos, fetch=fetch, log=log)

    # combined json (data + logo info) -> LLM -> final json
    combined = json.load(open(with_logos, encoding="utf-8"))
    final = combined
    if finalize:
        try:
            from llm.finalizer import finalize_combined
            final, fnotes = finalize_combined(combined, limits, log, source=schema)
            notes = notes + fnotes
        except Exception as e:  # the rule-based values are already clean; never block the build
            notes = notes + [f"LLM finalisation skipped ({type(e).__name__}: {e}); rule-based values are used"]
    final_path = work / f"{stem}_final.json"
    json.dump(final, open(final_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    return {"out_pptx": out_pptx, "mapping": mapping, "with_logos": with_logos, "final": final_path, "cleaned": cleaned,
            "notes": notes, "logos": logos}


def build_pipeline(with_logos, template, out_pptx, *, mapping, preview=False) -> dict:
    """STEP B (after the review): fill the template from the reviewed json."""
    out_pptx = Path(out_pptx)
    report = ft.fill_template(template, with_logos, out_pptx, mapping=mapping, rules=rules_for_sections(),
                              cache_dir=out_pptx.parent / "logos" / ".fill_cache")
    return {"pptx": out_pptx, "png": render_png(out_pptx) if preview else None, "report": report}


def run_pipeline(schema_path, template, out_pptx, *, mapping=None, company_website=None, domains="company_domains.json",
                 refresh_logos=False, preview=False, fetch=http_get, log=print, fixes=None) -> dict:
    prep = prepare_pipeline(schema_path, template, out_pptx, mapping=mapping, company_website=company_website, domains=domains,
                            refresh_logos=refresh_logos, fetch=fetch, log=log, fixes=fixes)
    built = build_pipeline(prep["final"], template, out_pptx, mapping=prep["mapping"], preview=preview)
    return {**built, "logos": prep["logos"], "notes": prep["notes"]}


def main():
    ap = argparse.ArgumentParser(description="Final schema -> logos -> filled one-pager")
    ap.add_argument("--template", required=True)
    ap.add_argument("--init-map", action="store_true", help="write a starter map for this template (your section keys), then exit")
    ap.add_argument("--map", help="template map json (default <template>.map.json)")
    ap.add_argument("--schema")
    ap.add_argument("--out")
    ap.add_argument("--company-website")
    ap.add_argument("--domains", default="company_domains.json")
    ap.add_argument("--refresh-logos", action="store_true")
    ap.add_argument("--preview", action="store_true", help="also write a PNG preview (needs LibreOffice + pdftoppm)")
    a = ap.parse_args()
    if a.init_map:
        init_map(a.template, a.map)
        return 0
    if not (a.schema and a.out):
        ap.error("--schema and --out are required (unless --init-map)")
    res = run_pipeline(a.schema, a.template, a.out, mapping=a.map, company_website=a.company_website, domains=a.domains,
                       refresh_logos=a.refresh_logos, preview=a.preview)
    print()
    res["report"].print()
    print("\nsaved ->", res["pptx"], f"({res['png']})" if res["png"] else "")
    return 0 if res["report"].ok else 1


if __name__ == "__main__":
    sys.exit(main())
