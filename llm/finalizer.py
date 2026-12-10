"""llm/finalizer.py - last step: the combined json (data + logo info) goes to the LLM, which returns the final, clean text fields.

The LLM only sees and returns the TEXT fields. Company / product names, the website and every logo entry (partners, customers,
competitors, company_logo) are kept by code, so the LLM can never change a logo, a website or a name.
Every returned value is checked; a value that is empty, too long, or contains a number / proper noun that is not in the
original text is rejected and the original value is kept.
"""
from __future__ import annotations

import copy
import json
import re

EXPLICIT_ONLY = ("product.vertical_market",)  # never inferred: only what the questionnaire or a web page states in so many words
_STOPW = {"and", "with", "other", "sector", "sectors", "industry", "industries", "market", "markets", "services", "solutions"}


def explicit_in(item: str, text: str) -> bool:
    """Every content word of `item` (compared by its first 5 letters, so defense / defence match) occurs in `text`."""
    hay = (text or "").lower()
    words = [w for w in re.findall(r"[a-z]{4,}", item.lower()) if w not in _STOPW]
    return all(w[:5] in hay for w in words) if words else (item.strip().lower() in hay and bool(item.strip()))


def keep_explicit_items(value, text: str) -> str:
    """The comma separated items of `value` that are stated in `text`; items that are only assumed are dropped."""
    items = [i.strip() for i in re.split(r"[,;/]", str(value or "")) if i.strip()]
    return ", ".join(i for i in items if explicit_in(i, text))


SKIP = {"company_name", "product_name", "website", "gtm_partners", "key_customers", "competitors", "company_logo"}

RULES = """You finish a company one-pager. You get JSON of text fields. Return JSON with EXACTLY the same keys.
Hard rules:
- Use ONLY the given text. Never add, guess or change a fact, name or number. Do not translate numbers or currencies.
- Rewrite only to make the text clean, short and fitted to the slide block.
Formats:
- company.funding / company.revenue: only the amount (e.g. "400K USD", "INR 10Cr"), no sentences.
- company.employee_count: only the number or range (e.g. "11-50").
- company.headquarters: only the place (e.g. "Kolkata, West Bengal").
- product.models: only model names, comma separated.
- product.vertical_market, route_to_market, deployment_type, inference_hardware, training_hardware, ai_framework, serving_framework, additional_ai_software_stack: short comma-separated phrases, no full sentences.
- product.vertical_market: ONLY industries or sectors that are written in the given text. Never add, infer or generalise one.
- company.overview: 2-3 complete sentences about the company, at most {overview} characters.
- product.description: 2-3 complete sentences about the product, at most {description} characters.
Never end a sentence in the middle. Output JSON only."""


def _call_ollama(messages: list[dict], schema: dict) -> dict:
    import requests
    from llm.ollama_client import MODEL_NAME, OLLAMA_URL

    r = requests.post(OLLAMA_URL, timeout=300, json={
        "model": MODEL_NAME, "messages": messages, "stream": False, "format": schema, "think": False, "keep_alive": "30m",
        "options": {"temperature": 0, "num_ctx": 8192, "num_predict": 2500}})
    r.raise_for_status()
    content = (r.json().get("message") or {}).get("content", "").strip()
    return json.loads(re.sub(r"^```(?:json)?\s*|\s*```$", "", content, flags=re.I))


def grounded(src: str, out: str) -> bool:
    """Every number-like word and every capitalised word (not at a sentence start) of `out` must occur in `src`."""
    known = {t.lower().strip(".,;:") for t in re.findall(r"[A-Za-z0-9][A-Za-z0-9.+\-/&']*", src)}
    for m in re.finditer(r"[A-Za-z0-9][A-Za-z0-9.+\-/&']*", out):
        tok = m.group().strip(".,;:")
        starts = m.start() == 0 or out[:m.start()].rstrip().endswith((".", "!", "?"))
        if (any(c.isdigit() for c in tok) or (tok[:1].isupper() and len(tok) > 1 and not starts)) and tok.lower() not in known:
            return False
    return True


def finalize_combined(combined: dict, limits: dict, log=print, llm=_call_ollama, source: dict | None = None) -> tuple[dict, list[str]]:
    # `source` = the original answers before the field rules (the rules can cut a long answer badly, e.g. drop the model name).
    # The LLM rewrites from the original text; if its answer is rejected the rule-cleaned value in `combined` stays.
    fields = {f"{sec}.{k}": v for sec in ("company", "product") for k, v in (combined.get(sec) or {}).items()
              if k not in SKIP and isinstance(v, str) and v.strip()}
    for key in list(fields):
        sec, k = key.split(".", 1)
        raw = ((source or {}).get(sec) or {}).get(k)
        if isinstance(raw, str) and raw.strip():
            fields[key] = raw
    if not fields:
        return combined, ["LLM finalisation: no text fields to finish"]
    schema = {"type": "object", "properties": {k: {"type": "string"} for k in fields}, "required": list(fields),
              "additionalProperties": False}
    log("LLM is finishing the combined json ...")
    out = llm([{"role": "system", "content": RULES.format(**limits)},
               {"role": "user", "content": json.dumps(fields, ensure_ascii=False)}], schema)
    final, notes, changed = copy.deepcopy(combined), [], 0
    for key, src in fields.items():
        sec, f = key.split(".", 1)
        new = out.get(key)
        lim = limits["overview"] if f == "overview" else limits["description"] if f == "description" else None
        why = None
        if not isinstance(new, str) or not new.strip():
            why = "empty answer"
        elif lim and len(new.strip()) > lim:
            why = f"too long ({len(new.strip())} > {lim})"
        elif not grounded(src, new):
            why = "contains a number or name that is not in the original"
        elif key in EXPLICIT_ONLY and len(keep_explicit_items(new, src).split(", ")) != len([i for i in re.split(r"[,;/]", new) if i.strip()]):
            why = "adds a market that is not stated in the original"
        if why:
            notes.append(f"LLM value for {key} rejected ({why}); original kept")
            continue
        if new.strip() != (combined.get(sec) or {}).get(f):
            final[sec][f] = new.strip()
            changed += 1
    return final, [f"LLM finished {changed} of {len(fields)} text fields"] + notes
