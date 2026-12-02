"""
run_onepager.py - the whole flow in one command.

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
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

from rendering import fill_template as ft
from schemas.field_definitions import apply_rules_to_sections, get_block_limits
from rendering.logo_extractor import http_get, run_batch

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


def render_png(pptx: Path, dpi: int = 110) -> Path | None:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe or not shutil.which("pdftoppm"):
        print("preview skipped: needs LibreOffice (soffice) and pdftoppm installed")
        return None
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(pptx)], check=True, capture_output=True, timeout=180)
        out = pptx.with_suffix("")
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-singlefile", str(Path(tmp) / (pptx.stem + ".pdf")), str(out)], check=True)
    return out.with_suffix(".png")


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
                     refresh_logos=False, fetch=http_get, log=print, fixes=None) -> dict:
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
    cleaned, notes = apply_rules_to_sections(schema, get_block_limits(template, mapping=mapping))
    if fixes:
        cleaned = _apply_fixes(cleaned, fixes)
    cleaned_path = work / f"{stem}_clean.json"
    json.dump(cleaned, open(cleaned_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    for n in notes:
        log(f"field rule: {n}")

    with_logos = work / f"{stem}_with_logos.json"
    logos = run_batch(cleaned_path, with_logos, work / "logos", company_website, domains,
                      refresh=refresh_logos, fetch=fetch, log=log)
    return {"out_pptx": out_pptx, "mapping": mapping, "with_logos": with_logos, "cleaned": cleaned, "notes": notes, "logos": logos}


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
    built = build_pipeline(prep["with_logos"], template, out_pptx, mapping=prep["mapping"], preview=preview)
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
