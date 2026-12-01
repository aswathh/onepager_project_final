"""
Tests for the one-pager rendering code (fill_template, logo_extractor, field rules, merge, run_onepager).
Offline: websites and Wikidata are simulated. Run from the project root:

    uv run python -m rendering.make_template        # once: creates templates + test assets
    uv run python tests/test_onepager_render.py     # every line should say PASS
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import json
from pptx import Presentation
from rendering.fill_template import fill_template, validate

ASSETS = ROOT / "tests" / "assets"
T, S, O = ASSETS / "template_tokens.pptx", ASSETS, ROOT / "output" / "test_render"
O.mkdir(parents=True, exist_ok=True)
ok = True
def check(name, cond):
    global ok; ok &= bool(cond); print(("PASS " if cond else "FAIL ") + name)

def slide_text(p):
    out = []
    def walk(shapes):
        for s in shapes:
            if s.shape_type == 6: walk(s.shapes)
            elif getattr(s, "has_table", False) and s.has_table:
                out.extend(c.text for r in s.table.rows for c in r.cells)
            elif s.has_text_frame: out.append(s.text_frame.text)
    walk(Presentation(str(p)).slides[0].shapes)
    return "\n".join(out)

def pictures(p): return sum(s.shape_type == 13 for s in Presentation(str(p)).slides[0].shapes)

# 1. valid schema
v = validate(json.load(open(S / "zenith.json")))
check("valid schema has no validation errors", v.ok)
rep = fill_template(T, S / "zenith.json", O / "t_valid.pptx", cache_dir=O / ".c")
txt = slide_text(O / "t_valid.pptx")
check("no leftover {{tokens}}", "{{" not in txt)
check("text fields filled", all(x in txt for x in ["Zenith Labs", "Chennai, Tamil Nadu", "250K USD", "$3.1M", "Direct SaaS-led", "TinyBERT, ResNet-50, GraphSAGE"]))
check("list value joined with commas", "Logistics, Retail, Supply Chain Analytics" in txt)
check("12 logo pictures placed", pictures(O / "t_valid.pptx") == 12)
check("missing logo falls back to name text", "Customer C (no logo found)" in txt and rep.logos["key_customers[2]"] == "name-fallback")
check("every schema key was placed", not rep.unplaced_keys)

# 2. changed template layout still fills
fill_template(ASSETS / "template_tokens_mirrored.pptx", S / "zenith.json", O / "t_mirror.pptx", cache_dir=O / ".c")
check("mirrored template filled too", "{{" not in slide_text(O / "t_mirror.pptx") and pictures(O / "t_mirror.pptx") == 12)

# 3. invalid schema
rep = fill_template(T, S / "invalid_example.json", O / "t_invalid.pptx", cache_dir=O / ".c")
paths = " ".join(rep.errors)
check("bad website / missing hq / bad employees / bad funding / short description all flagged",
      all(k in paths for k in ["website", "hq", "employees", "funding", "company_description"]))
txt = slide_text(O / "t_invalid.pptx")
check("invalid values are NOT written to the slide", "forty" not in txt and "lots of money" not in txt and "Too short." not in txt)
check("unmapped schema key reported", "extra_unmapped_key" in rep.unplaced_keys)
try:
    fill_template(T, S / "invalid_example.json", O / "t_strict.pptx", strict=True, cache_dir=O / ".c"); check("strict mode raises", False)
except ValueError:
    check("strict mode raises and writes nothing", not (O / "t_strict.pptx").exists())

# 4. logo scraping (offline: fake web server responses)
import io
from PIL import Image
from rendering.logo_extractor import get_logo
def _png(color, size=(300, 120)):
    b = io.BytesIO(); Image.new("RGB", size, color).save(b, "PNG"); return b.getvalue()
PAGES = {
 "https://acme.test": b'<html><head><link rel="icon" href="/fav.png"><meta property="og:image" content="/banner.png"></head>'
                      b'<body><header><img class="site-logo" src="/img/logo.png" alt="Acme"></header></body></html>',
 "https://acme.test/img/logo.png": _png((200, 30, 30)), "https://acme.test/fav.png": _png((0, 0, 0), (32, 32)),
 "https://acme.test/banner.png": _png((9, 9, 9), (1200, 630)),
}
def fake(url):
    if url in PAGES: return PAGES[url]
    raise IOError("404 " + url)
import shutil; shutil.rmtree(O / ".lc", ignore_errors=True)
msgs = []
p = get_logo({"name": "Acme", "website": "acme.test"}, O / ".lc", fetch=fake, log=msgs.append)
check("scraper picks the <img class=logo> in the header before favicon/og:image", p and "img/logo.png" in " ".join(msgs))
check("scraped logo saved as normalised PNG", p and Image.open(p).format == "PNG")
check("no logo anywhere -> None (name fallback)", get_logo({"name": "Ghost", "website": "ghost.test"}, O / ".lc", fetch=fake) is None)

# 5. dynamic template: admin-style slide with NO tokens, filled through a map (label / shape-name based)
from rendering.fill_template import build_map
AD = ASSETS / "template_admin_style.pptx"
mp, _ = build_map(Presentation(str(AD)))
check("init-map finds all 13 labels + 3 logo rows", len(mp["labels"]) == 13 and len(mp["logo_rows"]) == 3)
check("init-map guesses company logo / name / website / descriptions / product",
      sorted(mp["shapes"].values()) == sorted(["logo:company_logo", "company_name", "website", "company_description", "product_name", "product_description"]))
rep = fill_template(AD, S / "acme.json", O / "t_admin.pptx", mapping=mp, cache_dir=O / ".c")
txt = slide_text(O / "t_admin.pptx")
check("old sample data (Zenith Labs, ZenithCore, Chennai, 250K) fully replaced", not any(x in txt for x in ["Zenith Labs", "ZenithCore", "Chennai", "250K", "TinyBERT"]))
check("new company data present", all(x in txt for x in ["Acme Vision", "VisionIQ", "Pune, Maharashtra", "$12M", "YOLOv8, SAM"]))
check("old sample logo pictures removed, only the 8 new ones remain", pictures(O / "t_admin.pptx") == 8)
check("fewer items than slots -> blank slots + warning (no {{token}} left)", "{{" not in txt and any("gtm_partners[2]" in w for w in rep.warnings))
check("more items than slots -> extras dropped + warning", any("key_customers" in w and "slots" in w for w in rep.warnings))
bad = {"labels": {"Nonexistent Label": "hq"}, "shapes": {"NoSuchShape": "company_name"}}
rep = fill_template(AD, S / "acme.json", O / "t_badmap.pptx", mapping=bad, cache_dir=O / ".c")
check("map entries that no longer exist in the template are reported", sum("not found in the template" in w for w in rep.warnings) == 2)
rep = fill_template(AD, S / "acme.json", O / "t_nomap.pptx", mapping={}, cache_dir=O / ".c")
check("no tokens and no map -> clear error, not a silent empty slide", any("nothing was filled" in e for e in rep.errors))

# 6. field_definition: funding value only, models names only, descriptions fitted + distinct, no field lost
from schemas import field_definitions as fd
check("all 20 fields are defined (no duplicate section keys swallowing fields)", len(fd.get_all_field_names()) == 20)
check("funding keeps the value only", fd.normalize_funding("Raised a total of $12 million in Series A led by Sequoia in 2023") == "12M USD"
      and fd.normalize_funding("USD 400,000") == "400K USD" and fd.normalize_funding("Bootstrapped") == "Bootstrapped" and fd.normalize_funding("") == "N/A")
check("models keep names only", fd.normalize_models("Uses YOLOv8 fine-tuned for defects and SAM (Segment Anything) for masks, etc") == ["YOLOv8", "SAM"]
      and fd.normalize_models(["BERT model", "bert"]) == ["BERT"])
t = "First sentence about the company. " * 3 + "Second part that is quite long and goes on for a while about many things."
check("description is cut to whole sentences inside the limit", len(fd.fit_to_block(t, 80)) <= 80 and fd.fit_to_block(t, 80).endswith("."))
same = "Acme builds edge vision software for factories. It runs models on low-power CPUs. " * 5
cl, notes = fd.apply_field_rules({"overview": same, "description": same, "funding": "Raised $12 million in Series A", "models": "Uses YOLOv8 for defects and SAM"},
                                 fd.get_block_limits(AD))
check("apply_field_rules fits blocks, cleans funding/models (string stays string), flags identical texts",
      len(cl["overview"]) <= 331 and cl["funding"] == "12M USD" and cl["models"] == "YOLOv8, SAM" and any("same text" in n for n in notes))

sec, _ = fd.apply_rules_to_sections({"company": {"overview": "A short overview of the company and what it builds today.", "funding": "Raised a total of $12 million in Series A"},
                                     "product": {"description": "A different text about the product and how it works.", "models": "Uses YOLOv8 for defects and SAM"}})
check("apply_rules_to_sections works on {company, product} output and keeps the structure",
      sec["company"]["funding"] == "12M USD" and sec["product"]["models"] == "YOLOv8, SAM" and set(sec) == {"company", "product"})

# 7. batch logos from the final schema (offline: fake wikidata + fake websites)
import json as _j, io as _io
from PIL import Image as _I
from rendering.logo_extractor import run_batch, split_entries
def _logo(color, size=(400, 140)):
    b = _io.BytesIO(); _I.new("RGB", size, color).save(b, "PNG"); return b.getvalue()
def _site(title): return f'<html><head><title>{title}</title></head><body><header><img class="logo" src="/logo.png"></header></body></html>'.encode()
WD = {"microsoft": ("Q1", "https://www.microsoft.com"), "sap": ("Q2", "https://www.sap.com"), "coursera": ("Q3", "https://www.coursera.org"), "notion": ("Q4", "https://www.notion.so")}
WEB = {"https://zenithlabs.example": _site("Zenith Labs - route planning"), "https://wysa.com": _site("Wysa: mental health"), "https://upgrad.com": _site("upGrad")}
for i, (k, (q, url)) in enumerate(WD.items()):
    WEB[url] = _site(k.title()); WEB[url + "/logo.png"] = _logo((20 + i * 40, 60, 160))
for u, c in (("https://zenithlabs.example", (0, 0, 0)), ("https://wysa.com", (120, 120, 200)), ("https://upgrad.com", (220, 40, 50))):
    WEB[u + "/logo.png"] = _logo(c)
def fake_web(url):
    if "wikidata.org" in url and "wbsearchentities" in url:
        name = url.split("search=")[1].split("&")[0].replace("%20", " ").lower()
        return _j.dumps({"search": [{"id": WD[name][0], "label": name}] if name in WD else []}).encode()
    if "wikidata.org" in url and "wbgetentities" in url:
        ids = url.split("ids=")[1].split("&")[0].split("%7C")
        ents = {WD[k][0]: {"claims": {"P856": [{"mainsnak": {"datavalue": {"value": WD[k][1]}}}]}} for k in WD if WD[k][0] in ids}
        return _j.dumps({"entities": ents}).encode()
    if url in WEB: return WEB[url]
    raise IOError("404 " + url)
final = {"company": {"company_name": "Zenith Labs", "gtm_partners": "Microsoft (reseller), SAP - cloud partner; Notion", "key_customers": ["Coursera", "upGrad (EdTech)"],
                     "competitors": "Wysa, Smart Eye, Nowhere Corp", "revenue": "5.2M"}, "product": {"product_name": "ZenithCore"}}
_j.dump(final, open(O / "final.json", "w"))
(O / "ok").mkdir(exist_ok=True)
rep = run_batch(O / "final.json", O / "final_with_logos.json", O / "logos", company_website="https://zenithlabs.example", fetch=fake_web, log=lambda m: None)
out = _j.load(open(O / "final_with_logos.json"))
check("split_entries strips '(reseller)' / '- cloud partner' and splits on , ; and keeps lists", [e["name"] for e in split_entries("Microsoft (reseller), SAP - cloud partner; Notion")] == ["Microsoft", "SAP", "Notion"])
check("13-slot logic: company + 3 + 2 + 3 = 9 slots listed for this schema", len(rep) == 9)
check("websites found via wikidata / guessed from the title / given", {r["name"]: r["website_from"] for r in rep}["Microsoft"] == "wikidata"
      and {r["name"]: r["website_from"] for r in rep}["Wysa"].startswith("guessed"))
check("a company with no findable site is reported, not invented", [r for r in rep if r["name"] == "Nowhere Corp"][0]["logo_file"] is None)
check("7 of 9 logos fetched as PNG files (Smart Eye and Nowhere Corp have no findable site)", sum(1 for r in rep if r["logo_file"]) == 7 and all(Path(r["logo_file"]).exists() for r in rep if r["logo_file"]))
check("schema keeps its shape; rows become lists of {name, website, logo_path}",
      out["company"]["gtm_partners"][0]["name"] == "Microsoft" and out["company"]["gtm_partners"][0]["logo_path"].endswith("logos/microsoft.png")
      and out["company"]["company_logo"]["logo_path"].endswith("zenith-labs.png") and out["company"]["revenue"] == "5.2M")
# the enriched schema straight into the filler (admin-style template, dotted keys of the sectioned schema)
pic = [s.name for s in Presentation(str(AD)).slides[0].shapes if s.shape_type == 13 and s.left < 3000000 and s.top < 1500000][0]
mp2 = {"logo_rows": {"GTM Partners": "company.gtm_partners", "Key Customers": "company.key_customers", "Main Competitors": "company.competitors"},
       "shapes": {pic: "logo:company.company_logo"}}
fill_template(AD, O / "final_with_logos.json", O / "t_logos.pptx", mapping=mp2, cache_dir=O / ".c")
check("filler places the fetched logos (company 1 + 3 partners + 2 customers + 1 competitor)", pictures(O / "t_logos.pptx") == 7 and "Nowhere Corp" in slide_text(O / "t_logos.pptx"))

# 8. one command: sectioned schema -> field rules -> logos -> filled template (admin-style slide, map written by --init-map)
import json as _j2
from run_onepager import init_map, run_pipeline
WEB["https://acmevision.ai"] = _site("Acme Vision"); WEB["https://acmevision.ai/logo.png"] = _logo((10, 120, 90))
final2 = {"company": {"company_name": "Acme Vision", "overview": "Acme Vision builds edge computer-vision software for factory inspection and runs optimised models on low-power CPUs. " * 6,
                      "headquarters": "Pune, Maharashtra", "employee_count": "40 employees", "funding": "$12 million", "revenue": "Revenue: 5.2M",
                      "gtm_partners": "Microsoft (reseller), SAP, Notion", "key_customers": "Coursera, upGrad", "competitors": "Wysa, Smart Eye"},
          "product": {"product_name": "VisionIQ", "description": "VisionIQ is an inspection platform that packages detection models for edge devices with a monitoring dashboard. " * 6,
                      "vertical_market": "Manufacturing, Automotive", "route_to_market": "Channel partners", "inference_hardware": "Intel Xeon CPU",
                      "deployment_type": "Edge", "training_hardware": "NVIDIA A100", "models": "Uses YOLOv8 fine-tuned for defects and SAM (Segment Anything)",
                      "ai_framework": "PyTorch", "serving_framework": "OpenVINO", "additional_ai_software_stack": "OpenCV, FastAPI, MQTT"}}
_j2.dump(final2, open(O / "final2.json", "w"))
import shutil as _sh; _sh.copy(AD, O / "admin.pptx")
mpf = init_map(O / "admin.pptx")
res = run_pipeline(O / "final2.json", O / "admin.pptx", O / "e2e" / "acme.pptx", company_website="https://acmevision.ai", fetch=fake_web, log=lambda m: None)
txt = slide_text(res["pptx"])
check("init-map writes the map with the section keys of the extraction schema",
      _j2.load(open(mpf))["labels"]["HQ"] == "company.headquarters" and _j2.load(open(mpf))["logo_rows"]["GTM Partners"] == "company.gtm_partners")
check("e2e: text filled, old sample data gone, no tokens left",
      all(x in txt for x in ["Acme Vision", "VisionIQ", "Pune, Maharashtra", "Manufacturing, Automotive", "OpenCV, FastAPI, MQTT"])
      and not any(x in txt for x in ["Zenith Labs", "ZenithCore", "Chennai", "{{"]))
check("e2e: field rules applied (funding value only, revenue label removed, employees number only, models names only)",
      all(x in txt for x in ["12M USD", "YOLOv8, SAM"]) and "Revenue:" not in txt.replace("Revenue\n", "") and "40 employees" not in txt)
check("e2e: overview and description fitted to the template blocks", max(len(x) for x in [res["pptx"].name] ) > 0 and
      all(len(v) <= 600 for v in (_j2.load(open(O / "e2e" / "acme_clean.json"))["company"]["overview"], _j2.load(open(O / "e2e" / "acme_clean.json"))["product"]["description"])))
check("e2e: 7 logo pictures, unresolved competitor shown by name", pictures(res["pptx"]) == 7 and "Smart Eye" in txt)
check("e2e: no validation errors", not res["report"].errors)

# 9. merge step: the website text wins for overview / description, everything else keeps its priority
from processing.merge_results import merge_extractions
from schemas.one_pager_schema import OnePagerExtraction
q = OnePagerExtraction.model_validate({"company": {"company_name": "Z", "overview": "Questionnaire overview text.", "headquarters": "Chennai"},
                                       "product": {"product_name": "P", "description": "Questionnaire description."}})
ok_web = lambda section, answer: {"section": section, "status": "extracted", "answer": answer, "evidence": "quote", "source_url": "https://zenithlabs.example/about"}
web = {"overview": ok_web("company", "Website overview text."), "headquarters": ok_web("company", "Pune"),
       "description": {"section": "product", "status": "not_found", "answer": None, "evidence": None, "source_url": None}}
final, prov = merge_extractions(q, web)
check("merge: overview from the website replaces the questionnaire text", final["company"]["overview"] == "Website overview text." and prov["overview"]["selected_source"] == "web")
check("merge: other fields keep the questionnaire priority", final["company"]["headquarters"] == "Chennai")
check("merge: no valid website answer -> questionnaire description kept", final["product"]["description"] == "Questionnaire description.")

# 10. questionnaire extractor with the new rules (simulated model, real schemas)
import re as _re
import llm.questionnaire_extractor as qe
seen = {}
def fake_model(prompt, output_schema, num_predict=512, system_prompt=None):
    f = _re.search(r"FIELD NAME: (\w+)", prompt).group(1); seen[f] = prompt
    a = {"overview": ("Acme Vision builds edge computer-vision software for factory inspection.", "Acme Vision builds edge computer-vision software for factory inspection."),
         "funding": ("$12 million", "We raised a total of $12 million in Series A"), "revenue": ("Revenue: 5.2M", "Revenue: 5.2M"),
         "models": ("YOLOv8 fine-tuned for defects and SAM (Segment Anything)", "We use YOLOv8 fine-tuned for defect detection and SAM (Segment Anything) for segmentation.")}.get(f)
    return {"answer": a[0], "evidence": a[1]} if a else {"answer": None, "evidence": None}
qtext = ("Company overview | Acme Vision builds edge computer-vision software for factory inspection.\nFunding | We raised a total of $12 million in Series A led by Sequoia.\n"
         "Annual revenue | Revenue: 5.2M\nModels | We use YOLOv8 fine-tuned for defect detection and SAM (Segment Anything) for segmentation.")
orig, qe.call_ollama = qe.call_ollama, fake_model
extracted, evid, verification = qe.extract_from_questionnaire(qtext, "Acme Vision", "VisionIQ", return_evidence=True)
qe.call_ollama = orig
d = extracted.model_dump()
check("questionnaire: funding value only, revenue without its label, models names only",
      d["company"]["funding"] == "12M USD" and d["company"]["revenue"] == "5.2M" and d["product"]["models"] == "YOLOv8, SAM")
check("questionnaire: overview extracted (fallback) with questionnaire wording, not the website wording",
      d["company"]["overview"] and "official website" not in seen["overview"] and "Only if the questionnaire contains" in seen["overview"])
check("questionnaire: all 18 fields attempted, evidence verification still returned", len(verification["company"]) == 8 and len(verification["product"]) == 10)

# 11. the rest of the project still imports (these use schemas.field_definitions)
import importlib
for mod in ("processing.missing_fields_detector", "llm.web_extractor", "processing.merge_results"):
    try:
        importlib.import_module(mod); good = True
    except Exception as e:
        good = False; print("   ", mod, "->", e)
    check(f"existing module still imports: {mod}", good)

# 12. placement: logos in the right cells and the company logo top-left, also when the admin grouped the pictures
from pptx.enum.text import PP_ALIGN
from rendering.fill_template import _iter_shapes, _is_picture, build_map as _bm, apply_map
def pics_abs(p):
    return [box for sh, box in _iter_shapes(Presentation(str(p)).slides[0].shapes) if _is_picture(sh)]
IN = 914400
def cell_of(box):  # (row, col) of the logo table (x 0.55in, y 4.7in, label col 1.05in, 4 logo cols of 1.25in, rows 0.72/0.72/0.71in)
    cx, cy = (box[0] + box[2] / 2) / IN, (box[1] + box[3] / 2) / IN
    col, row = int((cx - 0.55 - 1.05) // 1.25), int((cy - 4.7) // 0.72)
    return (row, col) if 0 <= row <= 2 and 0 <= col <= 3 and 0.55 + 1.05 <= cx <= 0.55 + 1.05 + 5 else None
def in_company_slot(box):
    cx, cy = (box[0] + box[2] / 2) / IN, (box[1] + box[3] / 2) / IN
    return 0.45 <= cx <= 2.65 and 0.45 <= cy <= 2.2
for name in ("template_admin_style", "template_admin_grouped"):
    tpl = ASSETS / f"{name}.pptx"
    mpx, _ = _bm(Presentation(str(tpl)))
    out = O / f"t_{name}.pptx"
    fill_template(tpl, S / "acme.json", out, mapping=mpx, cache_dir=O / ".c")
    boxes = pics_abs(out)
    cells = sorted(c for c in (cell_of(b) for b in boxes) if c)
    check(f"{name}: company logo inside the top-left slot", sum(in_company_slot(b) for b in boxes) == 1)
    check(f"{name}: every row logo sits in its own cell (2 partners, 4 customers, 1 competitor)", cells == [(0, 0), (0, 1), (1, 0), (1, 1), (1, 2), (1, 3), (2, 0)])
    check(f"{name}: old sample logos gone, only the 8 new pictures remain", len(boxes) == 8)
# the company logo is found even when the map does not name its picture
tpl = ASSETS / "template_admin_grouped.pptx"
prs = Presentation(str(tpl))
notes = apply_map(prs, {"shapes": {"Picture that does not exist": "logo:company_logo"}}, _j.load(open(S / "acme.json")))
check("company logo: wrong picture name in the map -> picture found automatically (top-left), reported", any("found automatically" in n for n in notes))
prs = Presentation(str(tpl))
for sh, _b in list(_iter_shapes(prs.slides[0].shapes)):
    if _is_picture(sh): sh._element.getparent().remove(sh._element)
notes = apply_map(prs, {"labels": {}}, _j.load(open(S / "acme.json")))
slot = [sh for sh in prs.slides[0].shapes if sh.has_text_frame and "{{logo:company_logo}}" in sh.text_frame.text]
check("company logo: template without any picture -> slot created in the top-left corner",
      slot and slot[0].left < prs.slide_width * 0.1 and slot[0].top < prs.slide_height * 0.15 and any("top-left corner" in n for n in notes))
# text keeps the admin's formatting
prs2 = Presentation(str(O / "t_template_admin_style.pptx"))
hq = [c for sh in prs2.slides[0].shapes if getattr(sh, "has_table", False) and sh.has_table for r in sh.table.rows for c in r.cells if c.text.startswith("Pune")][0]
run = hq.text_frame.paragraphs[0].runs[0]
check("value cells keep the admin's alignment and font", hq.text_frame.paragraphs[0].alignment == PP_ALIGN.CENTER and run.font.name == "Intel One Display")

# 13. output validation: a correct slide passes, deliberately broken slides are caught
from rendering.validate_output import validate_onepager, summarize, print_report
sch = _j.load(open(O / "e2e" / "acme_with_logos.json")); mp13 = _j.load(open(mpf))
good = validate_onepager(res["pptx"], sch, mp13)
check("validator: the correct one-pager has no FAIL", summarize(good)["ok"] and summarize(good)["total"] > 30)
def broken(change):
    prs_b = Presentation(str(res["pptx"])); change(prs_b.slides[0]); prs_b.save(str(O / "broken.pptx"))
    return validate_onepager(O / "broken.pptx", sch, mp13)
def first_logo_pic(sl):
    return [sh for sh, b in _iter_shapes(sl.shapes) if _is_picture(sh) and b[1] > 4.6 * IN][0]
def change_hq(sl):
    for sh in sl.shapes:
        if getattr(sh, "has_table", False) and sh.has_table:
            for r in sh.table.rows:
                for c in r.cells:
                    if c.text.startswith("Pune"): c.text_frame.paragraphs[0].runs[0].text = "Mumbai"
def add_token(sl):
    sl.shapes.add_textbox(0, 0, 100000, 100000).text_frame.text = "{{company.revenue}}"
def stretch(sl):
    p = first_logo_pic(sl); p.width = int(p.width * 0.6)
def drop_logo(sl):
    p = first_logo_pic(sl); p._element.getparent().remove(p._element)
def move_company_logo(sl):
    for sh, b in _iter_shapes(sl.shapes):
        if _is_picture(sh) and b[0] < 3 * IN and b[1] < 2.5 * IN:
            sh.left, sh.top = int(9 * IN), int(5 * IN)
check("validator catches a changed value (HQ shows Mumbai, schema says Pune)", any(c.status == "FAIL" and c.name == "HQ" for c in broken(change_hq)))
check("validator catches a leftover {{token}}", any(c.status == "FAIL" and "token" in c.name for c in broken(add_token)))
check("validator catches a stretched logo", any(c.status == "FAIL" and "stretched" in c.detail for c in broken(stretch)))
check("validator notices a missing logo", any(c.group == "logo" and c.status != "PASS" for c in broken(drop_logo)))
check("validator catches a company logo that is not top-left", any(c.name.startswith("company logo") and c.status == "FAIL" for c in broken(move_company_logo)))

# 14. logo finding on realistic site patterns (this is where logos used to go wrong)
import tempfile as _tf
from rendering.logo_extractor import get_logo as _get_logo, resolve_website
try:
    import pymupdf as _svgr
except ImportError:
    try:
        import fitz as _svgr
    except ImportError:
        _svgr = None
if _svgr is None:
    print("SKIP  SVG checks: uv add pymupdf")
def _png2(color, size): b = io.BytesIO(); Image.new("RGB", size, color).save(b, "PNG"); return b.getvalue()
def _png_alpha(rgb, size=(400, 120)):
    b = io.BytesIO(); Image.new("RGBA", size, rgb + (255,)).save(b, "PNG"); return b.getvalue()
def white_on_transparent():
    im = Image.new("RGBA", (400, 120), (0, 0, 0, 0))
    for x in (20, 120, 220, 320): im.paste((255, 255, 255, 255), (x, 30, x + 60, 90))   # white lettering with gaps, like a real white logo
    b = io.BytesIO(); im.save(b, "PNG"); return b.getvalue()
SVG = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 60" width="200" height="60"><rect width="200" height="60" fill="#0a5dc8"/><circle cx="30" cy="30" r="18" fill="white"/></svg>'
SITE_PAGES = {
 # A: logo is an SVG file, a partners carousel with "logo" images comes BEFORE the real header in the DOM, social card is a banner
 "https://sitea.test": b'<html><head><title>SiteA</title><meta property="og:image" content="/og.png"><link rel="apple-touch-icon" href="/touch.png"></head><body>'
    b'<div class="partners-carousel"><img class="logo" src="/partners/p1.png" alt="Partner one logo"><img class="logo" src="/partners/p2.png"></div>'
    b'<header><a href="/"><img src="/assets/sitea-wordmark.svg" alt="SiteA"></a></header></body></html>',
 "https://sitea.test/partners/p1.png": _png2((200, 0, 0), (300, 100)), "https://sitea.test/partners/p2.png": _png2((0, 200, 0), (300, 100)),
 "https://sitea.test/assets/sitea-wordmark.svg": SVG, "https://sitea.test/og.png": _png2((9, 9, 9), (1200, 630)), "https://sitea.test/touch.png": _png2((10, 90, 200), (180, 180)),
 # B: lazy-loaded logo (data-src), real src is a 1x1 placeholder
 "https://siteb.test": b'<html><head><title>SiteB</title></head><body><header><a href="/"><img class="navbar-logo lazyload" src="data:image/gif;base64,R0lGODlhAQABAAAAACw=" data-src="/img/siteb-logo.png" alt="SiteB logo"></a></header></body></html>',
 "https://siteb.test/img/siteb-logo.png": _png_alpha((20, 120, 90)),
 # C: logo is an INLINE <svg> in the header (very common today); only a banner og:image otherwise
 "https://sitec.test": b'<html><head><title>SiteC</title><meta property="og:image" content="/og.png"></head><body><header><a href="/" aria-label="SiteC home">'
    + SVG.replace(b'<svg ', b'<svg class="logo" ') + b'</a></header></body></html>',
 "https://sitec.test/og.png": _png2((9, 9, 9), (1200, 630)),
 # D: header logo is white on transparent (dark header) - invisible on a white slide; a normal logo exists in the footer
 "https://sited.test": b'<html><head><title>SiteD</title></head><body><header><a href="/"><img class="logo" src="/white.png" alt="SiteD"></a></header>'
    b'<footer><img src="/logo-dark.png" alt="SiteD logo"></footer></body></html>',
 "https://sited.test/white.png": white_on_transparent(), "https://sited.test/logo-dark.png": _png_alpha((30, 30, 120)),
}
def site_fetch(url):
    if url in SITE_PAGES: return SITE_PAGES[url]
    raise IOError("404 " + url)

def _first_pixel(site, name):
    p = _get_logo({"name": name, "website": f"{site}.test"}, _tf.mkdtemp(), fetch=site_fetch, log=lambda m: None)
    if not p: return None
    im = Image.open(p).convert("RGB"); return im.getpixel((im.width // 2, im.height // 2))
if _svgr:
    check("site A: header logo (svg file) beats the partners carousel and the og:image banner", _first_pixel("sitea", "SiteA") == (10, 93, 200))
    check("site C: inline <svg> logo in the header is found and drawn", _first_pixel("sitec", "SiteC") == (10, 93, 200))
check("site B: lazy-loaded logo (data-src) is found", _first_pixel("siteb", "SiteB") == (20, 120, 90))
check("site D: white-on-transparent header logo is rejected, the readable one is used", _first_pixel("sited", "SiteD") == (30, 30, 120))
SITE_PAGES["https://sitee.test"] = b"<html><head><title>SiteE</title><meta property='og:image' content='/og.png'></head><body><header>nothing</header></body></html>"
SITE_PAGES["https://sitee.test/og.png"] = _png2((9, 9, 9), (1200, 630))
check("site E: only a banner-shaped og:image -> rejected, name is shown instead (no wrong picture)", _first_pixel("sitee", "SiteE") is None)
SITE_PAGES["https://sitef.test"] = b"<html><head><title>SiteF</title><meta property='og:image' content='/sq.png'></head><body></body></html>"
SITE_PAGES["https://sitef.test/sq.png"] = _png2((40, 40, 200), (400, 400))
check("site F: a square og:image is accepted as the logo", _first_pixel("sitef", "SiteF") == (40, 40, 200))

# wikidata: the right company is chosen among same-named items, and its Commons logo is the fallback when the site is unreadable
def wd_fetch(url):
    if "wbsearchentities" in url:
        return _j.dumps({"search": [{"id": "Q10", "label": "Notion", "description": "2016 film"},
                                    {"id": "Q11", "label": "Notion", "description": "American software company"}]}).encode()
    if "wbgetentities" in url:
        def claim(v): return [{"mainsnak": {"datavalue": {"value": v}}}]
        return _j.dumps({"entities": {"Q10": {"claims": {"P856": claim("https://film.example")}},
                                      "Q11": {"claims": {"P856": claim("https://www.notion.so"), "P154": claim("Notion-logo.svg")}}}}).encode()
    if url.startswith("https://commons.wikimedia.org/wiki/Special:FilePath/Notion-logo.svg"):
        return _png2((0, 0, 0), (600, 600))
    raise IOError("404 " + url)
site, how, verified = resolve_website("Notion", wd_fetch, {})
check("wikidata: the software company is chosen, not the film with the same name", site == "https://www.notion.so" and how == "wikidata")
msgs14 = []
p14 = _get_logo({"name": "Notion", "website": "notion.so"}, _tf.mkdtemp(), fetch=wd_fetch, log=msgs14.append)
check("wikidata: unreadable site -> the Commons logo is used and reported as such", p14 and any("Wikimedia" in m for m in msgs14))

sys.exit(0 if ok else 1)
