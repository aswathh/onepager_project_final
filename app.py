"""
app.py - Streamlit UI for the one-pager project.

uv run streamlit run app.py

Company name + product + questionnaire -> everything runs in the backend (questionnaire -> missing fields -> web search for the
gaps -> merge -> logos from the OFFICIAL websites -> combined json -> LLM -> final json -> one-pager). Then check / fix and download.
"""
from __future__ import annotations

import io
import json
import shutil
import textwrap
from pathlib import Path

import streamlit as st
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

from rendering import fill_template as ft
from rendering.logo_extractor import check_web, http_get, slug
from rendering.validate_output import summarize, validate_onepager
from run_onepager import (build_pipeline, build_schema, field_rows, parse_questionnaire_pairs, placement_checks, init_map, load_fixes, logo_flag, prepare_pipeline,
                          render_png, save_fixes, save_manual_logo, set_path)  # the whole backend is run_onepager.py

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output"
TEMPLATES = ROOT / "templates"
ICON = {"PASS": "✅", "WARN": "⚠️", "FAIL": "❌"}

st.set_page_config(page_title="One-pager generator", page_icon="📄", layout="wide")


def _offline(url):
    raise IOError("web fetching is switched off")


def company_name_of(path: Path):
    try:
        data = json.load(open(path, encoding="utf-8"))
        return (data.get("company") or {}).get("company_name") or data.get("company_name")
    except Exception:
        return None


# ------------------------------------------------------------------ preview without LibreOffice
def draw_preview(pptx: Path, width: int = 1300) -> Image.Image:
    """Simple drawing of the slide (tables, text, pictures) for machines without LibreOffice. Approximate."""
    prs = Presentation(str(pptx))
    k = width / prs.slide_width
    img = Image.new("RGB", (width, int(prs.slide_height * k)), "white")
    d = ImageDraw.Draw(img)

    def font(px):
        for f in ("arial.ttf", "DejaVuSans.ttf"):
            try:
                return ImageFont.truetype(f, max(px, 8))
            except OSError:
                pass
        return ImageFont.load_default()

    def write(box, text, tf=None, color="black"):
        sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size] if tf is not None else []
        px = int((max(sizes) if sizes else 12) * 12700 * k)
        x, y, w, h = (v * k for v in box)
        lines = [ln for part in text.split("\n") for ln in (textwrap.wrap(part, max(int(w / (px * 0.55)), 1)) or [""])]
        top = y + max((h - len(lines) * px * 1.2) / 2, 0)
        for i, ln in enumerate(lines):
            tw = d.textlength(ln, font=font(px))
            d.text((x + max((w - tw) / 2, 0), top + i * px * 1.2), ln, fill=color, font=font(px))

    for sh, box in ft._iter_shapes(prs.slides[0].shapes):
        x, y, w, h = (v * k for v in box)
        if sh.shape_type == 6:
            continue
        if ft._is_picture(sh):
            try:
                pic = Image.open(io.BytesIO(sh.image.blob)).convert("RGBA").resize((max(int(w), 1), max(int(h), 1)))
                img.paste(pic, (int(x), int(y)), pic)
            except Exception:
                d.rectangle([x, y, x + w, y + h], outline="red")
        elif getattr(sh, "has_table", False) and sh.has_table:
            for _r, _c, cell, cbox, _ in ft._cells(sh):
                cx, cy, cw, ch = (v * k for v in cbox)
                d.rectangle([cx, cy, cx + cw, cy + ch], outline="#8EA9C8")
                write(cbox, cell.text_frame.text, cell.text_frame)
        elif sh.has_text_frame:
            fill = None
            try:
                fill = f"#{sh.fill.fore_color.rgb}" if sh.fill.type == 1 else None
            except Exception:
                pass
            if fill:
                d.rectangle([x, y, x + w, y + h], fill=fill)
            write(box, sh.text_frame.text, sh.text_frame, "white" if fill and fill != "#FFFFFF" else "black")
    return img


# ------------------------------------------------------------------ backend run
def prepare(schema_path: Path, template: Path, website: str, fetch_web: bool, fixes: dict, status, finalize: bool = True):
    name = company_name_of(schema_path) or schema_path.stem
    out_pptx = OUT / "onepagers" / slug(name) / f"{slug(name)}.pptx"
    map_file = template.with_suffix(".map.json")
    if not map_file.exists():  # without a map nothing is placed in the template
        status.write("No template map yet - creating it automatically ...")
        init_map(template)
    mapping = json.load(open(map_file, encoding="utf-8"))
    status.write("6. Logos from the official websites, then the combined json goes to the LLM ...")
    prep = prepare_pipeline(schema_path, template, out_pptx, mapping=mapping, company_website=website or None,
                            fetch=http_get if fetch_web else _offline, fixes=fixes, finalize=finalize,
                            log=lambda m: status.write(m) if m.startswith(("STEP", "LLM")) else None)
    return {**prep, "name": name, "schema_path": schema_path, "work": out_pptx.parent}


def build(prep: dict, template: Path, fields: dict | None):
    """Fill the template from the final json (+ the fields the user edited), then validate."""
    data = json.load(open(prep["final"], encoding="utf-8"))
    for k, v in (fields or {}).items():
        set_path(data, k, v)
    json.dump(data, open(prep["final"], "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    built = build_pipeline(prep["final"], template, prep["out_pptx"], mapping=prep["mapping"])
    checks = validate_onepager(prep["out_pptx"], data, prep["mapping"]) + placement_checks(prep["out_pptx"], data, prep["mapping"])
    return {"report": built["report"], "checks": checks, "schema": data, "pptx": prep["out_pptx"]}


# ------------------------------------------------------------------ page
st.title("📄 One-pager generator")

with st.sidebar:
    st.header("Settings")
    templates = sorted(TEMPLATES.glob("*.pptx")) if TEMPLATES.exists() else []
    template = st.selectbox("Template", templates, format_func=lambda p: p.name, key="template") if templates else None
    if template is None:
        st.error("No template in templates/. Put your .pptx template in the templates/ folder")
    website = st.text_input("Company website (optional)", placeholder="https://www.company.com", key="website")
    fetch_web = st.checkbox("Fetch logos from the official websites", True, key="fetch_web")
    ignore_saved = st.checkbox("Ignore data saved from earlier runs", False, key="ignore_saved")

company = st.text_input("Company name", placeholder="e.g. Assessli", key="company")
product = st.text_input("Product name (optional)", key="product",
                        help="Shown in the blue box. If the questionnaire has no product name, type it here.")
qfile = st.file_uploader("Questionnaire (optional)", type=["pdf", "docx", "pptx", "txt", "md", "json"], key="qfile")

if st.button("Generate one-pager", type="primary", disabled=not (company and template), key="go"):
    for k in ("prep", "result", "fields"):
        st.session_state.pop(k, None)
    with st.status("Working in the backend ...", expanded=True) as status:
        try:
            if fetch_web:
                ok, why = check_web()
                if not ok:
                    raise RuntimeError(f"Cannot reach the web, so official logos cannot be fetched: {why}")
            schema_path = build_schema(company, product, qfile, OUT, status.write, force=ignore_saved, website=website)
            work = OUT / "onepagers" / slug(company_name_of(schema_path) or schema_path.stem)
            work.mkdir(parents=True, exist_ok=True)
            prep = prepare(schema_path, template, website, fetch_web, load_fixes(work), status)
            status.write("7. Filling the template and validating ...")
            st.session_state["prep"] = prep
            st.session_state["result"] = build(prep, template, None)
            st.session_state["ver"] = st.session_state.get("ver", 0) + 1
            status.update(label="Done", state="complete")
        except Exception as e:  # show the problem instead of a stack trace
            status.update(label=f"Failed: {e}", state="error")

prep, r = st.session_state.get("prep"), st.session_state.get("result")
if prep and r:
    s = summarize(r["checks"])
    flags = [logo_flag(x) for x in prep["logos"]]
    try:
        origin = json.load(open(prep["schema_path"].with_suffix(".sources.json"), encoding="utf-8"))
    except Exception:
        origin = {}
    rows = field_rows(r["schema"], prep["mapping"], origin)
    n_empty, n_logo = sum(1 for x in rows if not x["value"]), sum(1 for f in flags if f[0] != "ok")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Company", prep["name"])
    c2.metric("✅ Passed", s["PASS"])
    c3.metric("⚠️ Warnings", s["WARN"])
    c4.metric("❌ Failed", s["FAIL"])
    (st.success if s["ok"] and not (n_empty or n_logo) else st.warning)(
        f"Validation {'passed' if s['ok'] else 'FAILED'}; {n_empty} empty field(s); {n_logo} logo(s) to check - see the Review tab.")

    t_prev, t_rev, t_val, t_logo, t_data, t_dl = st.tabs(["Preview", "Review and fix", "Validation", "Logos", "Data", "Download"])
    with t_prev:
        png = render_png(r["pptx"]) if shutil.which("soffice") or shutil.which("libreoffice") else None
        if png:
            st.image(str(png))
        else:
            st.image(draw_preview(r["pptx"]))
            st.caption("Approximate preview (install LibreOffice and poppler for the exact one). Open the .pptx for the real result.")
    with t_rev:
        st.markdown("**Fields** - edit any value, then rebuild")
        edited = st.data_editor(rows, hide_index=True, disabled=["field", "source", "status"], use_container_width=True,
                                key=f"fields_{st.session_state.get('ver', 0)}")
        edited = list(edited) if isinstance(edited, list) else edited.to_dict("records")
        st.markdown("**Logos** - fix a website, paste a logo URL or upload the logo")
        fx_new, shown, cols = {}, set(), st.columns(4)
        for i, (row, (level, why)) in enumerate(zip(prep["logos"], flags)):
            with cols[i % 4]:
                st.image(row["logo_file"], width=150) if row["logo_file"] else st.error("no logo")
                st.caption(f"{ {'ok': '✅', 'warn': '⚠️', 'missing': '❌'}[level] } **{row['slot']}**  \n{row['name']}  \n{why}")
                if row["name"] in shown:
                    continue
                shown.add(row["name"])
                with st.expander("Fix", expanded=level != "ok"):
                    site = st.text_input("Official website", row["website"] or "", key=f"site_{i}")
                    url = st.text_input("Direct logo image URL", "", key=f"url_{i}")
                    up = st.file_uploader("or upload the logo", type=["png", "jpg", "jpeg", "webp"], key=f"up_{i}")
                    fx = {}
                    if site and site != (row["website"] or ""):
                        fx["website"] = site
                    if url:
                        fx["logo_url"] = url
                    if up is not None:
                        fx["logo_path"] = save_manual_logo(prep["work"], row["name"], up.getvalue())
                    if fx:
                        fx_new[row["name"]] = fx
        changed = {x["field"]: x["value"] for x, o in zip(edited, rows) if x["value"] != o["value"]}
        if st.button("Apply my changes and rebuild", disabled=not (fx_new or changed), key="rebuild"):
            fixes = load_fixes(prep["work"])
            for k, v in fx_new.items():
                fixes[k] = {**fixes.get(k, {}), **v}
            save_fixes(prep["work"], fixes)
            with st.status("Rebuilding ...", expanded=True) as status:
                try:
                    keep = {x["field"]: x["value"] for x in edited}  # the LLM is not run again: your fields stay as shown
                    new = prepare(prep["schema_path"], template, website, fetch_web, fixes, status, finalize=False)
                    st.session_state["prep"] = new
                    st.session_state["result"] = build(new, template, keep)
                    st.session_state["ver"] += 1
                    status.update(label="Rebuilt", state="complete")
                except Exception as e:
                    status.update(label=f"Failed: {e}", state="error")
            st.rerun()
    with t_val:
        group = st.multiselect("Show", ["PASS", "WARN", "FAIL"], default=["WARN", "FAIL"] if s["FAIL"] or s["WARN"] else ["PASS"], key="show")
        st.dataframe([{"": ICON[c.status], "group": c.group, "check": c.name, "detail": c.detail} for c in r["checks"] if c.status in group], hide_index=True)
    with t_logo:
        cols = st.columns(4)
        for i, row in enumerate(prep["logos"]):
            with cols[i % 4]:
                st.image(row["logo_file"], width=140) if row["logo_file"] else st.error("no logo")
                st.caption(f"**{row['slot']}**  \n{row['name']}  \n{row['website'] or '-'} ({row['website_from']})  \n{row['note']}")
    with t_data:
        qtxt = prep["schema_path"].with_suffix(".questionnaire.txt")
        if qtxt.exists():
            with st.expander("What was read from the questionnaire"):
                text = qtxt.read_text(encoding="utf-8")
                st.write("Labelled answers found word for word:")
                st.dataframe([{"field": k, "value": v[:200]} for k, v in parse_questionnaire_pairs(text).items()], hide_index=True)
                st.text_area("Text extracted from the file", text[:6000], height=200)
        st.json(r["schema"], expanded=False)
        notes = prep["notes"] + r["report"].warnings
        if notes:
            st.write("\n".join(f"- {n}" for n in notes))
    with t_dl:
        st.download_button("⬇️ Download .pptx", r["pptx"].read_bytes(), file_name=r["pptx"].name, key="dl_pptx",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        st.download_button("⬇️ Download final data (.json)", json.dumps(r["schema"], indent=2, ensure_ascii=False),
                           file_name=f"{r['pptx'].stem}_final.json", key="dl_json")
