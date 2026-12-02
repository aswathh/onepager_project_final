"""
app.py - Streamlit UI for the one-pager project.

uv run streamlit run app.py

1. Prepare: research / merge -> field rules -> logos from the OFFICIAL websites.
2. Review: check every field and every logo (fix a website, paste a logo URL or upload a logo).
3. Build: fill the template -> validate -> preview + download.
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

from merge_schemas import merge_to
from pipeline_auto import build_schema
from rendering import fill_template as ft
from rendering.logo_extractor import check_web, http_get, slug
from rendering.validate_output import summarize, validate_onepager
import review
from run_onepager import build_pipeline, init_map, prepare_pipeline, render_png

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


# ------------------------------------------------------------------ step 1: prepare
def prepare(schema_path: Path, template: Path, website: str, fetch_web: bool, fixes: dict, status):
    name = company_name_of(schema_path) or schema_path.stem
    out_pptx = OUT / "onepagers" / slug(name) / f"{slug(name)}.pptx"
    map_file = template.with_suffix(".map.json")
    if not map_file.exists():  # without a map nothing is placed in the template
        status.write("No template map yet - creating it automatically ...")
        init_map(template)
    mapping = json.load(open(map_file, encoding="utf-8"))
    status.write("Applying the field rules and fetching logos from the official websites ...")
    prep = prepare_pipeline(schema_path, template, out_pptx, mapping=mapping, company_website=website or None,
                            fetch=http_get if fetch_web else _offline, fixes=fixes,
                            log=lambda m: status.write(m) if m.startswith("STEP") else None)
    return {**prep, "name": name, "schema_path": schema_path, "work": out_pptx.parent}


# ------------------------------------------------------------------ page
st.title("📄 One-pager generator")

with st.sidebar:
    st.header("Settings")
    templates = sorted(TEMPLATES.glob("*.pptx")) if TEMPLATES.exists() else []
    template = st.selectbox("Template", templates, format_func=lambda p: p.name, key="template") if templates else None
    if template is None:
        st.error("No template in templates/. Run: uv run python -m rendering.make_template")
    website = st.text_input("Company website (optional)", placeholder="https://www.company.com", key="website")
    fetch_web = st.checkbox("Fetch logos from the official websites", True, key="fetch_web")

st.subheader("1. Source of the data")
mode = st.radio("Where does the data come from?", ["Research a company on the web", "Use ready-made schema json file(s)"], key="mode")
query, product, qfile, rerun, ups = "", "", None, False, []
if mode.startswith("Research"):
    query = st.text_input("Company name", placeholder="e.g. Assessli", key="query")
    product = st.text_input("Product name (optional)", key="product")
    qfile = st.file_uploader("Questionnaire (optional)", type=["pdf", "docx", "pptx", "txt", "md", "json"], key="qfile")
    rerun = st.checkbox("Re-run research even if a finished schema exists", False, key="rerun")
else:
    ups = st.file_uploader("Schema json file(s). With several files they are merged: the FIRST file has the highest priority, "
                           "the others only fill its empty fields.", type="json", accept_multiple_files=True, key="upload")

if st.button("Prepare and review", type="primary", disabled=not ((query if mode.startswith("Research") else ups) and template), key="go"):
    for k in ("prep", "result"):
        st.session_state.pop(k, None)
    with st.status("Preparing ...", expanded=True) as status:
        try:
            if fetch_web:
                ok, why = check_web()
                if not ok:
                    raise RuntimeError(f"Cannot reach the web, so official logos cannot be fetched: {why}")
            conflicts = []
            if ups:
                (OUT / "uploads").mkdir(parents=True, exist_ok=True)
                paths = []
                for f in ups:
                    pth = OUT / "uploads" / f.name
                    pth.write_bytes(f.getvalue())
                    paths.append(pth)
                if len(paths) == 1:
                    schema_path = paths[0]
                else:
                    status.write(f"Merging {len(paths)} schema files (priority = upload order) ...")
                    name = company_name_of(paths[0]) or paths[0].stem
                    schema_path, conflicts, empty = merge_to(paths, OUT / "merged" / f"{slug(name)}.json")
                    status.write(f"Merged -> {schema_path}; still empty: {', '.join(empty) or '-'}")
            else:
                schema_path = build_schema(query, product, qfile, OUT, status.write, force=rerun)
            work = OUT / "onepagers" / slug(company_name_of(schema_path) or schema_path.stem)
            work.mkdir(parents=True, exist_ok=True)
            prep = prepare(schema_path, template, website, fetch_web, review.load_fixes(work), status)
            prep["conflicts"] = conflicts
            st.session_state["prep"] = prep
            status.update(label="Ready for review", state="complete")
        except Exception as e:  # show the problem instead of a stack trace
            status.update(label=f"Failed: {e}", state="error")

prep = st.session_state.get("prep")
if prep:
    st.subheader(f"2. Review - {prep['name']}")
    data = json.load(open(prep["with_logos"], encoding="utf-8"))
    rows = review.field_rows(data, prep["mapping"])
    flags = [review.logo_flag(r) for r in prep["logos"]]
    n_empty = sum(1 for r in rows if not r["value"])
    n_logo = sum(1 for f in flags if f[0] != "ok")
    (st.success if not (n_empty or n_logo) else st.warning)(f"{n_empty} empty field(s), {n_logo} logo(s) to check. "
                                                            "Fix them below or accept them, then build.")
    if prep.get("conflicts"):
        with st.expander(f"{len(prep['conflicts'])} merge conflict(s) - the first file's value was kept"):
            st.dataframe([{"field": k, "kept": kept, "ignored": other, "from": f} for k, kept, other, f in prep["conflicts"]], hide_index=True)

    st.markdown("**Fields** - edit any value; this is exactly what goes on the slide")
    edited = st.data_editor(rows, hide_index=True, disabled=["field", "status"], use_container_width=True, key="fields_editor")
    edited = list(edited) if isinstance(edited, list) else edited.to_dict("records")

    st.markdown("**Logos** - each one comes from the website shown; fix the website, paste a logo URL or upload the logo")
    fx_new, shown = {}, set()
    cols = st.columns(4)
    for i, (row, (level, why)) in enumerate(zip(prep["logos"], flags)):
        with cols[i % 4]:
            if row["logo_file"]:
                st.image(row["logo_file"], width=150)
            else:
                st.error("no logo")
            st.caption(f"{ {'ok': '✅', 'warn': '⚠️', 'missing': '❌'}[level] } **{row['slot']}**  \n{row['name']}  \n{why}")
            if row["name"] in shown:
                continue
            shown.add(row["name"])
            with st.expander("Fix", expanded=level != "ok"):
                site = st.text_input("Official website", row["website"] or "", key=f"site_{i}")
                url = st.text_input("Direct logo image URL", "", key=f"url_{i}")
                up = st.file_uploader("or upload the logo", type=["png", "jpg", "jpeg", "webp", "svg"], key=f"up_{i}")
                fx = {}
                if site and site != (row["website"] or ""):
                    fx["website"] = site
                if url:
                    fx["logo_url"] = url
                if up is not None and not up.name.lower().endswith(".svg"):
                    fx["logo_path"] = review.save_manual_logo(prep["work"], row["name"], up.getvalue())
                if fx:
                    fx_new[row["name"]] = fx
    if st.button("Apply logo fixes and fetch again", disabled=not fx_new, key="refix"):
        fixes = review.load_fixes(prep["work"])
        for k, v in fx_new.items():
            fixes[k] = {**fixes.get(k, {}), **v}
        review.save_fixes(prep["work"], fixes)
        with st.status("Fetching the corrected logos ...", expanded=True) as status:
            try:
                keep = prep.get("conflicts", [])
                prep = prepare(prep["schema_path"], template, website, fetch_web, fixes, status)
                prep["conflicts"] = keep
                st.session_state["prep"] = prep
                status.update(label="Updated", state="complete")
            except Exception as e:
                status.update(label=f"Failed: {e}", state="error")
        st.rerun()

    st.subheader("3. Build")
    ok_box = st.checkbox("I have checked the fields and the logos", key="reviewed")
    if st.button("Build the one-pager", type="primary", disabled=not ok_box, key="build"):
        with st.spinner("Filling the template and validating ..."):
            for r in edited:
                review.set_path(data, r["field"], r["value"])
            json.dump(data, open(prep["with_logos"], "w", encoding="utf-8"), indent=2, ensure_ascii=False)
            built = build_pipeline(prep["with_logos"], template, prep["out_pptx"], mapping=prep["mapping"])
            checks = validate_onepager(prep["out_pptx"], data, prep["mapping"])
            st.session_state["result"] = {
                "res": {"logos": prep["logos"], "notes": prep["notes"], "report": built["report"]}, "checks": checks,
                "pptx": prep["out_pptx"], "schema": data, "name": prep["name"], "conflicts": prep.get("conflicts", []),
                "missing": [r["slot"] for r in prep["logos"] if not r["logo_file"]], "attempts": 1}

r = st.session_state.get("result")
if r:
    s = summarize(r["checks"])
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Company", r["name"])
    c2.metric("✅ Passed", s["PASS"])
    c3.metric("⚠️ Warnings", s["WARN"])
    c4.metric("❌ Failed", s["FAIL"])
    (st.success if s["ok"] else st.error)("Validation passed" if s["ok"] else "Validation FAILED")
    if r["missing"]:
        st.warning("No logo for: " + ", ".join(r["missing"]) + ". The name is written there.")

    t_prev, t_val, t_logo, t_data, t_dl = st.tabs(["Preview", "Validation", "Logos", "Data", "Download"])
    with t_prev:
        png = render_png(r["pptx"]) if shutil.which("soffice") or shutil.which("libreoffice") else None
        if png:
            st.image(str(png))
        else:
            st.image(draw_preview(r["pptx"]))
            st.caption("Approximate preview (install LibreOffice and poppler for the exact one). Open the .pptx for the real result.")
    with t_val:
        group = st.multiselect("Show", ["PASS", "WARN", "FAIL"], default=["WARN", "FAIL"] if s["FAIL"] or s["WARN"] else ["PASS"], key="show")
        st.dataframe([{"": ICON[c.status], "group": c.group, "check": c.name, "detail": c.detail} for c in r["checks"] if c.status in group], hide_index=True)
    with t_logo:
        cols = st.columns(4)
        for i, row in enumerate(r["res"]["logos"]):
            with cols[i % 4]:
                st.image(row["logo_file"], width=140) if row["logo_file"] else st.error("no logo")
                st.caption(f"**{row['slot']}**  \n{row['name']}  \n{row['website'] or '-'} ({row['website_from']})  \n{row['note']}")
    with t_data:
        st.json(r["schema"], expanded=False)
        notes = r["res"]["notes"] + r["res"]["report"].warnings
        if notes:
            st.write("\n".join(f"- {n}" for n in notes))
    with t_dl:
        st.download_button("⬇️ Download .pptx", r["pptx"].read_bytes(), file_name=r["pptx"].name, key="dl_pptx",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        st.download_button("⬇️ Download data (.json)", json.dumps(r["schema"], indent=2, ensure_ascii=False),
                           file_name=f"{r['pptx'].stem}.json", key="dl_json")
