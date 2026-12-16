"""
app.py - Streamlit UI for the one-pager project.

uv run streamlit run app.py

Company name + product + questionnaire -> everything runs in the backend, then YOU review and fill in the gaps (questionnaire -> missing fields -> web search for the
gaps -> merge -> logos from the OFFICIAL websites -> combined json -> LLM -> final json -> one-pager). Then check / fix and download.
"""
from __future__ import annotations

import hashlib
import time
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
from run_onepager import (ROW_KEYS, build_pipeline, build_schema, current_names, field_rows, init_map, load_fixes, load_user_values,
                          logo_flag, parse_questionnaire_pairs, placement_checks, prepare_pipeline, render_png, save_fixes,
                          save_manual_logo, save_user_values, schema_with_rows, set_path)  # the whole backend is run_onepager.py
from schemas.field_definitions import get_field_definitions  # the whole backend is run_onepager.py

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output"
TEMPLATES = ROOT / "templates"
ICON = {"PASS": "✅", "WARN": "⚠️", "FAIL": "❌"}

st.set_page_config(page_title="One-pager generator", page_icon="📄", layout="wide")


class Tracker:
    """Progress bar inside st.status. Each stage owns a range; every log message moves the bar a bit.
    Pass it wherever a `status` (with .write) is expected."""

    def __init__(self, status):
        self.status = status
        self.bar = status.progress(0, text="Starting ...")
        self.lo = self.hi = 0.0
        self.n = 0

    def stage(self, lo, hi, text):
        self.lo, self.hi, self.n = lo, hi, 0
        self.bar.progress(int(lo * 100), text=text)

    def write(self, msg):
        self.status.write(msg)
        self.n += 1
        pct = self.lo + (self.hi - self.lo) * (1 - 0.85 ** self.n)  # never reaches the end of its stage
        self.bar.progress(min(int(pct * 100), 99), text=str(msg)[:90])

    def done(self, text="Done"):
        self.bar.progress(100, text=text)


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
DEFS = get_field_definitions()


def describe(key: str):
    """(label, help text) of a field for the questions shown to the user."""
    sec, f = key.split(".", 1)
    d = (DEFS.get(sec) or {}).get(f) or {}
    name = d.get("display_name") or {"company.website": "Company website"}.get(key) or f.replace("_", " ").title()
    hint = " ".join(x for x in (d.get("description"), ("Format: " + d["answer_format"]) if d.get("answer_format") else "") if x)
    return name, hint


def prepare(schema_path: Path, template: Path, website: str, fetch_web: bool, fixes: dict, status, finalize: bool = True, user_values=None):
    name = company_name_of(schema_path) or schema_path.stem
    out_pptx = OUT / "onepagers" / slug(name) / f"{slug(name)}.pptx"
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    map_file = template.with_suffix(".map.json")
    if not map_file.exists():  # without a map nothing is placed in the template
        status.write("No template map yet - creating it automatically ...")
        init_map(template)
    mapping = json.load(open(map_file, encoding="utf-8"))
    status.write("6. Logos from the official websites, then the combined json goes to the LLM ...")
    src = schema_with_rows(schema_path, out_pptx.parent, user_values or {})  # partner / customer names you typed come first
    prep = prepare_pipeline(src, template, out_pptx, mapping=mapping, company_website=website or None,
                            fetch=http_get if fetch_web else _offline, fixes=fixes, finalize=finalize,
                            log=lambda m: status.write(m) if m.startswith(("STEP", "LLM", "  ")) else None)
    return {**prep, "name": name, "schema_path": schema_path, "work": out_pptx.parent}


def write_values(prep: dict, values: dict):
    """Write the values the user typed / edited into the final json (exactly as typed, the LLM never touches them)."""
    data = json.load(open(prep["final"], encoding="utf-8"))
    for k, v in values.items():
        set_path(data, k, v)
    json.dump(data, open(prep["final"], "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    return data


def build(prep: dict, template: Path, values: dict | None):
    """Fill the template from the final json (+ the values the user confirmed), then validate."""
    data = write_values(prep, values or {})
    built = build_pipeline(prep["final"], template, prep["out_pptx"], mapping=prep["mapping"])
    checks = validate_onepager(prep["out_pptx"], data, prep["mapping"]) + placement_checks(prep["out_pptx"], data, prep["mapping"])
    return {"report": built["report"], "checks": checks, "schema": data, "pptx": prep["out_pptx"]}


def logo_report(prep: dict, names_new: dict, fx_new: dict, before: dict | None = None) -> list:
    """What happened to the names / fixes the user just gave (kept on screen until the next change)."""
    labels = {"company.gtm_partners": "GTM partners", "company.key_customers": "Key customers", "company.competitors": "Main competitors"}
    lines = []
    for k, typed_names in names_new.items():  # names the user removed
        now = {n.strip().lower() for n in typed_names.split(",") if n.strip()}
        gone = [n.strip() for n in (before or {}).get(k, "").split(",") if n.strip() and n.strip().lower() not in now]
        if gone:
            lines.append(f"✅ Removed from {labels[k]}: {', '.join(gone)}" + (" (the row is now empty)" if not now else ""))
    wanted = [n.strip() for v in names_new.values() for n in v.split(",") if n.strip()]
    for row in prep["logos"]:
        if row["name"] in wanted or row["name"] in fx_new:
            if row["logo_file"]:
                lines.append(f"✅ {row['slot']}: {row['name']} - logo from {row['website']}")
            elif row["website"]:
                lines.append(f"❌ {row['slot']}: {row['name']} - website {row['website']}, but no logo could be read (use Fix: logo URL or upload)")
            else:
                lines.append(f"❌ {row['slot']}: {row['name']} - no verified official website (use Fix: type the website or a hint)")
    got = {r["name"] for r in prep["logos"]}
    lines += [f"❌ {n}: not accepted as a company name" for n in wanted if n not in got]
    return lines


def apply_logo_changes(prep: dict, template: Path, website: str, fetch_web: bool, values: dict, names_new: dict, fx_new: dict, status):
    """Names typed for partners / customers / competitors and logo fixes: save them, fetch the logos again, keep every typed value."""
    fixes = load_fixes(prep["work"])
    for k, v in fx_new.items():
        fixes[k] = {**fixes.get(k, {}), **v}
    save_fixes(prep["work"], fixes)
    uv = load_user_values(prep["work"])
    uv.update(names_new)
    save_user_values(prep["work"], uv)
    tr = Tracker(status)
    tr.stage(0.0, 0.95, "Fetching logos ...")
    new = prepare(prep["schema_path"], template, website, fetch_web, fixes, tr, finalize=False, user_values=uv)
    tr.done("Logos updated")
    new["user_keys"] = prep.get("user_keys", [])
    write_values(new, values)  # the LLM is not run again; everything you typed so far is kept
    return new


# ------------------------------------------------------------------ page
st.title("📄 One-pager generator")
st.caption("Step 1: the backend collects the data  ->  Step 2: YOU fill the gaps and check everything  ->  Step 3: the final one-pager is created")

with st.sidebar:
    st.header("Settings")
    templates = sorted(TEMPLATES.glob("*.pptx")) if TEMPLATES.exists() else []
    template = st.selectbox("Template", templates, format_func=lambda p: p.name, key="template") if templates else None
    if template is None:
        st.error("No template in templates/. Put your .pptx template in the templates/ folder")
    website = st.text_input("Company website (optional)", placeholder="https://www.company.com", key="website")
    fetch_web = st.checkbox("Fetch logos from the official websites", True, key="fetch_web")
    ignore_saved = st.checkbox("Ignore data and answers saved from earlier runs", False, key="ignore_saved")
    per_row = st.select_slider("Fields per row (step 2)", options=[2, 3, 4], value=4, key="per_row")

company = st.text_input("Company name", placeholder="e.g. Assessli", key="company")
product = st.text_input("Product name (optional)", key="product",
                        help="Shown in the blue box. If the questionnaire has no product name, type it here or in step 2.")
qfile = st.file_uploader("Questionnaire (optional)", type=["pdf", "docx", "pptx", "txt", "md", "json"], key="qfile")

if st.button("1. Collect the data", type="primary", disabled=not (company and template), key="go"):
    for k in ("prep", "result", "stage"):
        st.session_state.pop(k, None)
    with st.status("Working in the backend ...", expanded=True) as status:
        try:
            tr = Tracker(status)
            tr.stage(0.00, 0.05, "Checking web access ...")
            if fetch_web:
                ok, why = check_web()
                if not ok:
                    raise RuntimeError(f"Cannot reach the web, so official logos cannot be fetched: {why}")
            tr.stage(0.05, 0.55, "Reading questionnaire and searching the web ...")
            schema_path = build_schema(company, product, qfile, OUT, tr.write, force=ignore_saved, website=website)
            work = OUT / "onepagers" / slug(company_name_of(schema_path) or schema_path.stem)
            work.mkdir(parents=True, exist_ok=True)
            uv = {} if ignore_saved else load_user_values(work)  # answers you gave in an earlier run of this company
            tr.stage(0.55, 0.97, "Logos and LLM ...")
            prep = prepare(schema_path, template, website, fetch_web, load_fixes(work), tr, user_values=uv)
            write_values(prep, {k: v for k, v in uv.items() if k not in ROW_KEYS})
            prep["user_keys"] = sorted(uv)
            tr.done("Data collected")
            st.session_state.update(prep=prep, stage="review", ver=st.session_state.get("ver", 0) + 1)
            status.update(label="Data collected - now please review it (step 2 below)", state="complete")
        except Exception as e:  # show the problem instead of a stack trace
            status.update(label=f"Failed: {e}", state="error")

prep, stage, r = st.session_state.get("prep"), st.session_state.get("stage"), st.session_state.get("result")

# ------------------------------------------------------------------ step 2: preview, edit, confirm (nothing is final yet)
def draft_preview(prep: dict, template: Path, values: dict, exact: bool = False):
    """Fill a DRAFT slide from the current values (the real files are untouched) and return it as an image.
    The quick drawing is used while you edit; the exact LibreOffice picture only when `exact` is ticked (it can be slow)."""
    data = json.load(open(prep["final"], encoding="utf-8"))
    for k, v in values.items():
        set_path(data, k, v)
    key = hashlib.md5((json.dumps(data, sort_keys=True, ensure_ascii=False) + str(exact)).encode()).hexdigest()
    cache = st.session_state.setdefault("draft_cache", {})
    if key in cache:
        return cache[key]
    dj, dp = prep["work"] / "_draft.json", prep["work"] / "_draft.pptx"
    json.dump(data, open(dj, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    build_pipeline(dj, template, dp, mapping=prep["mapping"])
    png = render_png(dp) if exact else None
    img = Image.open(png).copy() if png else draw_preview(dp)
    cache.clear()
    cache[key] = img
    return img


LABELS = {"company.gtm_partners": "GTM partners", "company.key_customers": "Key customers", "company.competitors": "Main competitors"}
LEVEL_ICON = {"ok": "✅", "warn": "⚠️", "missing": "❌"}


def card():
    """a bordered box (older Streamlit versions have no border option)"""
    try:
        return st.container(border=True)
    except TypeError:
        return st.container()


def is_long(x: dict) -> bool:
    return len(x["value"]) > 70 or x["field"].endswith(("overview", "description"))


def render_fields(group: list, ver: int, values: dict, typed: dict, ncols: int = 4):
    """Fields of one section, aligned: short fields side by side in a grid (ncols per row), long ones (descriptions) full width.
    Missing fields come first, the others keep the order of the template."""
    def one(x):
        label, hint = describe(x["field"])
        help_ = " ".join(p for p in (("Source: " + x["source"]) if x["source"] else "", hint) if p) or None
        kw = dict(key=f"fld_{ver}_{x['field']}", help=help_)
        shown = ("❌ " if not x["value"] else "") + label
        v = st.text_area(shown, x["value"], height=110, **kw) if is_long(x) else st.text_input(shown, x["value"], **kw)
        values[x["field"]] = v.strip()
        if v.strip() != x["value"].strip():
            typed[x["field"]] = v.strip()

    short = []

    def flush():
        for i in range(0, len(short), ncols):
            for col, x in zip(st.columns(ncols), short[i:i + ncols]):
                with col:
                    one(x)
        short.clear()

    for x in sorted(group, key=lambda x: bool(x["value"])):
        if is_long(x):
            flush()
            one(x)
        else:
            short.append(x)
    flush()


if prep and stage == "review":
    ver = st.session_state["ver"]
    st.header(f"2. Preview and complete: {prep['name']}")
    st.info("This is a DRAFT of your one-pager. Fields marked ❌ are still empty: fill them in below the preview (tabs: Company, Product, Partners & logos). "
            "The preview above updates when you press Enter or click outside the box. When it looks right, press Confirm at the bottom.")
    final = json.load(open(prep["final"], encoding="utf-8"))
    try:
        origin = json.load(open(prep["schema_path"].with_suffix(".sources.json"), encoding="utf-8"))
    except Exception:
        origin = {}
    origin.update({k: "you (saved earlier)" for k in prep.get("user_keys", [])})
    rows = field_rows(final, prep["mapping"], origin)
    flags = [logo_flag(x) for x in prep["logos"]]
    groups = {sec: [x for x in rows if x["field"].startswith(sec + ".")] for sec in ("company", "product")}
    miss = {sec: sum(1 for x in g if not x["value"]) for sec, g in groups.items()}
    logos_missing = sum(1 for lvl, _ in flags if lvl == "missing")
    values, typed, names_new, fx_new = {}, {}, {}, {}

    summary = st.container()  # filled at the end, when everything the user typed is known
    preview_box = st.container()  # the draft preview sits on top; it is drawn at the end, when all typed values are known

    # ---------------------------------------------------------------- right: the inputs, one tab per topic
    with st.container():
        t_comp, t_prod, t_part = st.tabs([f"🏢 Company ({miss['company']} missing)", f"📦 Product ({miss['product']} missing)",
                                          f"🤝 Partners & logos ({logos_missing} missing)"])
        with t_comp:
            render_fields(groups["company"], ver, values, typed, per_row)
        with t_prod:
            render_fields(groups["product"], ver, values, typed, per_row)
        with t_part:
            st.caption("Names separated by commas. Add or remove names and the logos change automatically. Every logo is fetched from that company's official website.")
            for col, key in zip(st.columns(len(ROW_KEYS)), ROW_KEYS):
                cur = current_names(final, key)
                with col:
                    t = st.text_input(("❌ " if not cur else "") + LABELS[key], cur, key=f"rows_{ver}_{key}")
                if t.strip() != cur.strip():
                    names_new[key] = t.strip()
            st.markdown("**Logos**")
            shown_names, cols = set(), st.columns(per_row)
            for i, (row, (level, why)) in enumerate(zip(prep["logos"], flags)):
                with cols[i % per_row]:
                    with card():
                        if row["logo_file"]:
                            st.image(row["logo_file"], width=110)
                        else:
                            st.error("no logo")
                        st.caption(f"{LEVEL_ICON[level]} **{row['name']}**  \n{row['slot']}  \n{why}")
                        if row["name"] in shown_names:
                            continue
                        shown_names.add(row["name"])
                        with st.expander("Fix", expanded=level == "missing" and not row["website"]):
                            if not row["website"]:
                                st.caption(row["website_from"])  # which search rounds were tried
                            cands = [c for c in row.get("candidates", []) if c["site"] != row["website"]]
                            if cands:
                                pick = st.selectbox("Other possible websites (pick the right one)", ["(keep the current one)"] + [f"{c['site']} - {c['title'][:50]}" for c in cands],
                                                    key=f"pick_{ver}_{i}")
                            else:
                                pick = ""
                            site = st.text_input("Official website", row["website"] or "", key=f"site_{ver}_{i}")
                            hint = st.text_input("or a hint to search again (country, product, sector)", "", key=f"hint_{ver}_{i}",
                                                 help="Example: 'maritime analytics Netherlands'. The website search loops again with this hint.")
                            url = st.text_input("Direct logo image URL", "", key=f"url_{ver}_{i}")
                            up = st.file_uploader("or upload the logo", type=["png", "jpg", "jpeg", "webp"], key=f"up_{ver}_{i}")
                            fx = {}
                            if pick and not pick.startswith("(keep"):
                                fx["website"] = pick.split(" - ")[0]
                            elif site and site != (row["website"] or ""):
                                fx["website"] = site
                            if url:
                                fx["logo_url"] = url
                            if hint.strip():
                                fx["hint"] = hint.strip()
                            if up is not None:
                                fx["logo_path"] = save_manual_logo(prep["work"], row["name"], up.getvalue())
                            if fx:
                                fx_new[row["name"]] = fx
            sig = json.dumps([names_new, fx_new], sort_keys=True)
            pending = bool(names_new or fx_new)
            st.caption("Logos are fetched automatically as soon as you change a name or fix a logo.")
            if st.button("Fetch the logos again", disabled=not pending, key=f"refix_{ver}"):
                st.session_state["last_sig"] = None  # retry the same change
            if pending and sig != st.session_state.get("last_sig"):
                with st.status("Fetching the logos for your changes ... (do not click anything until it is done)", expanded=True) as status:
                    try:
                        before = {k: current_names(final, k) for k in ROW_KEYS}
                        new = apply_logo_changes(prep, template, website, fetch_web, values, names_new, fx_new, status)
                        status.update(label="Logos updated", state="complete")
                        st.session_state.update(prep=new, ver=ver + 1, last_sig=None, apply_report=logo_report(new, names_new, fx_new, before))
                        st.rerun()
                    except Exception as e:  # keep the message on screen (no rerun after a failure)
                        if type(e).__name__ in ("RerunException", "StopException"):
                            raise
                        st.session_state.update(last_sig=sig, apply_report=[f"❌ Fetching the logos failed: {e}"])
                        status.update(label=f"Failed: {e}", state="error")
            for line in st.session_state.get("apply_report", []):
                (st.error if line.startswith("❌") else st.success)(line)

    # ---------------------------------------------------------------- left: the draft preview
    with preview_box:
        st.subheader("Preview of the one-pager (draft)")
        exact = False
        if shutil.which("soffice") or shutil.which("libreoffice"):
            exact = st.checkbox("Exact preview with LibreOffice (slower)", False, key=f"exact_{ver}")
        slot = st.empty()
        slot.info("Drawing the preview ...")
        t0 = time.time()
        try:
            img = draft_preview(prep, template, values, exact)
            with slot.container():
                try:
                    st.image(img, width=1000)
                except Exception:
                    st.image(img, width=1000)
                st.caption(f"Draft drawn in {time.time() - t0:.1f}s. It is an approximate drawing; the final .pptx is created when you confirm.")
        except Exception as e:
            slot.error(f"The preview could not be drawn: {type(e).__name__}: {e}")

    # ---------------------------------------------------------------- top: summary of where you stand
    still = [describe(k)[0] for k, v in values.items() if not v]
    with summary:
        m1, m2, m3 = st.columns(3)
        m1.metric("Empty fields (will show N/A)", len(still))
        m2.metric("Logos missing", logos_missing)
        m3.metric("Changed by you", len(typed) + len(names_new) + len(fx_new))

    # ---------------------------------------------------------------- bottom: confirm
    st.divider()
    st.write(f"{len(still)} value(s) are still empty and will show N/A" + (": " + ", ".join(still) if still else "."))
    if st.button("Confirm and create the final one-pager", type="primary", key=f"build_{ver}"):
        use, go = prep, True
        if names_new or fx_new:  # names or logo fixes that were not applied yet: apply them first, never build without them
            with st.status("Applying your name / logo changes first ...", expanded=True) as status:
                try:
                    use = apply_logo_changes(prep, template, website, fetch_web, values, names_new, fx_new, status)
                    status.update(label="Logos updated", state="complete")
                except Exception as e:
                    go = False
                    st.session_state["apply_report"] = [f"❌ Fetching the logos failed: {e}"]
                    status.update(label=f"Failed: {e}", state="error")
        if go:
            bar = st.progress(0, text="Saving your answers ...")
            uv = load_user_values(use["work"])
            uv.update(typed)  # remembered: the next run of this company starts with your answers
            save_user_values(use["work"], uv)
            bar.progress(30, text="Filling the template and validating ...")
            st.session_state.update(prep=use, result=build(use, template, values), stage="done")
            bar.progress(100, text="Done")
            st.rerun()

# ------------------------------------------------------------------ step 3: the finished one-pager
if prep and stage == "done" and r:
    s = summarize(r["checks"])
    st.header(f"3. Final one-pager: {prep['name']}")
    if st.button("Edit the values again", key="back"):
        st.session_state.update(stage="review", ver=st.session_state["ver"] + 1)
        st.rerun()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Company", prep["name"])
    c2.metric("✅ Passed", s["PASS"])
    c3.metric("⚠️ Warnings", s["WARN"])
    c4.metric("❌ Failed", s["FAIL"])
    (st.success if s["ok"] else st.error)("Validation passed" if s["ok"] else "Validation FAILED - see the Validation tab")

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
        for i, row in enumerate(prep["logos"]):
            with cols[i % 4]:
                if row["logo_file"]:
                    st.image(row["logo_file"], width=140)
                else:
                    st.error("no logo")
                st.caption(f"**{row['slot']}**  \n{row['name']}  \n{row['website'] or '-'} ({row['website_from']})  \n{row['note']}")
    with t_data:
        qtxt = prep["schema_path"].with_suffix(".questionnaire.txt")
        if qtxt.exists():
            with st.expander("What was read from the questionnaire"):
                text = qtxt.read_text(encoding="utf-8")
                st.write("Labelled answers found word for word:")
                try:
                    found_pairs = json.load(open(qtxt.with_suffix(".pairs.json"), encoding="utf-8"))
                except Exception:
                    found_pairs = parse_questionnaire_pairs(text)
                st.dataframe([{"field": k, "value": v[:200]} for k, v in found_pairs.items()], hide_index=True)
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
