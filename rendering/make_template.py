"""
make_template.py - turn a plain designed slide (no placeholders) into the token template the pipeline needs.

    uv run python make_template.py my_design.pptx                      # -> templates/my_design_template.pptx
    uv run python make_template.py my_design.pptx templates/onepager_template.pptx

It scans the slide (table labels such as HQ / Employees / GTM Partners, the biggest top-left picture, the biggest short text on the
left and right, the longest paragraphs, a text that looks like a URL), writes the {{placeholders}} into those places and saves a new
.pptx. Your design file is never changed. Check the GUESS lines and the "missing" list it prints.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from rendering import fill_template as ft
from run_onepager import TO_SECTION_KEYS

ROOT = Path(__file__).resolve().parent


def tokens_in(prs) -> set[str]:
    found = set()
    for sh, _ in ft._iter_shapes(prs.slides[0].shapes):
        frames = []
        if getattr(sh, "has_table", False) and sh.has_table:
            frames = [c.text_frame for _r, _c, c, _b, _s in ft._cells(sh)]
        elif sh.has_text_frame:
            frames = [sh.text_frame]
        for tf in frames:
            found |= {m.group(1) for m in re.finditer(r"\{\{([^}]+)\}\}", tf.text)}
    return found


def _find_token_shape(slide, token: str):
    for sh, box in ft._iter_shapes(slide.shapes):
        if sh.has_text_frame and token in sh.text_frame.text:
            return sh, box
    return None, None


def _add_box(slide, key, box, size, bold=False, name=None):
    l, t, w, h = (int(v) for v in box)
    tb = slide.shapes.add_textbox(l, t, w, h)
    tb.name = name or f"{key}_box"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = "{{" + key + "}}"
    r = tf.paragraphs[0].runs[0]
    r.font.size, r.font.bold = Pt(size), bold
    return tb


def add_missing_text_tokens(prs) -> list[str]:
    """Fallback by POSITION for the text tokens the guesser could not place (name, website, descriptions, product name):
    they go where the shipped template has them - next to the logo, under the HQ/Funding tables, in the coloured bar."""
    slide, W, H = prs.slides[0], prs.slide_width, prs.slide_height
    need = [k for k in ("company_name", "website", "company_description", "product_name", "product_description") if k not in tokens_in(prs)]
    if not need:
        return []
    notes, tables, logo_box = [], [], None
    for sh, box in ft._iter_shapes(slide.shapes):
        if getattr(sh, "has_table", False) and sh.has_table:
            tables.append((box, " ".join(c.text_frame.text for _r, _c, c, _b, _s in ft._cells(sh))))
        elif sh.has_text_frame and "{{logo:company_logo}}" in sh.text_frame.text:
            logo_box = box
    left = [t for t in tables if t[0][0] + t[0][2] / 2 < W / 2]
    right = [t for t in tables if t[0][0] + t[0][2] / 2 >= W / 2]
    info = [b for b, t in left if re.search(r"\{\{(hq|employees|funding|revenue)\}\}", t)]
    logos = [b for b, t in left if "{{logo:" in t]
    lb = logo_box or (int(W * 0.034), int(H * 0.06), int(W * 0.165), int(H * 0.233))
    x0 = min((b[0] for b, _ in left), default=int(W * 0.034))
    x1 = max((b[0] + b[2] for b, _ in left), default=int(W * 0.49))
    info_top = min((b[1] for b in info), default=lb[1] + lb[3])
    info_bot = max((b[1] + b[3] for b in info), default=info_top)
    d = max(info_top - lb[1], int(H * 0.08))
    nx = lb[0] + lb[2] + int(W * 0.01)
    nw = x1 - nx if x1 - nx > W * 0.15 else x1 - x0

    if "company_name" in need:
        _add_box(slide, "company_name", (nx, lb[1], nw, 0.62 * d), 24, True)
        notes.append("company_name: no text found, placed next to the logo")
    if "website" in need:
        _add_box(slide, "website", (nx, lb[1] + 0.545 * d, nw, 0.28 * d), 12)
        notes.append("website: no text found, placed under the company name")
    if "company_description" in need:
        top = info_bot + int(H * 0.01)
        stop = min((b[1] for b in logos), default=int(H * 0.62)) - int(H * 0.01)
        if stop - top > H * 0.05:
            _add_box(slide, "company_description", (x0, top, x1 - x0, stop - top), 12)
            notes.append("company_description: no text found, placed between the HQ/Funding tables and the logo rows")
        else:
            notes.append("company_description: NO free space between the tables - add {{company_description}} by hand")

    rx0 = min((b[0] for b, _ in right), default=int(W * 0.51))
    rx1 = max((b[0] + b[2] for b, _ in right), default=int(W * 0.96))
    r_top = min((b[1] for b, _ in right), default=int(H * 0.43))
    bar_bottom = None
    if "product_name" in need:  # the coloured bar: the widest solid-filled shape at the top right
        bars = []
        for sh, box in ft._iter_shapes(slide.shapes):
            if _is_filled_bar(sh, box, W, H):
                bars.append((box[2], sh, box))
        if bars:
            _w, sh, box = max(bars, key=lambda b: b[0])
            tf = sh.text_frame
            tf.text = "{{product_name}}"
            r, p = tf.paragraphs[0].runs[0], tf.paragraphs[0]
            r.font.size, r.font.bold = Pt(24), True
            r.font.color.rgb = RGBColor(255, 255, 255)
            p.alignment = PP_ALIGN.CENTER
            bar_bottom = box[1] + box[3]
            notes.append(f"product_name: written into the coloured bar {sh.name!r}")
        else:
            _add_box(slide, "product_name", (rx0, lb[1], rx1 - rx0, int(H * 0.08)), 24, True)
            bar_bottom = lb[1] + int(H * 0.08)
            notes.append("product_name: no coloured bar found, text box placed at the top right")
    else:
        sh, box = _find_token_shape(slide, "{{product_name}}")
        bar_bottom = box[1] + box[3] if box else lb[1] + int(H * 0.08)
    if "product_description" in need:
        top = bar_bottom + int(H * 0.01)
        _add_box(slide, "product_description", (rx0, top, rx1 - rx0, max(r_top - top - int(H * 0.01), int(H * 0.1))), 12)
        notes.append("product_description: no text found, placed under the product name")
    return notes


def _is_filled_bar(sh, box, W, H) -> bool:
    if ft._is_picture(sh) or (getattr(sh, "has_table", False) and sh.has_table) or not sh.has_text_frame:
        return False
    if box[0] + box[2] / 2 < W / 2 or box[2] < W * 0.25 or box[1] > H * 0.3 or "{{" in sh.text_frame.text:
        return False
    try:
        return sh.fill.type == MSO_FILL.SOLID
    except Exception:
        return False


def make_template(design: str | Path, out: str | Path | None = None) -> tuple[Path, list[str]]:
    design = Path(design)
    out = Path(out) if out else ROOT / "templates" / f"{design.stem}_template.pptx"
    prs = Presentation(str(design))
    mapping, msgs = ft.build_map(prs)  # flat keys: hq, employees, company_name, logo:company_logo ...
    notes = ft.apply_map(prs, mapping, {"company_logo": ""})  # writes the {{tokens}} into the slide
    notes += add_missing_text_tokens(prs)  # position fallback for whatever the guesser missed
    for sh in prs.slides[0].shapes:  # the logo box gets a clear name, like in the shipped template
        if sh.has_text_frame and sh.text_frame.text.strip() == "{{logo:company_logo}}":
            sh.name = "company_logo_slot"
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    have = tokens_in(prs)
    wanted = (set(TO_SECTION_KEYS) - {"gtm_partners", "key_customers", "main_competitors"}) | {"logo:company_logo"} | {f"logo:{r}[{i}]" for r in ("gtm_partners", "key_customers", "main_competitors") for i in range(4)}
    missing = sorted(wanted - have)
    report = msgs + notes
    report.append(f"\nsaved -> {out}")
    report.append("placeholders written: " + str(len(have)))
    report.append("MISSING (add these by hand in PowerPoint, e.g. type {{website}} into a text box): " + (", ".join(missing) if missing else "none"))
    return out, report


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    _, rep = make_template(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
    print("\n".join(rep))
