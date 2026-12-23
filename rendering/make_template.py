"""
make_template.py - turn a REAL, filled company one-pager (or any designed slide) into the token template the pipeline needs.

    uv run python make_template.py tests\\assets\\assessli.pptx templates\\onepager_template.pptx

What it does (your input file is never changed):
  * every table label - known ones AND new ones like 'Founded' (HQ, Employees, Funding, Revenue, Vertical Market ... Model/s, GTM Partners ...) -> the value cell next to it
    becomes {{hq}}, {{employees}} ...; the logo rows get {{logo:gtm_partners[0..3]}} and the sample logo pictures are removed
  * the company logo picture -> {{logo:company_logo}}
  * company name / website / company description / product name / product description: the real text on the slide is found by
    POSITION and replaced by the placeholder (the old text is gone, nothing is left behind)
  * anything it cannot find is added at the standard place; the last line lists what is still missing
Tables and shapes inside groups are handled too.
"""
from __future__ import annotations

import copy
import json
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from rendering import fill_template as ft
from run_onepager import TO_SECTION_KEYS

ROOT = Path(__file__).resolve().parent
_MAP: dict = {"labels": {}, "logo_rows": {}, "shapes": {}}  # what the pipeline needs to know about THIS template (written next to it as .map.json)


def _sec(key: str) -> str:
    """standard key -> the key of the sectioned schema ('hq' -> 'company.headquarters'); custom keys are already 'company.x' / 'product.x'"""
    return key if "." in key else TO_SECTION_KEYS.get(key, key)


TEXT_KEYS = ("company_name", "website", "company_description", "product_name", "product_description")
ROWS = ("gtm_partners", "key_customers", "main_competitors")


# ------------------------------------------------------------------ hidden shapes (mc:AlternateContent)
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_SHAPE_TAGS = {qn("p:sp"), qn("p:pic"), qn("p:graphicFrame"), qn("p:grpSp"), qn("p:cxnSp")}


def _unwrap_tree(tree) -> int:
    n = 0
    for ac in list(tree.iter(f"{{{MC_NS}}}AlternateContent")):
        parent = ac.getparent()
        if parent is None:
            continue
        pick = None
        for branch in (ac.find(f"{{{MC_NS}}}Choice"), ac.find(f"{{{MC_NS}}}Fallback")):
            if branch is not None and any(ch.tag in _SHAPE_TAGS for ch in branch):
                pick = branch
                break
        kids = [ch for ch in pick if ch.tag in _SHAPE_TAGS] if pick is not None else []
        idx = parent.index(ac)
        parent.remove(ac)
        for k, ch in enumerate(kids):
            parent.insert(idx + k, ch)
        n += 1
    return n


def unwrap_alternate_content(prs) -> int:
    """PowerPoint hides some shapes (tables, pictures with effects) inside <mc:AlternateContent>; python-pptx cannot see them.
    Replace each wrapper by the shapes it holds, so every table and logo of the sample is found (slides AND their layouts)."""
    n = 0
    for slide in prs.slides:
        n += _unwrap_tree(slide.shapes._spTree)
        n += _unwrap_tree(slide.slide_layout.shapes._spTree)
    return n


# ------------------------------------------------------------------ helpers
def tokens_in(prs) -> set[str]:
    found = set()
    for sh, _ in ft._iter_shapes(prs.slides[0].shapes):
        frames = []
        if getattr(sh, "has_table", False) and sh.has_table:
            frames = [c.text_frame for r in sh.table.rows for c in r.cells]
        elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            frames = [sh.text_frame]
        for tf in frames:
            found |= {m.group(1) for m in re.finditer(r"\{\{([^}]+)\}\}", tf.text)}
    return found


def _tables(slide):
    """(graphic frame, absolute box) of every table, also the ones inside groups."""
    return [(sh, box) for sh, box in ft._iter_shapes(slide.shapes) if getattr(sh, "has_table", False) and sh.has_table]


def _cells(gf, box):
    """yield (row, col, cell, absolute box, colspan) for every non-spanned cell, with the group scaling applied."""
    ax = box[2] / gf.width if gf.width else 1.0
    ay = box[3] / gf.height if gf.height else 1.0
    xs, ys = [box[0]], [box[1]]
    for c in gf.table.columns:
        xs.append(xs[-1] + c.width * ax)
    for r in gf.table.rows:
        ys.append(ys[-1] + r.height * ay)
    for ri, row in enumerate(gf.table.rows):
        for ci, cell in enumerate(row.cells):
            if cell.is_spanned:
                continue
            cs = cell.span_width if cell.is_merge_origin else 1
            rs = cell.span_height if cell.is_merge_origin else 1
            yield ri, ci, cell, (xs[ci], ys[ri], xs[ci + cs] - xs[ci], ys[ri + rs] - ys[ri]), cs


def _add_box(slide, key, box, size, bold=False, name=None):
    l, t, w, h = (int(v) for v in box)
    tb = slide.shapes.add_textbox(l, t, max(w, 1), max(h, 1))
    tb.name = name or f"{key}_box"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = "{{" + key + "}}"
    r = tf.paragraphs[0].runs[0]
    r.font.size, r.font.bold = Pt(size), bold
    return tb


def _is_bar(sh, box, W, H) -> bool:
    """the coloured product-name bar: a wide solid-filled shape in the top right"""
    if ft._is_picture(sh) or sh.shape_type == MSO_SHAPE_TYPE.GROUP or (getattr(sh, "has_table", False) and sh.has_table):
        return False
    if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
        return False
    if box[0] + box[2] / 2 < W / 2 or box[2] < W * 0.25 or box[1] > H * 0.3:
        return False
    try:
        return sh.fill.type == MSO_FILL.SOLID
    except Exception:
        return False


def _has_cell_picture_fill(cell) -> bool:
    tcPr = cell._tc.tcPr
    return tcPr is not None and tcPr.find(qn("a:blipFill")) is not None


def _clear_cell_picture_fill(cell) -> None:
    tcPr = cell._tc.tcPr
    if tcPr is not None:
        for el in tcPr.findall(qn("a:blipFill")):
            tcPr.remove(el)


def keep_only_slide(prs, index: int = 0) -> None:
    """The template is ONE slide. Drop every other slide (and the PowerPoint 'sections' that point at them, which would
    make PowerPoint ask to repair the file), then make the kept slide slide 1."""
    ids = list(prs.slides._sldIdLst)
    if not 0 <= index < len(ids):
        raise SystemExit(f"--slide {index + 1}: the file has only {len(ids)} slide(s)")
    for i, sld in enumerate(ids):
        if i != index:
            prs.part.drop_rel(sld.rId)
            prs.slides._sldIdLst.remove(sld)
    for ext in prs.part._element.xpath("./p:extLst/p:ext"):
        if ext.xpath(".//*[local-name()='sectionLst']"):
            ext.getparent().remove(ext)


def bake_layout_tables(prs, remove_from_layout: bool) -> int:
    """Many company templates keep the TABLES (HQ / Funding / logo rows / product table with their labels) on the slide LAYOUT and put
    the values on the slide as separate text placeholders and picture placeholders. The slide itself then has no table at all.
    Copy those tables onto the slide (same position, behind everything) so the rest of the script sees them like normal tables."""
    slide = prs.slides[0]
    if _tables(slide):
        return 0  # the slide has its own tables
    tree = slide.shapes._spTree
    next_id = max([int(i) for i in tree.xpath("//p:cNvPr/@id")] + [1]) + 1
    moved = 0
    for sh, box in list(ft._iter_shapes(slide.slide_layout.shapes)):
        if not (getattr(sh, "has_table", False) and sh.has_table):
            continue
        el = copy.deepcopy(sh._element)
        xf = el.find(qn("p:xfrm"))
        if xf is not None:  # the absolute position (a table inside a layout group would otherwise jump)
            off, ext = xf.find(qn("a:off")), xf.find(qn("a:ext"))
            off.set("x", str(box[0])); off.set("y", str(box[1])); ext.set("cx", str(box[2])); ext.set("cy", str(box[3]))
        el.xpath(".//p:cNvPr")[0].set("id", str(next_id))
        next_id += 1
        tree.insert(2, el)  # right after nvGrpSpPr / grpSpPr: behind every other shape
        if remove_from_layout:
            sh._element.getparent().remove(sh._element)
        moved += 1
    return moved


def _overlap(a, b) -> float:
    """share of box a (left, top, width, height) that lies inside box b"""
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(w, 0) * max(h, 0) / max(a[2] * a[3], 1)


def _sample_shapes(slide, box):
    """text boxes / text placeholders holding a sample value and pictures / picture placeholders holding a sample logo that lie on `box`"""
    out = []
    for sh, b in list(ft._iter_shapes(slide.shapes)):
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        has_text = getattr(sh, "has_text_frame", False) and sh.has_text_frame and ft._clean(sh.text_frame.text) and "{{" not in sh.text_frame.text
        if not (ft._is_picture(sh) or has_text):
            continue
        cx, cy = b[0] + b[2] / 2, b[1] + b[3] / 2
        if (box[0] <= cx <= box[0] + box[2] and box[1] <= cy <= box[1] + box[3]) or _overlap(b, box) >= 0.5:
            out.append((sh, b, bool(has_text)))
    return out


def _remove_sample_shapes(slide, box):
    """Delete the sample content lying on a table cell. Returns (number removed, (font size, alignment) of the removed text)."""
    style = (None, None)
    found = _sample_shapes(slide, box)
    for sh, _b, has_text in found:
        if has_text and style == (None, None):
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs if r.text.strip()]
            style = (next((r.font.size for r in runs if r.font.size), None), next((p.alignment for p in sh.text_frame.paragraphs if p.alignment is not None), None))
        sh._element.getparent().remove(sh._element)
    return len(found), style


def _union(boxes):
    l, t = min(b[0] for b in boxes), min(b[1] for b in boxes)
    return (l, t, max(b[0] + b[2] for b in boxes) - l, max(b[1] + b[3] for b in boxes) - t)


def _logo_boxes(slide, area, n=4):
    """The n logo slots of a row whose cells are ONE wide cell: the boxes of the sample logos lying on it (left to right) when there
    are exactly n, else the area split into n equal parts."""
    pics = sorted([b for sh, b, txt in _sample_shapes(slide, area) if not txt], key=lambda b: b[0])
    if len(pics) == n:
        return pics
    gap = area[2] * 0.02
    bw = (area[2] - gap * (n + 1)) / n
    return [(area[0] + gap + i * (bw + gap), area[1] + area[3] * 0.08, bw, area[3] * 0.84) for i in range(n)]


def _fit_one_line(tf, width, height=None, default=18.0, floor=6.0):
    """Shrink the font of a one-line token so it neither wraps nor is taller than its box (a 16-pt '{{employees}}' in a narrow cell would wrap)."""
    runs = [r for p in tf.paragraphs for r in p.runs]
    if not runs:
        return
    size = next((r.font.size.pt for r in runs if r.font.size), default)
    text = "".join(r.text for r in runs)
    avail = max(width - 2 * 91440, 1) / 12700  # points; default cell / box margin 0.1 inch each side
    fit = avail / (max(len(text), 1) * 0.6)
    if height:
        fit = min(fit, max(height - 2 * 18000, 1) / 12700 / 1.25)
    new = max(floor, min(size, fit))
    if new < size - 0.25 or not any(r.font.size for r in runs):
        for r in runs:
            r.font.size = Pt(int(new * 2) / 2)


# ------------------------------------------------------------------ step 1: tables (labels, values, logo rows) - for ANY labels
def _slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def _is_bold(cell) -> bool:
    runs = [r for p in cell.text_frame.paragraphs for r in p.runs if r.text.strip()]
    return bool(runs) and all(r.font.bold for r in runs)


def tokenize_tables(prs) -> tuple[list[str], list, list[str]]:
    """Every label cell -> a placeholder in the value cell(s) next to it. Works ROW BY ROW: a label (known alias, or a bold cell) opens a
    group and every cell after it, up to the next label of the SAME row, is its value / logo slot. (No global 'label column', so a value
    cell merged across the columns that hold labels in another row - e.g. the Revenue value - still works.)
    Known labels get the standard key; an unknown label (e.g. 'Founded') gets {{company.founded}} / {{product.founded}} (left / right half).
    A group whose slots hold sample logos (or are empty) becomes a logo row {{logo:<key>[0..3]}}."""
    slide, W = prs.slides[0], prs.slide_width
    notes, slot_boxes, custom = [], [], []
    tabs = _tables(slide)
    notes.append(f"tables found on the slide: {len(tabs)}" + ("" if tabs else "   <-- NONE: the HQ/Funding/logo/product tables are not real tables"))

    def process(g, section):
        slots, kind, key, text = g["slots"], g["kind"], g["key"], g["text"]
        if not slots or not key:
            return
        if kind == "new":  # a label the code does not know
            has_pic = any(ft._pictures_inside(slide, b) or _has_cell_picture_fill(c) for c, b in slots)
            if has_pic or (len(slots) >= 2 and all(not ft._clean(c.text_frame.text) for c, _ in slots)):
                kind, key = "logo", f"{section}.{key}"
            else:
                kind, key = "val", f"{section}.{key}"
            custom.append(("logo:" if kind == "logo" else "") + key)
        if kind == "logo" and len(slots) < 4:  # ONE wide cell with the logos lying on it as separate pictures
            area = _union([b for _, b in slots])
            boxes = _logo_boxes(slide, area)
            _remove_sample_shapes(slide, area)
            for c, _b in slots:
                ft._set_text_keep_format(c.text_frame, "")
                _clear_cell_picture_fill(c)
            for i, b in enumerate(boxes):
                tb = _add_box(slide, "logo:" + f"{key}[{i}]", b, 7, name=f"logo_slot_{key}_{i}")
                tb.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                _MAP["shapes"][tb.name] = "logo:" + f"{_sec(key)}[{i}]"
            slot_boxes.extend(boxes)
            notes.append(f"logo row  {text!r:30} -> {key} (1 wide cell -> 4 slots from the sample logos)")
        elif kind == "logo":
            for i, (c, b) in enumerate(slots):
                _remove_sample_shapes(slide, b)  # sample logo (picture or picture placeholder) lying on this cell
                _clear_cell_picture_fill(c)  # logo used as the cell background instead of a picture
                ft._set_text_keep_format(c.text_frame, "{{logo:" + f"{key}[{i}]" + "}}")
                for par in c.text_frame.paragraphs:  # small placeholder text, so an empty logo cell never makes the table grow
                    for run in par.runs:
                        run.font.size = Pt(7)
            slot_boxes.extend(b for _, b in slots)
            _MAP["logo_rows"][text] = _sec(key)
            notes.append(f"logo row  {text!r:30} -> {key} ({len(slots)} slots)")
        else:
            style = (None, None)
            for _c, _b in slots:  # sample value lying on the cell as a text box / text placeholder
                _n, st = _remove_sample_shapes(slide, _b)
                style = st if style == (None, None) else style
            ft._set_text_keep_format(slots[0][0].text_frame, "{{" + key + "}}")
            for par in slots[0][0].text_frame.paragraphs:  # keep the look the sample value had
                if style[1] is not None:
                    par.alignment = style[1]
                for run in par.runs:
                    if style[0] is not None:
                        run.font.size = style[0]
            slot_boxes.append(slots[0][1])
            _MAP["labels"][text] = _sec(key)
            notes.append(f"label     {text!r:30} -> {key}")

    for gf, box in tabs:
        section = "company" if box[0] + box[2] / 2 < W / 2 else "product"
        rows: dict[int, list] = {}
        for ri, ci, cell, cb, _cs in _cells(gf, box):
            rows.setdefault(ri, []).append((ci, cell, cb))
        for ri in sorted(rows):
            groups, cur = [], None
            for ci, cell, cb in sorted(rows[ri], key=lambda x: x[0]):
                text = ft._clean(cell.text_frame.text)
                if "{{" in text:  # already a token
                    cur = None
                    continue
                kind = key = None
                if text:
                    if (k := ft._match_alias(text, ft.LOGO_ALIASES)):
                        kind, key = "logo", k
                    elif (k := ft._match_alias(text, ft.ALIASES)):
                        kind, key = "val", k
                    elif _is_bold(cell) and len(text) <= 40 and _slug(text) and (cur is None or cur["slots"]):
                        kind, key = "new", _slug(text)
                if kind:
                    cur = {"kind": kind, "key": key, "text": text, "slots": []}
                    groups.append(cur)
                elif cur is not None:
                    cur["slots"].append((cell, cb))
            for g in groups:
                process(g, section)
    return notes, slot_boxes, custom


# ------------------------------------------------------------------ step 2: company logo picture
def tokenize_logo(prs, slot_boxes) -> tuple[list[str], tuple]:
    slide, W, H = prs.slides[0], prs.slide_width, prs.slide_height
    sh, box = ft.find_company_logo(slide, W, H, slot_boxes)
    if sh is not None:
        note = f"company logo: picture {sh.name!r} (biggest picture in the top-left) -> {{{{logo:company_logo}}}}"
        sh._element.getparent().remove(sh._element)
    else:
        box = (int(W * 0.034), int(H * 0.06), int(W * 0.165), int(H * 0.233))
        note = "company logo: no picture found, placeholder put in the top-left corner"
    tb = slide.shapes.add_textbox(*(int(v) for v in box))
    tb.name = "company_logo_slot"
    tb.text_frame.word_wrap = True
    tb.text_frame.text = "{{logo:company_logo}}"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
    return [note], tuple(int(v) for v in box)


def _logo_tops(slide, W) -> list[int]:
    """tops of the logo areas on the left half: tables holding {{logo:..}} cells and the {{logo:..}} slot boxes (not the company logo)"""
    tops = []
    for gf, b in _tables(slide):
        if b[0] + b[2] / 2 < W / 2 and "{{logo:" in " ".join(c.text_frame.text for r in gf.table.rows for c in r.cells):
            tops.append(b[1])
    for sh, b in ft._iter_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and not (getattr(sh, "has_table", False) and sh.has_table):
            t = sh.text_frame.text
            if "{{logo:" in t and "company_logo" not in t and b[0] + b[2] / 2 < W / 2:
                tops.append(b[1])
    return tops


def _right_top(right_tables, slot_boxes, W, H) -> int:
    """where the product DETAILS start on the right: the first row that holds a value. A product table often starts with the coloured
    name bar and the description as its first (merged) rows, so the table top is too high."""
    def inside(b, t):  # the value cell belongs to table t: centre inside it AND it does not start left of the table (a wide left cell does not count)
        return t[0] - W * 0.01 <= b[0] and t[0] <= b[0] + b[2] / 2 <= t[0] + t[2] and t[1] <= b[1] + b[3] / 2 <= t[1] + t[3]

    vals = [b[1] for b in slot_boxes if any(inside(b, t) for t in right_tables)]  # value cells of the tables on the right
    if vals:
        return int(min(vals))
    return int(min((b[1] for b in right_tables), default=H * 0.43))


# ------------------------------------------------------------------ step 3: the text of the slide, found by position
def tokenize_texts(prs, lb, slot_boxes=()) -> list[str]:
    slide, W, H = prs.slides[0], prs.slide_width, prs.slide_height
    notes, texts = [], []
    for sh, box in ft._iter_shapes(slide.shapes):
        if ft._is_picture(sh) or sh.shape_type == MSO_SHAPE_TYPE.GROUP or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
            continue
        text = ft._clean(sh.text_frame.text)
        cy = box[1] + box[3] / 2
        if not text or "{{" in text or cy > H * 0.9:  # empty, already a token, or the footer line
            continue
        sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
        texts.append({"sh": sh, "text": text, "size": max(sizes) if sizes else 0, "box": box, "cx": box[0] + box[2] / 2, "cy": cy})

    tabs = [(b, " ".join(c.text_frame.text for r in g.table.rows for c in r.cells)) for g, b in _tables(slide)]
    left = [b for b, _ in tabs if b[0] + b[2] / 2 < W / 2]
    right = [b for b, _ in tabs if b[0] + b[2] / 2 >= W / 2]
    info = [b for b, t in tabs if b[0] + b[2] / 2 < W / 2 and re.search(r"\{\{(hq|employees|funding|revenue)\}\}", t)]
    logos = _logo_tops(slide, W)
    info_top = min((b[1] for b in info), default=lb[1] + lb[3])
    info_bot = max((b[1] + b[3] for b in info), default=info_top)
    logos_top = min(logos, default=int(H * 0.62))
    r_top = _right_top(right, slot_boxes, W, H)
    used: set[int] = set()

    def put(key, t, why):
        ft._set_text_keep_format(t["sh"].text_frame, "{{" + key + "}}")
        used.add(id(t["sh"]))
        notes.append(f"{key:20} <- shape {t['sh'].name!r} ({why}); old text was {t['text'][:30]!r}")

    top_left = [t for t in texts if t["cx"] < W / 2 and t["cy"] < info_top]
    urls = [t for t in texts if t["cx"] < W / 2 and t["cy"] < logos_top and ft.URL_TEXT_RE.search(t["text"]) and len(t["text"]) < 80]
    if urls:
        put("website", min(urls, key=lambda t: t["box"][1]), "text that looks like a URL")
    names = [t for t in top_left if id(t["sh"]) not in used and len(t["text"]) <= 60]
    if names:
        put("company_name", max(names, key=lambda t: (t["size"], t["box"][3])), "biggest short text next to the logo")
    descs = [t for t in texts if t["cx"] < W / 2 and info_top <= t["cy"] < logos_top and len(t["text"]) >= 15 and id(t["sh"]) not in used]
    if descs:
        put("company_description", max(descs, key=lambda t: len(t["text"])), "longest text on the left")

    top_right = [t for t in texts if t["cx"] >= W / 2 and t["cy"] < r_top]
    bars = [t for t in top_right if _is_bar(t["sh"], t["box"], W, H)]
    if bars:
        put("product_name", max(bars, key=lambda t: t["box"][2]), "text in the coloured bar")
    else:
        short = [t for t in top_right if len(t["text"]) <= 60]
        if short:
            put("product_name", max(short, key=lambda t: (t["size"], -len(t["text"]))), "biggest short text on the right")
    descs = [t for t in top_right if id(t["sh"]) not in used and len(t["text"]) >= 15]
    if descs:
        put("product_description", max(descs, key=lambda t: len(t["text"])), "longest text on the right")
    return notes


# ------------------------------------------------------------------ step 4: whatever is still missing is added at the standard place
def add_missing_text_tokens(prs, lb, slot_boxes=()) -> list[str]:
    slide, W, H = prs.slides[0], prs.slide_width, prs.slide_height
    need = [k for k in TEXT_KEYS if k not in tokens_in(prs)]
    if not need:
        return []
    notes = []
    tabs = [(b, " ".join(c.text_frame.text for r in g.table.rows for c in r.cells)) for g, b in _tables(slide)]
    left = [b for b, _ in tabs if b[0] + b[2] / 2 < W / 2]
    right = [b for b, _ in tabs if b[0] + b[2] / 2 >= W / 2]
    info = [b for b, t in tabs if b[0] + b[2] / 2 < W / 2 and re.search(r"\{\{(hq|employees|funding|revenue)\}\}", t)]
    logos = [(0, t, 0, 0) for t in _logo_tops(slide, W)]
    x0 = min((b[0] for b in left), default=int(W * 0.034))
    x1 = max((b[0] + b[2] for b in left), default=int(W * 0.49))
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

    rx0 = min((b[0] for b in right), default=int(W * 0.51))
    rx1 = max((b[0] + b[2] for b in right), default=int(W * 0.96))
    r_top = _right_top(right, slot_boxes, W, H)
    sh, box = None, None
    for s_, b_ in ft._iter_shapes(slide.shapes):
        if getattr(s_, "has_text_frame", False) and s_.has_text_frame and "{{product_name}}" in s_.text_frame.text:
            sh, box = s_, b_
    if "product_name" in need:
        bars = [(b_[2], s_, b_) for s_, b_ in ft._iter_shapes(slide.shapes) if _is_bar(s_, b_, W, H) and "{{" not in s_.text_frame.text]
        if bars:
            _w, sh, box = max(bars, key=lambda b: b[0])
            tf = sh.text_frame
            tf.text = "{{product_name}}"
            r, p = tf.paragraphs[0].runs[0], tf.paragraphs[0]
            r.font.size, r.font.bold = Pt(24), True
            r.font.color.rgb = RGBColor(255, 255, 255)
            p.alignment = PP_ALIGN.CENTER
            notes.append(f"product_name: written into the coloured bar {sh.name!r}")
        else:
            box = (rx0, lb[1], rx1 - rx0, int(H * 0.08))
            _add_box(slide, "product_name", box, 24, True)
            notes.append("product_name: no coloured bar found, text box placed at the top right")
    bar_bottom = box[1] + box[3] if box else lb[1] + int(H * 0.08)
    if "product_description" in need:
        top = bar_bottom + int(H * 0.01)
        _add_box(slide, "product_description", (rx0, top, rx1 - rx0, max(r_top - top - int(H * 0.01), int(H * 0.1))), 12)
        notes.append("product_description: no text found, placed under the product name")
    return notes


def _collect_shape_map(prs) -> None:
    """Text shapes that are exactly one {{token}} (name, website, descriptions, product name, company logo): the map names them, so every
    shape needs its own name."""
    slide, seen = prs.slides[0], set()
    for sh, _b in ft._iter_shapes(slide.shapes):
        if not (getattr(sh, "has_text_frame", False) and sh.has_text_frame) or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        m = re.fullmatch(r"\s*\{\{\s*(logo:)?\s*(\w+)\s*\}\}\s*", sh.text_frame.text)
        if not m:
            continue
        base = m.group(2)
        if m.group(1):
            key = "logo:company.company_logo" if base == "company_logo" else None
        else:
            key = TO_SECTION_KEYS.get(base)
        if not key:
            continue
        name = sh.name or base
        n = 1
        while name in seen:
            n += 1
            name = f"{sh.name or base}_{n}"
        sh.name = name
        seen.add(name)
        _MAP["shapes"][name] = key


# ------------------------------------------------------------------ pipeline-ready copy (section keys)
_TOKEN_RE = re.compile(r"\{\{\s*(logo:)?\s*([^{}]+?)\s*\}\}")


def _section_token(m: re.Match) -> str:
    """{{hq}} -> {{company.headquarters}}, {{logo:gtm_partners[0]}} -> {{logo:company.gtm_partners[0]}}; custom / already dotted keys stay."""
    logo, key = m.group(1) or "", m.group(2)
    base, idx = re.match(r"([^\[]*)(.*)", key).groups()
    if "." in base:
        return m.group(0)
    full = "company.company_logo" if base == "company_logo" else TO_SECTION_KEYS.get(base)
    return m.group(0) if full is None else "{{" + logo + full + idx + "}}"


def to_pipeline_tokens(src: str | Path, dst: str | Path) -> Path:
    """Copy of a token template whose placeholders use the keys of the sectioned schema ({{company.headquarters}} ...),
    so run_onepager needs no template map at all."""
    prs = Presentation(str(src))
    unwrap_alternate_content(prs)
    for sh, _ in ft._iter_shapes(prs.slides[0].shapes):
        frames = []
        if getattr(sh, "has_table", False) and sh.has_table:
            frames = [c.text_frame for r in sh.table.rows for c in r.cells]
        elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            frames = [sh.text_frame]
        for tf in frames:
            for p in tf.paragraphs:
                for r in p.runs:
                    if "{{" in r.text:
                        r.text = _TOKEN_RE.sub(_section_token, r.text)
    Path(dst).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(dst))
    return Path(dst)


# ------------------------------------------------------------------ coloured table cells (e.g. the blue product-name bar)
def _theme_rgb(prs, name: str):
    """RGB of a theme colour name ('accent1', 'dk1' ...) from the presentation theme, or None"""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        theme = prs.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree_fromstring(theme.blob)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        el = root.find(f".//a:clrScheme/a:{name}", ns)
        c = el[0]
        return c.get("val") if c.tag.endswith("srgbClr") else c.get("lastClr")
    except Exception:
        return None


def etree_fromstring(blob):
    from lxml import etree
    return etree.fromstring(blob)


_THEME_NAMES = {"ACCENT_1": "accent1", "ACCENT_2": "accent2", "ACCENT_3": "accent3", "ACCENT_4": "accent4", "ACCENT_5": "accent5",
                "ACCENT_6": "accent6", "DARK_1": "dk1", "DARK_2": "dk2", "LIGHT_1": "lt1", "LIGHT_2": "lt2", "TEXT_1": "dk1",
                "TEXT_2": "dk2", "BACKGROUND_1": "lt1", "BACKGROUND_2": "lt2"}


def _cell_fill_rgb(prs, cell):
    """solid fill colour of a table cell as 'RRGGBB' (theme colours are resolved), or None when the cell has no explicit solid fill"""
    try:
        if cell.fill.type != MSO_FILL.SOLID:
            return None
        fc = cell.fill.fore_color
        try:
            return str(fc.rgb)
        except Exception:
            base = _theme_rgb(prs, _THEME_NAMES.get(getattr(fc.theme_color, "name", ""), "accent1"))
            if not base:
                return None
            r, g, b = (int(base[i:i + 2], 16) for i in (0, 2, 4))
            br = fc.brightness or 0
            f = (lambda c: int(c + (255 - c) * br)) if br > 0 else (lambda c: int(c * (1 + br)))
            return "%02X%02X%02X" % (f(r), f(g), f(b))
    except Exception:
        return None


def copy_cell_fill_to_shapes(prs) -> list[str]:
    """A text shape lying on a coloured table cell (the blue product-name bar) gets the cell's colour and the cell's size itself. It looks the
    same in PowerPoint, but any viewer that draws shape fills but not cell fills (the app's quick draft preview) now shows the colour too."""
    slide, notes = prs.slides[0], []
    cells = [(cb, rgb) for gf, box in _tables(slide) for _ri, _ci, cell, cb, _cs in _cells(gf, box) if (rgb := _cell_fill_rgb(prs, cell))]
    if not cells:
        return notes
    for sh, b in ft._iter_shapes(slide.shapes):
        if not (getattr(sh, "has_text_frame", False) and sh.has_text_frame) or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        if "{{" not in sh.text_frame.text or "logo:" in sh.text_frame.text or sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            continue
        try:
            if sh.fill.type == MSO_FILL.SOLID:
                continue
        except Exception:
            continue
        for cb, rgb in cells:
            if _overlap(b, cb) >= 0.6 and b[2] * b[3] >= 0.5 * cb[2] * cb[3]:
                sh.left, sh.top, sh.width, sh.height = (int(v) for v in cb)
                sh.fill.solid()
                sh.fill.fore_color.rgb = RGBColor.from_string(rgb)
                notes.append(f"{sh.name!r}: filled with the colour of the table cell under it (#{rgb})")
                break
    return notes


# ------------------------------------------------------------------ footer / header graphics that live on the layout or the master
def bake_layout_graphics(prs) -> list[str]:
    """Footer texts ('intel', 'AI ISV Partnerships', 'Intel Confidential', page number), header logos and lines are often NOT on the slide but on its
    layout / master. PowerPoint draws them, but any tool that only reads the slide (the app's quick draft preview) does not. Copy these plain
    shapes onto the slide (same place, behind everything, renamed layout_* / master_*) and switch off 'show background graphics' on the slide
    so nothing is drawn twice. Placeholders (they only exist where the slide has them) are not touched."""
    slide = prs.slides[0]
    layout = slide.slide_layout
    master = layout.slide_master
    if slide._element.get("showMasterSp") == "0":
        return []  # the slide already hides them
    sources = []
    if layout._element.get("showMasterSp") != "0":
        sources.append(("master", master))
    sources.append(("layout", layout))
    tree = slide.shapes._spTree
    next_id = max([int(i) for i in tree.xpath("//p:cNvPr/@id")] + [1]) + 1
    taken, notes, insert_at = {sh.name for sh in slide.shapes}, [], 2
    for where, part_owner in sources:
        for el in list(part_owner.shapes._spTree):
            if el.tag not in _SHAPE_TAGS or el.tag == qn("p:graphicFrame"):
                continue
            if el.xpath(".//p:nvPr/p:ph"):
                continue  # a placeholder
            new = copy.deepcopy(el)
            for ns_el in new.iter():  # pictures / links: the slide needs its own relationships to the same image parts
                for att, rid in list(ns_el.attrib.items()):
                    if att.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}") and rid in part_owner.part.rels:
                        rel = part_owner.part.rels[rid]
                        new_rid = (slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True) if rel.is_external
                                   else slide.part.relate_to(rel.target_part, rel.reltype))
                        ns_el.set(att, new_rid)
            for c in new.xpath(".//p:cNvPr"):  # unique ids and names (the map finds shapes by name)
                c.set("id", str(next_id))
                next_id += 1
                nm = f"{where}_{c.get('name') or 'shape'}"
                k = 1
                while nm in taken:
                    k += 1
                    nm = f"{where}_{c.get('name') or 'shape'}_{k}"
                taken.add(nm)
                c.set("name", nm)
            tree.insert(insert_at, new)
            insert_at += 1
            notes.append(new.xpath(".//p:cNvPr/@name")[0])
    if notes:
        slide._element.set("showMasterSp", "0")
        return [f"layout / master graphics copied onto the slide: {len(notes)} ({', '.join(notes[:6])}{' ...' if len(notes) > 6 else ''})"]
    return []


# ------------------------------------------------------------------ step 5: clean-up
def _token_regions(slide):
    """boxes of everything that now holds a {{token}}: table cells and text boxes"""
    out = []
    for gf, box in _tables(slide):
        for _ri, _ci, cell, cb, _cs in _cells(gf, box):
            if "{{" in cell.text_frame.text:
                out.append(cb)
    for sh, b in ft._iter_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and not (getattr(sh, "has_table", False) and sh.has_table) and "{{" in sh.text_frame.text:
            out.append(b)
    return out


def remove_leftover_samples(prs) -> list[str]:
    """Any sample text / picture that still lies on top of a placeholder is a leftover of the sample (it would print over the token)."""
    slide, notes = prs.slides[0], []
    regions = _token_regions(slide)
    for sh, b in list(ft._iter_shapes(slide.shapes)):
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        has_text = getattr(sh, "has_text_frame", False) and sh.has_text_frame and ft._clean(sh.text_frame.text)
        if "{{" in (sh.text_frame.text if getattr(sh, "has_text_frame", False) and sh.has_text_frame else ""):
            continue
        if not (ft._is_picture(sh) or has_text):
            continue
        if any(_overlap(b, r) >= 0.4 for r in regions):
            what = ft._clean(sh.text_frame.text)[:25] if has_text else "picture"
            notes.append(f"removed leftover sample {sh.name!r} ({what!r}) lying on a placeholder")
            sh._element.getparent().remove(sh._element)
    return notes


_MULTILINE = ("company_description", "product_description", "additional_ai_stack", "vertical_market", "models")


def _no_bullet(tf) -> None:
    """a text placeholder may inherit a bullet / indent from the layout: a placeholder token must look like the plain sample value"""
    from lxml import etree
    for p in tf.paragraphs:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", "0")
        pPr.set("indent", "0")
        for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip"):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
        etree.SubElement(pPr, qn("a:buNone"))
        # schema order: buNone must come before tabLst/defRPr/extLst
        for tag in ("a:tabLst", "a:defRPr", "a:extLst"):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
                pPr.append(el)


def _default_size(tf, size: float) -> None:
    runs = [r for p in tf.paragraphs for r in p.runs]
    if runs and not any(r.font.size for r in runs):
        for r in runs:
            r.font.size = Pt(size)


def fit_tokens(prs) -> int:
    """Make every placeholder look like the sample value it replaced: a font size when the sample inherited one, one line for short
    tokens (a 16-pt '{{employees}}' in a narrow cell would wrap), no inherited bullet, vertically centred."""
    slide, n = prs.slides[0], 0
    for gf, box in _tables(slide):
        for _ri, _ci, cell, cb, _cs in _cells(gf, box):
            t = cell.text_frame.text
            if "{{" not in t:
                continue
            _default_size(cell.text_frame, 10)
            if not any(k in t for k in _MULTILINE):
                _fit_one_line(cell.text_frame, cb[2], cb[3], default=10.0, floor=5.0 if "logo:" in t else 6.0)
            if cell.vertical_anchor is None:
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            n += 1
    for sh, b in ft._iter_shapes(slide.shapes):
        if not (getattr(sh, "has_text_frame", False) and sh.has_text_frame) or (getattr(sh, "has_table", False) and sh.has_table):
            continue
        t = sh.text_frame.text
        if "{{" not in t:
            continue
        tf = sh.text_frame
        if sh.is_placeholder:
            _no_bullet(tf)
        _default_size(tf, 12)
        if not any(k in t for k in _MULTILINE):
            _fit_one_line(tf, b[2], None, default=12.0, floor=5.0 if "logo:" in t else 6.0)
        if tf.vertical_anchor is None:
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        n += 1
    return n


# ------------------------------------------------------------------ main
def make_template(design: str | Path, out: str | Path | None = None, slide: int = 1, all_slides: bool = False) -> tuple[Path, list[str]]:
    design = Path(design)
    out = Path(out) if out else ROOT / "templates" / f"{design.stem}_template.pptx"
    prs = Presentation(str(design))
    _MAP.update({"labels": {}, "logo_rows": {}, "shapes": {}})
    n_slides = len(prs.slides)
    if not all_slides:
        keep_only_slide(prs, slide - 1)  # the template is one slide (the one-pager)
    wrapped = unwrap_alternate_content(prs)  # tables / pictures hidden inside mc:AlternateContent become visible
    baked = bake_layout_tables(prs, remove_from_layout=not all_slides)  # tables that live on the slide layout
    report = [f"input has {n_slides} slide(s); template keeps " + ("all of them" if all_slides else f"only slide {slide}"),
              f"hidden shape wrappers (mc:AlternateContent) opened: {wrapped}",
              f"tables found on the slide LAYOUT and moved onto the slide: {baked}"]
    r, slot_boxes, custom = tokenize_tables(prs)
    report += r
    n, lb = tokenize_logo(prs, slot_boxes)
    report += n + tokenize_texts(prs, lb, slot_boxes) + add_missing_text_tokens(prs, lb, slot_boxes)
    report += remove_leftover_samples(prs)
    report += copy_cell_fill_to_shapes(prs)
    report.append(f"token text fitted to its box: {fit_tokens(prs)} placeholders")
    if not all_slides:  # other slides would still need the layout graphics
        report += bake_layout_graphics(prs)
    _collect_shape_map(prs)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    map_path = out.with_suffix(".map.json")  # the pipeline reads <template>.map.json: it then needs no guessing of its own
    json.dump(_MAP, open(map_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    report.append(f"map written -> {map_path}  ({len(_MAP['labels'])} labels, {len(_MAP['logo_rows'])} logo rows, {len(_MAP['shapes'])} shapes)")

    have = tokens_in(prs)
    wanted = (set(TO_SECTION_KEYS) - set(ROWS)) | {"logo:company_logo"} | {f"logo:{r}[{i}]" for r in ROWS for i in range(4)}
    missing = sorted(wanted - have)
    if custom:
        report.append("\nCUSTOM placeholders (labels the code did not know; add these fields to schemas/field_definitions.py so they get filled): " + ", ".join(custom))
    left = []  # text that stays as it is: headings, footer ... (check that no real data is left in this list)
    for sh, _b in ft._iter_shapes(prs.slides[0].shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and not (getattr(sh, "has_table", False) and sh.has_table):
            t = ft._clean(sh.text_frame.text)
            if t and "{{" not in t and sh.shape_type != MSO_SHAPE_TYPE.GROUP:
                left.append(t[:30])
    if left:
        report.append("kept as fixed text (must be headings / footer only): " + "; ".join(repr(x) for x in left))
    report += [f"\nsaved -> {out}", f"placeholders written: {len(have)}",
               "MISSING standard placeholders (add by hand in PowerPoint, e.g. type {{website}} into a text box): " + (", ".join(missing) if missing else "none")]
    return out, report


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Turn a filled one-pager into a token template.")
    ap.add_argument("design", help="the filled one-pager .pptx, e.g. tests/assets/assessli.pptx")
    ap.add_argument("out", nargs="?", help="template to write (default templates/<name>_template.pptx)")
    ap.add_argument("--slide", type=int, default=1, help="which slide of the file is the one-pager (default 1)")
    ap.add_argument("--all-slides", action="store_true", help="keep every slide of the file (default: only the one-pager slide)")
    a = ap.parse_args()
    _, rep = make_template(a.design, a.out, slide=a.slide, all_slides=a.all_slides)
    print("\n".join(rep))
