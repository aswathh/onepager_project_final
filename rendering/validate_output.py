"""
validate_output.py - is the final one-pager (.pptx) correct?

    uv run python -m rendering.validate_output --pptx output/onepagers/acme/acme.pptx \
        --schema output/onepagers/acme/acme_with_logos.json [--map templates/admin_template.map.json]

Loops over every mapped field, every logo slot and every picture on the slide and prints PASS / WARN / FAIL for each.
Exit code 1 when anything FAILS. The schema is the *_with_logos.json that run_onepager.py writes next to the .pptx.
"""
from __future__ import annotations

import argparse
import io
import json
import math
import re
import sys
from dataclasses import dataclass
from itertools import combinations
from pathlib import Path

from PIL import Image
from pptx import Presentation

from rendering import fill_template as ft


@dataclass
class Check:
    group: str
    name: str
    status: str  # PASS | WARN | FAIL
    detail: str = ""


def _n(text) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(text).lower())


def _center_in(box, outer) -> bool:
    cx, cy = box[0] + box[2] / 2, box[1] + box[3] / 2
    return outer[0] <= cx <= outer[0] + outer[2] and outer[1] <= cy <= outer[1] + outer[3]


def _pictures(slide):
    return [(sh, box) for sh, box in ft._iter_shapes(slide.shapes) if ft._is_picture(sh)]


def _expected(schema, key) -> str:
    return re.sub(r"\s*\n\s*", " ", ft.as_text(ft.get_path(schema, key)))


def _picture_problems(sh, box, slot=None) -> list[str]:
    """Stretched? Outside its cell? Outside the slide?"""
    problems = []
    try:
        iw, ih = Image.open(io.BytesIO(sh.image.blob)).size
        cl, cr, ct, cb = (getattr(sh, a, 0) or 0 for a in ("crop_left", "crop_right", "crop_top", "crop_bottom"))
        ratio_img = (iw * (1 - cl - cr)) / (ih * (1 - ct - cb))
        if abs((box[2] / box[3]) / ratio_img - 1) > 0.04:
            problems.append("picture is stretched (aspect ratio differs from the image)")
    except Exception:
        pass
    if slot:
        tol_w, tol_h = slot[2] * 0.03, slot[3] * 0.03
        if box[0] < slot[0] - tol_w or box[1] < slot[1] - tol_h or box[0] + box[2] > slot[0] + slot[2] + tol_w or box[1] + box[3] > slot[1] + slot[3] + tol_h:
            problems.append("picture sticks out of its cell")
    return problems


def _overflows(text: str, w_emu: float, h_emu: float, size_pt: float) -> bool:
    chars_per_line = max(int(max(w_emu / 12700 - 14, 10) / (size_pt * 0.5)), 1)
    lines = sum(max(math.ceil(len(p) / chars_per_line), 1) for p in text.split("\n"))
    return lines * size_pt * 1.2 > max(h_emu / 12700 - 8, 10) * 1.15


def _font_pt(tf) -> float:
    sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size]
    return max(sizes) if sizes else 12.0


def validate_onepager(pptx_path, schema: dict, mapping: dict | None = None) -> list[Check]:
    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    mapping = mapping or {}
    checks: list[Check] = []
    add = lambda group, name, status, detail="": checks.append(Check(group, name, status, detail))
    pics = _pictures(slide)

    # 1. nothing left over from the template ------------------------------------------------------------
    texts = []
    for sh, box in ft._iter_shapes(slide.shapes):
        if getattr(sh, "has_table", False) and sh.has_table:
            texts += [c.text for r in sh.table.rows for c in r.cells]
        elif sh.has_text_frame:
            texts.append(sh.text_frame.text)
    left = [t for t in texts if "{{" in t]
    add("template", "no {{tokens}} left on the slide", "FAIL" if left else "PASS", "; ".join(left)[:120])

    def compare(group, name, expected, shown):
        if _n(shown) == _n(expected):
            add(group, name, "PASS", shown[:70])
        elif _n(shown) in ("na", "") and expected:
            add(group, name, "WARN", f"slide shows {shown!r}; the schema has {expected[:50]!r}")
        elif _n(shown) == "na":
            add(group, name, "WARN", "no value: the slide shows N/A")
        else:
            add(group, name, "FAIL", f"schema has {expected[:50]!r} but the slide shows {shown[:50]!r}")

    # 2. every labelled field (table cell right of its label) ----------------------------------------------
    for label, key in mapping.get("labels", {}).items():
        loc = ft._find_label(slide, label)
        if not loc:
            add("field", label, "FAIL", "label not found on the slide")
            continue
        gf, ri, ci, cs = loc
        if ci + cs >= len(gf.table.columns):
            add("field", label, "FAIL", "no value cell next to the label")
            continue
        compare("field", label, _expected(schema, key), gf.table.cell(ri, ci + cs).text_frame.text)

    # 3. every mapped text shape (name, website, overview, product name, description) ----------------------
    for ref, key in mapping.get("shapes", {}).items():
        if key.startswith("logo:"):
            continue
        sh, box = ft._find_shape(slide, ref)
        if sh is None or not sh.has_text_frame:
            add("field", key, "FAIL", f"shape {ref!r} not found on the slide")
            continue
        compare("field", key, _expected(schema, key), sh.text_frame.text)

    # 4. every logo slot of the three rows -------------------------------------------------------------------
    slot_boxes = []
    for label, key in mapping.get("logo_rows", {}).items():
        loc = ft._find_label(slide, label)
        if not loc:
            add("logo", label, "FAIL", "row label not found on the slide")
            continue
        gf, ri, ci, cs = loc
        slots = [(c, b) for r_, c_, c, b, _ in ft._cells(gf) if r_ == ri and c_ >= ci + cs]
        slot_boxes += [b for _, b in slots]
        entries = ft.get_path(schema, key)
        entries = entries if isinstance(entries, list) else []
        if len(entries) > len(slots):
            add("logo", f"{label}: extra names", "WARN", f"{len(entries)} names but only {len(slots)} slots; the rest are dropped")
        for i, (cell, box) in enumerate(slots):
            name = f"{label} #{i + 1}"
            inside = [(sh, b) for sh, b in pics if _center_in(b, box)]
            entry = entries[i] if i < len(entries) else None
            shown = cell.text_frame.text.strip()
            if entry is None:
                add("logo", name, "PASS" if not inside and not shown else "FAIL", "empty slot" if not inside and not shown else "slot should be empty")
            elif entry.get("logo_path") and len(inside) == 1:
                problems = _picture_problems(inside[0][0], inside[0][1], box)
                add("logo", name, "FAIL" if problems else "PASS", "; ".join(problems) or entry.get("name", ""))
            elif entry.get("logo_path") and not inside:
                add("logo", name, "WARN", f"logo expected for {entry.get('name')!r} but the slide shows {shown!r} (logo file missing?)")
            elif not entry.get("logo_path") and not inside and _n(shown) == _n(entry.get("name", "")):
                add("logo", name, "WARN", f"no logo found, the name {shown!r} is shown instead")
            else:
                add("logo", name, "FAIL", f"{len(inside)} pictures in the cell, text {shown!r}")

    # 5. company logo: top-left, not stretched ---------------------------------------------------------------
    key = ft._company_logo_key(mapping, schema)
    W, H = prs.slide_width, prs.slide_height
    outside_rows = [(sh, b) for sh, b in pics if not any(_center_in(b, s) for s in slot_boxes)]
    top_left = [(sh, b) for sh, b in outside_rows if b[0] + b[2] / 2 < W * 0.5 and b[1] + b[3] / 2 < H * 0.45]
    if key:
        entry = ft.get_path(schema, key[5:]) or {}
        if entry.get("logo_path"):
            if top_left:
                sh, b = max(top_left, key=lambda p: p[1][2] * p[1][3])
                problems = _picture_problems(sh, b)
                add("logo", "company logo (top-left)", "FAIL" if problems else "PASS", "; ".join(problems) or "placed in the top-left")
            else:
                add("logo", "company logo (top-left)", "FAIL", "no picture in the top-left of the slide")
        else:
            shown = any(_n(entry.get("name", "x")) in _n(t) for t in texts)
            add("logo", "company logo (top-left)", "WARN" if shown else "FAIL", "no logo found, the company name is shown" if shown else "no logo and no name")

    # 6. pictures: overlaps, outside the slide, leftovers ----------------------------------------------------
    bad = []
    for (s1, b1), (s2, b2) in combinations(pics, 2):
        ox, oy = min(b1[0] + b1[2], b2[0] + b2[2]) - max(b1[0], b2[0]), min(b1[1] + b1[3], b2[1] + b2[3]) - max(b1[1], b2[1])
        if ox > 0 and oy > 0 and ox * oy > 0.15 * min(b1[2] * b1[3], b2[2] * b2[3]):
            bad.append(f"{s1.name} / {s2.name}")
    add("pictures", "no overlapping pictures", "FAIL" if bad else "PASS", ", ".join(bad))
    out = [s.name for s, b in pics if b[0] < 0 or b[1] < 0 or b[0] + b[2] > W or b[1] + b[3] > H]
    add("pictures", "all pictures inside the slide", "FAIL" if out else "PASS", ", ".join(out))
    logo_shape = max(top_left, key=lambda p: p[1][2] * p[1][3])[0] if (key and top_left) else None
    extra = [s.name for s, b in outside_rows if s is not logo_shape]
    if extra:
        add("pictures", "pictures outside the logo slots", "WARN", f"{', '.join(extra)} (fine for decorative images; otherwise an old sample logo is left over)")

    # 7. text that probably does not fit its box ---------------------------------------------------------------
    crowded = []
    for sh, box in ft._iter_shapes(slide.shapes):
        if getattr(sh, "has_table", False) and sh.has_table:
            for r_, c_, cell, cbox, _ in ft._cells(sh):
                if len(cell.text_frame.text.strip()) > 20 and _overflows(cell.text_frame.text, cbox[2], cbox[3], _font_pt(cell.text_frame)):
                    crowded.append(cell.text_frame.text.strip()[:25])
        elif sh.has_text_frame and len(sh.text_frame.text.strip()) > 20 and _overflows(sh.text_frame.text, box[2], box[3], _font_pt(sh.text_frame)):
            crowded.append(sh.text_frame.text.strip()[:25])
    add("text", "text fits its boxes", "WARN" if crowded else "PASS", "may overflow: " + "; ".join(crowded[:5]))
    return checks


def summarize(checks: list[Check]) -> dict:
    n = {s: sum(c.status == s for c in checks) for s in ("PASS", "WARN", "FAIL")}
    return {**n, "ok": n["FAIL"] == 0, "total": len(checks)}


def print_report(checks: list[Check]) -> None:
    icon = {"PASS": "PASS", "WARN": "WARN", "FAIL": "FAIL"}
    for c in checks:
        print(f"{icon[c.status]}  [{c.group}] {c.name}" + (f"  - {c.detail}" if c.detail and c.status != "PASS" else ""))
    s = summarize(checks)
    print(f"\n{s['PASS']} passed, {s['WARN']} warnings, {s['FAIL']} failed")


def main() -> int:
    ap = argparse.ArgumentParser(description="Validate a finished one-pager")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--schema", required=True, help="the *_with_logos.json written next to the pptx")
    ap.add_argument("--map", help="template map json (default: none = only token/picture checks)")
    a = ap.parse_args()
    checks = validate_onepager(a.pptx, json.load(open(a.schema, encoding="utf-8")), json.load(open(a.map, encoding="utf-8")) if a.map else {})
    print_report(checks)
    return 0 if summarize(checks)["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
