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


def make_template(design: str | Path, out: str | Path | None = None) -> tuple[Path, list[str]]:
    design = Path(design)
    out = Path(out) if out else ROOT / "templates" / f"{design.stem}_template.pptx"
    prs = Presentation(str(design))
    mapping, msgs = ft.build_map(prs)  # flat keys: hq, employees, company_name, logo:company_logo ...
    notes = ft.apply_map(prs, mapping, {"company_logo": ""})  # writes the {{tokens}} into the slide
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
