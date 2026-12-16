"""
inspect_slide.py - shows HOW a slide is built (where its tables / pictures really are), so make_template.py can be fixed for it.

    uv run python inspect_slide.py sample.pptx            (slide 1)
    uv run python inspect_slide.py sample.pptx 3          (slide 3)

Copy the whole output and send it. It contains only shape names, kinds and positions - no slide text except short labels.
"""
import sys
from collections import Counter

from pptx import Presentation


def short(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def label(el) -> str:
    """first few words of text in an element (to recognise HQ / Funding ...)"""
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}t"
    words = " ".join(t.text or "" for t in el.iter(ns)).split()
    return " ".join(words[:4])[:40]


def walk(el, depth=0, out=None):
    for ch in el:
        t = short(ch.tag)
        if t in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp", "AlternateContent", "Choice", "Fallback", "contentPart"):
            name = ""
            for c in ch.iter():
                if short(c.tag) == "cNvPr":
                    name = c.get("name", "")
                    break
            extra = ""
            if t == "graphicFrame":
                uri = next((g.get("uri", "") for g in ch.iter() if short(g.tag) == "graphicData"), "")
                extra = "  graphicData=" + uri.split("/")[-1]
                if uri.endswith("/table"):
                    rows = sum(1 for r in ch.iter() if short(r.tag) == "tr")
                    cols = sum(1 for r in ch.iter() if short(r.tag) == "gridCol")
                    extra += f"  TABLE {rows} rows x {cols} cols  first text: {label(ch)!r}"
            elif t in ("sp", "pic"):
                extra = f"  text: {label(ch)!r}" if t == "sp" else ""
            out.append(f"{'  ' * depth}{t:16} {name!r}{extra}")
            if t in ("grpSp", "AlternateContent", "Choice", "Fallback"):
                walk(ch, depth + 1, out)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    prs = Presentation(sys.argv[1])
    n = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    slide = prs.slides[n - 1]
    tree = slide.shapes._spTree
    print(f"file: {sys.argv[1]}   slides: {len(prs.slides)}   inspecting slide {n}   slide size: {prs.slide_width} x {prs.slide_height}")
    counts = Counter(short(e.tag) for e in tree.iter())
    keys = ("graphicFrame", "tbl", "pic", "sp", "grpSp", "AlternateContent", "contentPart", "oleObj", "blipFill")
    print("raw XML counts :", {k: counts[k] for k in keys if counts[k]})
    seen = sum(1 for sh in slide.shapes if getattr(sh, "has_table", False) and sh.has_table)
    print(f"python-pptx sees {len(slide.shapes)} top-level shapes, {seen} of them real tables")
    print("\nstructure:")
    out = []
    walk(tree, 0, out)
    print("\n".join(out))
    # tables: how deep, and what they are wrapped in
    print("\ntable ancestry:")
    for tbl in (e for e in tree.iter() if short(e.tag) == "tbl"):
        chain = []
        p = tbl.getparent()
        while p is not None and p is not tree:
            chain.append(short(p.tag))
            p = p.getparent()
        print("  tbl inside:", " > ".join(reversed(chain)) or "(directly on the slide)")
    # layout / master tables, in case the tables live there
    for where, part in (("layout", slide.slide_layout), ("master", slide.slide_layout.slide_master)):
        c = sum(1 for e in part.shapes._spTree.iter() if short(e.tag) == "tbl")
        if c:
            print(f"NOTE: {c} table(s) live on the slide {where}, not on the slide itself")


if __name__ == "__main__":
    main()
