"""review.py - helpers for the review screen (kept free of Streamlit so they can be tested)."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

from rendering.logo_extractor import slug


def get_path(data: dict, key: str):
    sec, _, field = key.partition(".")
    return (data.get(sec) or {}).get(field)


def set_path(data: dict, key: str, value):
    sec, _, field = key.partition(".")
    data.setdefault(sec, {})[field] = value if value not in ("", None) else None


def template_fields(mapping: dict) -> list[str]:
    """The text fields the template will show (section keys such as company.headquarters), logo rows excluded."""
    keys = []
    for part in ("labels", "shapes"):
        for v in (mapping.get(part) or {}).values():
            if isinstance(v, str) and not v.startswith("logo:") and v not in keys:
                keys.append(v)
    return keys


def field_rows(data: dict, mapping: dict) -> list[dict]:
    rows = []
    for k in template_fields(mapping):
        v = get_path(data, k)
        if isinstance(v, (list, dict)):  # partner / customer / competitor rows are reviewed as logos
            continue
        rows.append({"field": k, "value": v or "", "status": "✅" if v else "❌ empty (N/A on the slide)"})
    return rows


def logo_flag(row: dict) -> tuple[str, str]:
    """('ok'|'warn'|'missing', why) for one logo row of run_batch."""
    note = row.get("note", "")
    if not row.get("logo_file"):
        return "missing", "no logo found - the name is written instead"
    if "not from the company site" in note or "Wikimedia" in note:
        return "warn", "fallback source, NOT the company site - check it is the right brand"
    if "LOW-RES" in note:
        return "warn", "low resolution"
    if row.get("website_verified") is False:
        return "warn", "website title does not mention the name - check the website"
    if not row.get("website"):
        return "warn", "no website"
    return "ok", "from the official website"


def save_manual_logo(work: Path, name: str, data: bytes) -> str:
    d = Path(work) / "logos" / "manual"
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"{slug(name)}-{hashlib.md5(data).hexdigest()[:6]}.png"
    p.write_bytes(data)
    return str(p.resolve())


def load_fixes(work: Path) -> dict:
    f = Path(work) / "fixes.json"
    return json.load(open(f, encoding="utf-8")) if f.exists() else {}


def save_fixes(work: Path, fixes: dict):
    json.dump(fixes, open(Path(work) / "fixes.json", "w", encoding="utf-8"), indent=1, ensure_ascii=False)
