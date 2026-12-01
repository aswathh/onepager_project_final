"""merge_schemas.py - merge several schema jsons of one company into ONE final schema.

uv run python merge_schemas.py A.json B.json C.json --out output/merged/assessli.json

Priority = the order you list the files: the FIRST non-empty value wins, later files only fill the gaps.
Conflicts (different non-empty values) are printed so you can reorder the files or edit the output.
Logo helper data (company_logo, logo_path, website per entry) is dropped; partner/customer/competitor lists become names.
"""
import argparse
import json
from pathlib import Path

EMPTY = (None, "", [], {})


def names(v):
    """['OpenAI', {'name': 'Mistral AI', 'logo_path': ..}] -> 'OpenAI, Mistral AI'"""
    if isinstance(v, list):
        out = [x.get("name") if isinstance(x, dict) else str(x) for x in v]
        return ", ".join(n for n in out if n)
    return v


def load(path):
    d = json.load(open(path, encoding="utf-8"))
    d = d.get("final_data", d)
    for sec in ("company", "product"):
        d[sec] = {k: names(v) for k, v in (d.get(sec) or {}).items() if k != "company_logo"}
    return d


def merge(paths):
    out, conflicts = {"company": {}, "product": {}}, []
    for p in paths:
        d = load(p)
        for sec in out:
            for k, v in d[sec].items():
                cur = out[sec].get(k)
                if cur in EMPTY:
                    out[sec][k] = v
                elif v not in EMPTY and str(v).strip().lower() != str(cur).strip().lower():
                    conflicts.append((f"{sec}.{k}", cur, v, Path(p).name))
    return out, conflicts


def merge_to(paths, out_path):
    """Merge files and write the result -> (out_path, conflicts, still_empty). Used by app.py."""
    data, conflicts = merge(paths)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    json.dump(data, open(out_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    empty = [f"{s}.{k}" for s in data for k, v in data[s].items() if v in EMPTY]
    return Path(out_path), conflicts, empty


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    data, conflicts = merge(a.files)
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    json.dump(data, open(a.out, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    empty = [f"{s}.{k}" for s in data for k, v in data[s].items() if v in EMPTY]
    print(f"merged {len(a.files)} files -> {a.out}")
    print(f"still empty ({len(empty)}): {', '.join(empty) or '-'}")
    for key, kept, other, f in conflicts:
        print(f"CONFLICT {key}: kept {kept!r}, ignored {other!r} from {f}")
