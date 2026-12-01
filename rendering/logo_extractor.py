"""
Logo resolution for partners / customers / competitors / the company itself.

For every entry {name, website?, logo_path?, logo_url?} the first usable source wins:
  1. logo_path            local file (relative paths resolve against the schema file)
  2. logo_url             direct image URL
  3. the official website, candidates ranked by a score (best first):
       JSON-LD Organization logo > the logo in the page header (<img> or inline <svg>, linked to the home page,
       alt/filename contains the company name) > apple-touch-icon / svg icon > og:image (only if square or "logo" in the name)
       Penalised: images inside partner / customer / carousel / award sections, footer images, generic photos.
       Rejected: banner-shaped images, white-on-transparent logos (invisible on a white slide), tiny images.
  4. Wikidata logo (Wikimedia Commons) when the site gave nothing good - reported as such
  5. a tiny favicon as the very last resort (reported LOW-RES)
  6. nothing -> the filler writes the company NAME in the slot

Every logo is saved as a trimmed RGBA PNG and cached. Use --debug to see every candidate and why it was taken or rejected.
"""
from __future__ import annotations

import difflib
import hashlib
import io
import json
import os
import re
import shutil
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Callable, Optional
from urllib.parse import quote, urljoin, urlparse

from PIL import Image, ImageChops, ImageStat

try:
    import requests
except ImportError:  # pragma: no cover
    requests = None
try:
    from bs4 import BeautifulSoup
except ImportError:  # pragma: no cover
    BeautifulSoup = None

LOGO_ALGO = "v2"   # bump to ignore logos cached by an older version of this script
BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,image/avif,image/webp,image/svg+xml,image/*,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
MAX_BYTES = 8_000_000
MIN_SIDE = 24     # smaller than this is never a logo
GOOD_SIDE = 128   # at least this big = a usable logo; smaller ones are only a last resort

Fetcher = Callable[[str], bytes]  # replaceable in tests / behind a corporate proxy


def slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or "logo"


def norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def domain_of(url: str) -> str:
    if not url:
        return ""
    if "//" not in url:
        url = "https://" + url
    return urlparse(url).netloc.removeprefix("www.")


def http_get(url: str, timeout: int = 12) -> bytes:
    if requests is None:
        raise RuntimeError("pip install requests")
    r = requests.get(url, headers=BROWSER_HEADERS, timeout=timeout, allow_redirects=True)
    r.raise_for_status()
    if len(r.content) > MAX_BYTES:
        raise ValueError("file too large")
    return r.content


def rendered_html(url: str) -> str:
    """HTML after JavaScript ran, for sites that build their header in the browser. Needs crawl4ai (already a
    dependency of this project). Only used with browser=True / --browser.  NOTE: not tested in the sandbox."""
    import asyncio

    from crawl4ai import AsyncWebCrawler

    async def run():
        async with AsyncWebCrawler() as crawler:
            result = await crawler.arun(url=url)
            return result.html or ""

    return asyncio.run(run())


# ------------------------------------------------------------------ images
def _svg_to_png(raw: bytes) -> bytes:
    try:
        import cairosvg  # needs the Cairo system library: often missing on Windows
        return cairosvg.svg2png(bytestring=raw, output_width=600)
    except Exception:
        pass
    try:
        try:
            import pymupdf
        except ImportError:
            import fitz as pymupdf
        page = pymupdf.open(stream=raw, filetype="svg")[0]
        zoom = 600 / max(page.rect.width, page.rect.height, 1)
        return page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=True).tobytes("png")
    except ImportError as e:
        raise RuntimeError("SVG logo found: install an SVG renderer with  uv add pymupdf") from e


def _trim(im: Image.Image) -> Image.Image:
    """Remove transparent or white margins (a coloured background is kept: it is part of the logo)."""
    im = im.convert("RGBA")
    alpha = im.split()[3]
    if alpha.getextrema()[0] < 250:
        bbox = alpha.getbbox()
    else:
        corner = im.getpixel((0, 0))
        if min(corner[:3]) < 235:
            return im
        diff = ImageChops.difference(im, Image.new("RGBA", im.size, corner)).convert("L").point(lambda p: 255 if p > 12 else 0)
        bbox = diff.getbbox()
    return im.crop(bbox) if bbox else im


def normalise(raw: bytes, max_px: int = 600) -> Image.Image:
    """Bytes -> trimmed RGBA image, or ValueError with the reason why this is not a usable logo."""
    if b"<svg" in raw[:4000].lower():
        raw = _svg_to_png(raw)
    im = Image.open(io.BytesIO(raw))
    im.load()
    if getattr(im, "n_frames", 1) > 1:
        im.seek(0)
    im = _trim(im)
    w, h = im.size
    if min(w, h) < MIN_SIDE:
        raise ValueError(f"too small ({w}x{h})")
    if w / h > 10 or h / w > 10:
        raise ValueError(f"banner-shaped ({w}x{h}), not a logo")
    alpha = im.split()[3]
    if alpha.getextrema()[0] < 250:  # transparent logo: is it white (invisible on a white slide)?
        mask = alpha.point(lambda p: 255 if p > 200 else 0)
        if mask.getbbox() is None:
            raise ValueError("empty image")
        if ImageStat.Stat(im.convert("L"), mask=mask).mean[0] > 238:
            raise ValueError("white logo on a transparent background (invisible on a white slide)")
    elif ImageStat.Stat(im.convert("L")).mean[0] > 250 and ImageStat.Stat(im.convert("L")).stddev[0] < 6:
        raise ValueError("blank white image")
    im.thumbnail((max_px, max_px))
    return im


# ------------------------------------------------------------------ finding candidates on the website
BAD_CTX = re.compile(r"partner|client|customer|sponsor|trusted|featured|award|press|testimonial|integration|review|badge|"
                     r"g2|capterra|logo-?wall|carousel|marquee|slider|brands|as-seen|case-stud|social|share", re.I)
HEADER_CTX = re.compile(r"header|navbar|nav-|topbar|masthead|site-nav|brand", re.I)


def _descr(parts: list[str]) -> float:
    m = re.match(r"([\d.]+)[wx]", parts[1]) if len(parts) > 1 else None
    return float(m.group(1)) if m else 1.0


def _img_url(img, base: str) -> Optional[str]:
    """Real image URL of an <img>: biggest srcset entry, lazy-load attributes, then src (data: URIs are skipped)."""
    srcset = img.get("srcset") or img.get("data-srcset")
    if srcset:
        parts = [p.strip().split() for p in srcset.split(",") if p.strip()]
        if parts:
            return urljoin(base, max(parts, key=_descr)[0])
    for attr in ("data-src", "data-lazy-src", "data-original", "data-lazy", "src"):
        v = img.get(attr)
        if v and not v.startswith("data:"):
            return urljoin(base, v)
    return None


def _context(el):
    anc = list(el.parents)[:7]
    names = [p.name for p in anc]
    cls = " ".join(" ".join(p.get("class", [])) + " " + (p.get("id") or "") for p in anc)
    return names, cls


def _is_home_link(el, base: str, host: str) -> bool:
    a = el if el.name == "a" else el.find_parent("a")
    if a is None:
        return False
    href = a.get("href", "")
    full = urljoin(base, href)
    return href in ("", "/", "#", "./") or (urlparse(full).path in ("", "/") and domain_of(full) in (host, ""))


def _score(el, attrs: str, name_n: str, base: str, host: str) -> int:
    names, cls = _context(el)
    low = attrs.lower()
    s = 0
    if "header" in names or "nav" in names or HEADER_CTX.search(cls):
        s += 30
    if "footer" in names or "footer" in cls.lower():
        s -= 15
    if "logo" in low:
        s += 25
    if name_n and name_n in norm(attrs):
        s += 25
    if _is_home_link(el, base, host):
        s += 25
    if BAD_CTX.search(low + " " + cls):
        s -= 60
    return s


def _from_html(html: str, base: str, host: str, name_n: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    out: list[dict] = []
    add = lambda kind, score, url=None, markup=None: out.append({"kind": kind, "score": score, "url": url, "markup": markup})

    for tag in soup.find_all("script", type="application/ld+json"):  # structured data: the official logo
        try:
            blob = json.loads(tag.string or "")
        except Exception:
            continue
        nodes = []
        for node in blob if isinstance(blob, list) else [blob]:
            nodes += node.get("@graph", [node]) if isinstance(node, dict) else []
        for node in nodes:
            logo = node.get("logo") if isinstance(node, dict) else None
            logo = logo.get("url") if isinstance(logo, dict) else (logo[0] if isinstance(logo, list) and logo else logo)
            if isinstance(logo, str):
                add("jsonld", 95, urljoin(base, logo))
    og_logo = soup.find("meta", property="og:logo")
    if og_logo and og_logo.get("content"):
        add("jsonld", 80, urljoin(base, og_logo["content"]))

    for img in soup.find_all("img"):
        url = _img_url(img, base)
        if not url:
            continue
        attrs = " ".join([url.rsplit("/", 1)[-1], img.get("alt", ""), " ".join(img.get("class", [])), img.get("id", ""), img.get("title", "")])
        sc = _score(img, attrs, name_n, base, host)
        if sc >= 30:
            add("img", sc + (5 if url.split("?")[0].lower().endswith(".svg") else 0), url)

    svgs = []
    for svg in soup.find_all("svg"):  # many sites draw the header logo as an inline <svg>
        attrs = " ".join([" ".join(svg.get("class", [])), svg.get("id", ""), svg.get("aria-label", ""), svg.get("role", ""),
                          (svg.find("title").get_text() if svg.find("title") else "")])
        if re.search(r"icon|social|arrow|chevron|search|menu|close|caret", attrs, re.I) and "logo" not in attrs.lower():
            continue
        sc = _score(svg, attrs, name_n, base, host) + 15
        if sc >= 50:
            markup = str(svg)
            if "xmlns=" not in markup[:300]:
                markup = markup.replace("<svg", '<svg xmlns="http://www.w3.org/2000/svg"', 1)
            svgs.append((sc, markup))
    for sc, markup in sorted(svgs, reverse=True)[:3]:
        add("svg", sc, None, markup)

    for link in soup.find_all("link", rel=True):
        rel, href = " ".join(link["rel"]).lower(), link.get("href")
        if not href or "icon" not in rel:
            continue
        side = max([int(n) for n in re.findall(r"\d+", link.get("sizes", ""))] or [0])
        if "apple-touch-icon" in rel:
            add("icon", 45, urljoin(base, href))
        elif href.lower().split("?")[0].endswith(".svg"):
            add("icon", 40, urljoin(base, href))
        elif side >= 128:
            add("icon", 38, urljoin(base, href))
        else:
            add("favicon", 8, urljoin(base, href))
    for prop, sc in (("og:image", 22), ("twitter:image", 20)):
        m = soup.find("meta", property=prop) or soup.find("meta", attrs={"name": prop})
        if m and m.get("content"):
            add("og", sc, urljoin(base, m["content"]))
    return out


def find_candidates(website: str, name: str, fetch: Fetcher, browser: bool = False, log=lambda m: None) -> list[dict]:
    base = website if "//" in website else "https://" + website
    host, name_n = domain_of(base), norm(name)
    html = ""
    try:
        html = fetch(base).decode("utf-8", "ignore")
    except Exception as e:
        log(f"  homepage not readable: {e}")
    cands = _from_html(html, base, host, name_n) if html and BeautifulSoup else []
    if browser and not any(c["score"] >= 60 for c in cands):
        try:
            cands = _from_html(rendered_html(base), base, host, name_n) or cands
            log("  used the browser-rendered page")
        except Exception as e:
            log(f"  browser rendering failed: {e}")
    cands += [{"kind": "icon", "score": 30, "url": urljoin(base, "/apple-touch-icon.png"), "markup": None},
              {"kind": "favicon", "score": 8, "url": urljoin(base, "/favicon.ico"), "markup": None},
              {"kind": "favicon", "score": 4, "url": f"https://www.google.com/s2/favicons?domain={host}&sz=128", "markup": None}]
    seen, ordered = set(), []
    for c in sorted(cands, key=lambda c: -c["score"]):
        key = c["url"] or hashlib.md5(c["markup"].encode()).hexdigest()
        if key not in seen:
            seen.add(key)
            ordered.append(c)
    return ordered[:14]


def _desc(c: dict) -> str:
    return f"{c['kind']} (score {c['score']}) {c['url'] or 'inline <svg> in the page'}"


# ------------------------------------------------------------------ Wikidata: official website + logo of a company name
_WD_CACHE: dict = {}
GOOD_DESC = re.compile(r"compan|corporation|software|startup|platform|organi[sz]ation|enterprise|brand|manufacturer|provider|firm|business|technology|service|university|institute|vendor", re.I)
BAD_DESC = re.compile(r"film|album|song|band|novel|village|river|surname|given name|disambiguation|concept|person|footballer|politician|species", re.I)


def _claim(claims: dict, pid: str) -> Optional[str]:
    for c in claims.get(pid, []):
        v = c.get("mainsnak", {}).get("datavalue", {}).get("value")
        if isinstance(v, str) and v:
            return v
    return None


def wikidata_lookup(name: str, fetch: Fetcher) -> Optional[dict]:
    """Best Wikidata item for a company name -> {'website', 'logo', 'id', 'desc'} (item must have a website or logo)."""
    key = (norm(name), id(fetch))
    if key in _WD_CACHE:
        return _WD_CACHE[key]
    result = None
    try:
        api = "https://www.wikidata.org/w/api.php?format=json"
        found = json.loads(fetch(f"{api}&action=wbsearchentities&search={quote(name)}&language=en&type=item&limit=8"))
        hits = []
        for h in found.get("search", []):
            sim = difflib.SequenceMatcher(None, norm(h.get("label", "")), norm(name)).ratio()
            if sim >= 0.8:
                desc = h.get("description", "") or ""
                hits.append((sim * 10 + (6 if GOOD_DESC.search(desc) else 0) - (8 if BAD_DESC.search(desc) else 0), h))
        hits.sort(key=lambda t: -t[0])
        if hits:
            ents = json.loads(fetch(f"{api}&action=wbgetentities&props=claims&ids={'|'.join(h['id'] for _, h in hits)}")).get("entities", {})
            for _, h in hits:
                claims = ents.get(h["id"], {}).get("claims", {})
                site, logo = _claim(claims, "P856"), _claim(claims, "P154")
                if site or logo:
                    result = {"website": site, "logo": logo, "id": h["id"], "desc": h.get("description", "")}
                    break
    except Exception:
        result = None
    _WD_CACHE[key] = result
    return result


def wikidata_logo_bytes(name: str, fetch: Fetcher) -> Optional[bytes]:
    wd = wikidata_lookup(name, fetch)
    if wd and wd.get("logo"):
        return fetch("https://commons.wikimedia.org/wiki/Special:FilePath/" + quote(wd["logo"]) + "?width=600")
    return None


# ------------------------------------------------------------------ public API
def get_logo(entry: dict | str, cache_dir: str | Path = ".logo_cache", base_dir: str | Path = ".",
             fetch: Fetcher = http_get, log: Callable[[str], None] = lambda m: None, browser: bool = False) -> Optional[Path]:
    """Return the path of a normalised PNG, or None when nothing usable was found."""
    if isinstance(entry, str):
        entry = {"name": entry}
    name = entry.get("name", "")
    cache = Path(cache_dir)
    cache.mkdir(parents=True, exist_ok=True)
    key = domain_of(entry.get("website", "")) or slug(name)
    tag = hashlib.md5(json.dumps([LOGO_ALGO, entry.get("logo_path"), entry.get("logo_url"), key]).encode()).hexdigest()[:6]
    out = cache / f"{slug(key)}-{tag}.png"
    if out.exists():
        return out

    def save(im: Image.Image, source: str) -> Path:
        im.save(out)
        log(f"logo for {name or key!r} from {source}")
        return out

    if entry.get("logo_path"):
        p = Path(entry["logo_path"])
        p = p if p.is_absolute() else Path(base_dir) / p
        try:
            if p.exists():
                return save(normalise(p.read_bytes()), str(p))
        except Exception as e:
            log(f"  logo_path not usable: {e}")
        log(f"  logo_path not usable: {p}")
    if entry.get("logo_url"):
        try:
            return save(normalise(fetch(entry["logo_url"])), entry["logo_url"])
        except Exception as e:
            log(f"  logo_url failed: {e}")

    best_low = None
    if entry.get("website"):
        for c in find_candidates(entry["website"], name, fetch, browser, log):
            try:
                raw = c["markup"].encode("utf-8") if c["markup"] else fetch(c["url"])
                im = normalise(raw)
                w, h = im.size
                if c["kind"] == "og" and not ("logo" in (c["url"] or "").lower() or 0.7 <= w / h <= 1.4):
                    raise ValueError("social-media card, not a logo")
            except Exception as e:
                log(f"  - rejected {_desc(c)}: {e}")
                continue
            if max(w, h) >= GOOD_SIDE:
                return save(im, c["url"] or "inline <svg> in the page")
            log(f"  - low resolution {_desc(c)}: {w}x{h}")
            if best_low is None or max(im.size) > max(best_low[1].size):
                best_low = (c, im)
    try:
        raw = wikidata_logo_bytes(name, fetch) if name else None
        if raw:
            return save(normalise(raw), "Wikimedia Commons (Wikidata logo, not from the company site)")
    except Exception as e:
        log(f"  - wikidata logo failed: {e}")
    if best_low:
        return save(best_low[1], (best_low[0]["url"] or "inline <svg>") + " (LOW-RES)")
    log(f"no logo found for {name or key!r}; the name will be written instead")
    return None


# =====================================================================
# BATCH MODE: read the final schema, find the official website of every company that needs a logo,
# fetch the logos, and write a copy of the schema that fill_template.py can use.
#
# The 13 logo places of the one-pager:
#   1 company logo (top-left)            from the company's own website
#   4 GTM Partners                       each partner's official website
#   4 Key Customers                      each customer's official website
#   4 Main Competitors                   each competitor's official website
# =====================================================================
ROWS = {  # row -> keys it may have in the schema (first one found is used)
    "gtm_partners": ["gtm_partners", "gtm_partner", "partners"],
    "key_customers": ["key_customers", "customers"],
    "competitors": ["main_competitors", "competitors"],
}
ROW_LABEL = {"gtm_partners": "GTM Partners", "key_customers": "Key Customers", "competitors": "Main Competitors"}
NAME_KEYS = ["company_name", "name"]
SITE_KEYS = ["website", "company_website", "official_website", "website_url", "url"]
NOT_A_NAME = {"", "none", "n/a", "na", "null", "unknown", "not available", "not specified", "etc", "others"}
GUESS_TLDS = ["com", "ai", "io", "co", "in", "net", "org", "app", "so", "se", "de", "co.uk"]


def clean_name(raw: str) -> str:
    s = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", str(raw))              # '(reseller)'
    s = re.split(r"\s+[-–—|]\s+|:\s+", s)[0]                         # 'Microsoft - cloud partner'
    return s.strip(" .,;\"'")


def split_entries(value) -> list[dict]:
    """None | 'A, B; C' | ['A', 'B'] | [{'name': 'A', 'website': ...}]  ->  [{'name': ...}, ...] (deduplicated)"""
    if value is None:
        return []
    items = value if isinstance(value, list) else [value]
    entries: list[dict] = []
    for it in items:
        if isinstance(it, dict):
            if clean_name(it.get("name", "")):
                entries.append({**it, "name": clean_name(it["name"])})
            continue
        text = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", str(it))
        for part in re.split(r"[,;\n|•]", text):
            n = clean_name(part)
            if n.lower() not in NOT_A_NAME:
                entries.append({"name": n})
    seen, out = set(), []
    for e in entries:
        if norm(e["name"]) not in seen:
            seen.add(norm(e["name"]))
            out.append(e)
    return out


def _find(schema: dict, keys: list[str]):
    """(container dict, key) for the first key found at the top level or inside a section such as 'company'."""
    for container in [schema] + [v for v in schema.values() if isinstance(v, dict)]:
        for k in keys:
            if k in container:
                return container, k
    return None, None


# ------------------------------------------------------------------ official website of a company name
def _title_text(html: str) -> str:
    bits = re.findall(r"<title[^>]*>(.*?)</title>", html, re.I | re.S)
    bits += re.findall(r'property=["\']og:(?:site_name|title)["\'][^>]*content=["\']([^"\']+)', html, re.I)
    return " ".join(bits)


def homepage_matches(domain: str, name: str, fetch: Fetcher) -> Optional[bool]:
    """Does the homepage mention the company name in its title? None = homepage could not be fetched."""
    try:
        html = fetch("https://" + domain).decode("utf-8", "ignore")
    except Exception:
        return None
    return norm(name) in norm(_title_text(html)) or norm(name) in norm(domain)


SEARCH_SKIP = re.compile(r"wikipedia|wikidata|linkedin|facebook|twitter|x\.com|instagram|youtube|crunchbase|bloomberg|glassdoor|zoominfo|"
                         r"pitchbook|tracxn|g2\.com|capterra|trustpilot|reddit|medium\.com|github\.com|play\.google|apps\.apple|indeed|owler|"
                         r"craft\.co|cbinsights|dnb\.com|yahoo|amazon\.|quora|slideshare|softwareadvice", re.I)


def _root_domain(host: str) -> str:
    parts = host.split(".")
    n = 3 if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "gov", "ac", "net") else 2
    return ".".join(parts[-n:])


def web_search_site(name: str, searcher=None) -> Optional[str]:
    """Official website of a company via a web search (ddgs, already a dependency of this project).
    Takes the first result that is not a directory / social site and whose domain or title contains the name."""
    try:
        if searcher is None:
            from ddgs import DDGS
            searcher = lambda q: DDGS().text(q, max_results=8)
        for r in searcher(f"{name} official website") or []:
            host = domain_of(r.get("href") or r.get("url") or "")
            if host and not SEARCH_SKIP.search(host) and (norm(name) in norm(host) or norm(name) in norm(r.get("title", ""))):
                return "https://" + _root_domain(host)
    except Exception:
        pass
    return None


def resolve_website(name: str, fetch: Fetcher, overrides: dict[str, str], searcher=None) -> tuple[Optional[str], str, Optional[bool]]:
    """-> (website, how, verified). how: override | wikidata | web search | guessed | not found.
    verified: does the homepage title mention the name? (None = homepage could not be read)"""
    if norm(name) in overrides:
        return overrides[norm(name)], "override", True
    wd = wikidata_lookup(name, fetch)
    if wd and wd.get("website"):
        return wd["website"], "wikidata", homepage_matches(domain_of(wd["website"]), name, fetch)
    site = web_search_site(name, searcher)
    if site:
        verified = homepage_matches(domain_of(site), name, fetch)
        if verified is not False:
            return site, "web search", verified
    base = norm(name)
    for tld in GUESS_TLDS:  # e.g. assessli.com, assessli.ai ... accepted only when the page title mentions the name
        if homepage_matches(f"{base}.{tld}", name, fetch):
            return f"https://{base}.{tld}", "guessed (title matches)", True
    return None, "not found", None


# ------------------------------------------------------------------ batch run
def run_batch(schema_path, out_path, logo_dir="logos", company_website=None, domains_file=None,
              max_per_row=4, refresh=False, fetch: Fetcher = http_get, log=print, browser=False, debug=False, step="all", websites_file=None, searcher=None) -> list[dict]:
    schema_path, out_path, logo_dir = Path(schema_path), Path(out_path), Path(logo_dir)
    schema = json.load(open(schema_path, encoding="utf-8"))
    cache = logo_dir / ".cache"
    if refresh:
        shutil.rmtree(cache, ignore_errors=True)
    logo_dir.mkdir(parents=True, exist_ok=True)
    overrides = {}
    if domains_file and Path(domains_file).exists():
        overrides = {norm(k): v for k, v in json.load(open(domains_file, encoding="utf-8")).items()}

    # ---- collect the 13 slots
    slots: list[dict] = []
    name_c, name_k = _find(schema, NAME_KEYS)
    site_c, site_k = _find(schema, SITE_KEYS)
    own_name = (name_c or {}).get(name_k) or "Company"
    own_site = company_website or (site_c or {}).get(site_k)
    slots.append({"row": "company_logo", "label": "Company logo", "i": 0, "entry": {"name": own_name, "website": own_site}})
    row_targets = {}
    for row, keys in ROWS.items():
        container, key = _find(schema, keys)
        if container is None:
            continue
        row_targets[row] = (container, key)
        entries = split_entries(container[key])
        if len(entries) > max_per_row:
            log(f"note: {ROW_LABEL[row]} has {len(entries)} names, the template shows {max_per_row}; extras are ignored")
        for i, e in enumerate(entries[:max_per_row]):
            slots.append({"row": row, "label": ROW_LABEL[row], "i": i, "entry": e})

    # ---- STEP 1: the official website of every slot (company + partners + customers + competitors)
    sid = lambda s: (f"{s['label']} #{s['i'] + 1}" if s["row"] != "company_logo" else s["label"])
    wf = Path(websites_file) if websites_file else out_path.with_name(out_path.stem.replace("_with_logos", "") + "_websites.json")
    info = {}  # slot -> (how, verified)
    if step == "logos" and wf.exists():  # websites you have checked / edited in the file
        saved = {(r["slot"], norm(r["name"])): r for r in json.load(open(wf, encoding="utf-8"))}
        for s in slots:
            r = saved.get((sid(s), norm(s["entry"]["name"])))
            if r and r.get("website") and not s["entry"].get("website"):
                s["entry"]["website"] = r["website"]
                info[sid(s)] = ("from websites file", r.get("website_verified"))
    for s in slots:
        e = s["entry"]
        if sid(s) not in info and (e.get("website") or e.get("logo_url") or e.get("logo_path")):
            info[sid(s)] = ("given in schema", None)
    names = sorted({s["entry"]["name"] for s in slots if sid(s) not in info})
    with ThreadPoolExecutor(max_workers=6) as pool:
        resolved = dict(zip(names, pool.map(lambda n: resolve_website(n, fetch, overrides, searcher), names)))
    for s in slots:
        if sid(s) not in info:
            s["entry"]["website"], how, verified = resolved[s["entry"]["name"]]
            info[sid(s)] = (how, verified)
    if step in ("websites", "all"):
        rows = [{"slot": sid(s), "name": s["entry"]["name"], "website": s["entry"].get("website"), "website_from": info[sid(s)][0],
                 "website_verified": info[sid(s)][1]} for s in slots]
        wf.parent.mkdir(parents=True, exist_ok=True)
        json.dump(rows, open(wf, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
        log(f"\n{'SLOT':<22}{'NAME':<22}{'OFFICIAL WEBSITE':<32}{'FOUND BY'}")
        for r in rows:
            flag = "" if r["website_verified"] in (True, None) else "  CHECK: title does not mention the name"
            log(f"{r['slot']:<22}{r['name'][:20]:<22}{(r['website'] or '-')[:30]:<32}{r['website_from']}{flag}")
        log(f"\n{sum(1 for r in rows if r['website'])}/{len(rows)} websites found -> {wf}  (edit it if one is wrong, then run --step logos)")
        if step == "websites":
            return rows

    # ---- STEP 2: logos from those websites
    report, by_name = [], {}
    for s in slots:
        e = s["entry"]
        how, verified = info[sid(s)]
        msgs: list[str] = []
        def keep(m, msgs=msgs, who=e["name"]):
            msgs.append(m)
            if debug:
                log(f"[{who}] {m}")
        key = norm(e["name"])
        if key in by_name:                       # same company in several rows: fetch once
            png = by_name[key]
        else:
            png = get_logo(e, cache, schema_path.parent, fetch=fetch, log=keep, browser=browser) if (e.get("website") or e.get("logo_url") or e.get("logo_path")) else None
            by_name[key] = png
        row = {"slot": f"{s['label']} #{s['i'] + 1}" if s["row"] != "company_logo" else s["label"], "name": e["name"],
               "website": e.get("website"), "website_from": how, "website_verified": verified, "logo_file": None, "note": ""}
        if png:
            dest = logo_dir / f"{slug(e['name'])}.png"
            shutil.copyfile(png, dest)
            side = max(Image.open(dest).size)
            e["logo_path"] = os.path.relpath(dest, out_path.parent).replace("\\", "/")
            row["logo_file"] = str(dest)
            src = next((m for m in msgs if m.startswith("logo for")), "")
            row["note"] = ("LOW-RES - " if side < GOOD_SIDE else "") + (src.split(" from ", 1)[1] if " from " in src else "cached")
            if "Wikimedia" in row["note"]:
                row["note"] += " - check it is the right brand"
            if verified is False:
                row["note"] += "  | CHECK THE WEBSITE: its title does not mention the name"
        else:
            row["note"] = ("NO LOGO FOUND - the name will be written instead. " + ("Add the right site to company_domains.json or give logo_url." if not e.get("website") else "Run with --debug to see why each candidate was rejected, or give logo_url."))
        report.append(row)

    # ---- write the schema for fill_template.py: rows become [{name, website, logo_path}, ...]
    out = json.loads(json.dumps(schema))
    for row, (container, key) in row_targets.items():
        mine = [s["entry"] for s in slots if s["row"] == row]
        c2, k2 = _find(out, [key])
        c2[k2] = mine
    own = next(s["entry"] for s in slots if s["row"] == "company_logo")
    target = _find(out, NAME_KEYS)[0] or out
    target["company_logo"] = {k: v for k, v in own.items() if v}
    if own.get("website") and not site_k:
        target["website"] = own["website"]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    json.dump(out, open(out_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)

    log(f"\n{'SLOT':<22}{'NAME':<22}{'WEBSITE':<30}{'LOGO'}")
    for r in report:
        log(f"{r['slot']:<22}{r['name'][:20]:<22}{(r['website'] or '-')[:28]:<30}{'OK ' if r['logo_file'] else 'MISSING '}{r['note']}")
    missing = sum(1 for r in report if not r["logo_file"])
    log(f"\n{len(report) - missing}/{len(report)} logos fetched -> {logo_dir}/   schema with logos -> {out_path}")
    return report


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Fetch logos from the official company websites")
    ap.add_argument("--schema", help="final schema json -> batch mode (all 13 logo places)")
    ap.add_argument("--out", help="batch mode: schema json to write (default <schema>_with_logos.json)")
    ap.add_argument("--logo-dir", default="logos")
    ap.add_argument("--company-website", help="official website of the profiled company if it is not in the schema")
    ap.add_argument("--domains", default="company_domains.json", help='optional {"Company name": "https://official-site"} overrides')
    ap.add_argument("--max-per-row", type=int, default=4, help="logo slots per row in the template")
    ap.add_argument("--refresh", action="store_true", help="ignore cached logos and fetch again")
    ap.add_argument("--step", choices=["all", "websites", "logos"], default="all",
                    help="websites = only find the official websites (saved to <schema>_websites.json to check/edit); logos = fetch logos from that file; all = both")
    ap.add_argument("--websites", help="websites json to use/write (default <schema>_websites.json)")
    ap.add_argument("--debug", action="store_true", help="print every candidate image and why it was taken or rejected")
    ap.add_argument("--browser", action="store_true", help="read the page after JavaScript ran (needs crawl4ai) for sites that build the header in the browser")
    ap.add_argument("--name", default="")
    ap.add_argument("--website", default="")
    ap.add_argument("--logo-url", default="")
    ap.add_argument("--out-dir", default=".logo_cache")
    a = ap.parse_args()
    if a.schema:
        out = a.out or str(Path(a.schema).with_name(Path(a.schema).stem + "_with_logos.json"))
        rep = run_batch(a.schema, out, a.logo_dir, a.company_website, a.domains, a.max_per_row, a.refresh, browser=a.browser, debug=a.debug, step=a.step, websites_file=a.websites)
        sys.exit(0 if all(r.get("logo_file", r.get("website")) for r in rep) else 1)
    show = print if a.debug else (lambda m: print(m) if not m.startswith("  ") else None)
    print(get_logo({"name": a.name, "website": a.website, "logo_url": a.logo_url}, a.out_dir, log=show, browser=a.browser))
