"""
Logo resolution for partners / customers / competitors / the company itself.

For every entry {name, website?, logo_path?, logo_url?} the first usable source wins:
  1. logo_path            local file (relative paths resolve against the schema file)
  (before any of this, run_batch STEP 1 finds each company's official website: override -> web search -> Wikidata -> guess)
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
import time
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

LOGO_ALGO = "v5"   # bump to ignore logos cached by an older version of this script
BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,image/avif,image/webp,image/svg+xml,image/*,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
# Wikimedia (Wikidata / Commons) refuses browser-like or anonymous user agents, so it gets a plain descriptive one.
WIKI_HEADERS = {
    "User-Agent": "LogoFetcher/1.0 (one-pager generator) python-requests",
    "Accept": "application/json, image/*, */*;q=0.8",
}
WIKI_HOSTS = ("wikidata.org", "wikimedia.org", "wikipedia.org")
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


def http_get(url: str, timeout: int = 15) -> bytes:
    """Fetch a URL like a browser. Retries once; on an SSL error (corporate proxy) retries with the Windows
    certificate store (uv add truststore). Errors are raised - never swallowed here."""
    if requests is None:
        raise RuntimeError("pip install requests")
    last = None
    host = urlparse(url).netloc.lower()
    headers = WIKI_HEADERS if host.endswith(WIKI_HOSTS) else {**BROWSER_HEADERS, "Referer": f"{urlparse(url).scheme}://{host}/"}
    for attempt in range(3):
        try:
            r = requests.get(url, headers=headers, timeout=timeout, allow_redirects=True)
            if r.status_code in (429, 503) and attempt < 2:  # rate limited (Wikimedia does this on repeat runs): wait, retry
                try:
                    wait = min(float(r.headers.get("Retry-After", 2)), 8)
                except ValueError:
                    wait = 2
                time.sleep(wait)
                last = requests.exceptions.HTTPError(f"{r.status_code} for {url}")
                continue
            r.raise_for_status()
            if len(r.content) > MAX_BYTES:
                raise ValueError("file too large")
            return r.content
        except requests.exceptions.SSLError as e:
            try:
                import truststore
                truststore.inject_into_ssl()
            except ImportError:
                raise RuntimeError("SSL error (corporate network?). Fix: uv add truststore") from e
            last = e
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last = e
    raise last


def check_web(fetch: Fetcher = http_get, url: str = "https://www.wikipedia.org") -> tuple[bool, str]:
    """Can this machine reach the web? -> (ok, message). Used by the UI so a blocked network is reported, not hidden."""
    if fetch is http_get and (requests is None or BeautifulSoup is None):
        return False, "missing packages: run  uv add requests beautifulsoup4 pillow"
    try:
        fetch(url)
        return True, "ok"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}  (set HTTP_PROXY/HTTPS_PROXY if you are behind a proxy)"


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


def browser_bytes(url: str) -> bytes:
    """Download a file the way a real Chromium does (for CDNs that answer 403 to plain requests). Needs playwright
    (installed with crawl4ai; run `uv run crawl4ai-setup` once). NOTE: not tested in the sandbox."""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        try:
            page = browser.new_context(user_agent=BROWSER_HEADERS["User-Agent"]).new_page()
            resp = page.goto(url, wait_until="load", timeout=20000)
            if resp is None or not resp.ok:
                raise IOError(f"browser got {resp.status if resp else 'no response'} for {url}")
            return resp.body()
        finally:
            browser.close()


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
    if browser and not any(c["score"] >= 60 for c in cands):  # blocked (403) or JavaScript-built page: use a real browser
        try:
            cands = _from_html(rendered_html(base), base, host, name_n) or cands
            log("  used the browser-rendered page")
        except Exception as e:
            log(f"  browser rendering failed: {e}")
    cands += [{"kind": "icon", "score": 30, "url": urljoin(base, "/apple-touch-icon.png"), "markup": None},
              {"kind": "favicon", "score": 8, "url": urljoin(base, "/favicon.ico"), "markup": None},
              {"kind": "favicon", "score": 4, "url": f"https://www.google.com/s2/favicons?domain={host}&sz=128", "markup": None},
              {"kind": "favicon", "score": 3, "url": f"https://icons.duckduckgo.com/ip3/{host}.ico", "markup": None}]
    seen, ordered = set(), []
    for c in sorted(cands, key=lambda c: -c["score"]):
        key = c["url"] or hashlib.md5(c["markup"].encode()).hexdigest()
        if key not in seen:
            seen.add(key)
            ordered.append(c)
    return ordered[:14]


def _desc(c: dict) -> str:
    return f"{c['kind']} (score {c['score']}) {c['url'] or 'inline <svg> in the page'}"


# ------------------------------------------------------------------ more fallbacks (used only when the company site gave nothing good)
def wikipedia_logo_bytes(name: str, fetch: Fetcher) -> Optional[bytes]:
    """The logo image of the company's Wikipedia article (infobox image whose file name contains 'logo')."""
    for title in (name, f"{name} (company)"):
        j = json.loads(fetch("https://en.wikipedia.org/w/api.php?action=query&format=json&redirects=1&prop=pageimages|description"
                             f"&piprop=original&titles={quote(title)}"))
        for pg in (j.get("query", {}).get("pages") or {}).values():
            src, desc = (pg.get("original") or {}).get("source"), pg.get("description", "") or ""
            sim = difflib.SequenceMatcher(None, norm(re.sub(r"\(.*?\)", "", pg.get("title", ""))), norm(name)).ratio()
            if src and "logo" in src.lower() and sim >= 0.8 and GOOD_DESC.search(desc) and not BAD_DESC.search(desc):
                return fetch(src)
    return None


def simpleicons_bytes(name: str, fetch: Fetcher) -> Optional[bytes]:
    """Brand-coloured SVG from the Simple Icons project (icon mark of well-known brands)."""
    return fetch(f"https://cdn.simpleicons.org/{norm(name)}")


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
    result, failed = None, False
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
        result, failed = None, True
    if not failed:  # only real answers (including "no such item") are cached
        _WD_CACHE[key] = result
    return result


def wikidata_logo_bytes(name: str, fetch: Fetcher) -> Optional[bytes]:
    wd = wikidata_lookup(name, fetch)
    if wd and wd.get("logo"):
        return fetch("https://commons.wikimedia.org/wiki/Special:FilePath/" + quote(wd["logo"]) + "?width=600")
    return None


# ------------------------------------------------------------------ public API
def get_logo(entry: dict | str, cache_dir: str | Path = ".logo_cache", base_dir: str | Path = ".",
             fetch: Fetcher = http_get, log: Callable[[str], None] = lambda m: None, browser: bool = True) -> Optional[Path]:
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
                if c["markup"]:
                    raw = c["markup"].encode("utf-8")
                else:
                    try:
                        raw = fetch(c["url"])
                    except Exception as first:
                        if not browser:
                            raise
                        log(f"  - plain download failed ({first}); trying a real browser")
                        raw = browser_bytes(c["url"])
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
    for label, fn in (("Wikipedia infobox logo", wikipedia_logo_bytes), ("Simple Icons brand mark", simpleicons_bytes)):
        try:
            raw = fn(name, fetch) if name else None
            if raw:
                return save(normalise(raw), f"{label} (not from the company site)")
        except Exception as e:
            log(f"  - {label} failed: {e}")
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


JUNK_NAME = re.compile(r"\b(partners?|customers?|clients?|countries|country|across|powers?|powered|academic|integration|reseller|"
                       r"institutions?|universities|companies|organi[sz]ations|users|etc|various|including|such as|worldwide|"
                       r"leading|trusted by|and more|others)\b", re.I)


def looks_like_company(name: str) -> bool:
    """False for descriptions such as 'Academic Business Partner', '000+ customers across 30+ countries'."""
    n = name.strip()
    return bool(n) and len(n.split()) <= 4 and len(n) <= 40 and not re.match(r"^[\d,.+%\s]", n) and not JUNK_NAME.search(n)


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
            if clean_name(it.get("name", "")) and looks_like_company(clean_name(it["name"])):
                entries.append({**it, "name": clean_name(it["name"])})
            continue
        text = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", str(it))
        for part in re.split(r"[,;\n|•/]|\s+and\s+", text):
            n = clean_name(part)
            if n.lower() not in NOT_A_NAME and looks_like_company(n):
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


# ------------------------------------------------------------------ STRICT official-website policy
# A website is accepted ONLY when its domain AND its homepage agree with the company name (and look like an AI / tech company).
# No "first result that contains the name", no "doubtful" fallback: when nothing passes, the website stays empty and the
# review screen asks you to enter it. Score = domain grade (0-3) + page evidence (0-5) + AI context (-1..+1).
BLOCKED_SITES = (
    "linkedin.com", "facebook.com", "twitter.com", "x.com", "instagram.com", "youtube.com", "tiktok.com", "wikipedia.org",
    "wikidata.org", "wikimedia.org", "crunchbase.com", "glassdoor.com", "g2.com", "capterra.com", "pitchbook.com", "zoominfo.com",
    "bloomberg.com", "reddit.com", "medium.com", "github.com", "gitlab.com", "huggingface.co", "producthunt.com", "techcrunch.com",
    "forbes.com", "tracxn.com", "owler.com", "apollo.io", "rocketreach.co", "cbinsights.com", "dealroom.co", "craft.co",
    "sec.gov", "bing.com", "google.com", "quora.com", "trustpilot.com", "getapp.com", "softwareadvice.com", "sourceforge.net",
    "alternativeto.net", "similarweb.com", "clutch.co", "indeed.com", "naukri.com", "ambitionbox.com", "dnb.com",
    "opencorporates.com", "play.google.com", "apps.apple.com", "slideshare.net", "yahoo.com", "msn.com", "ycombinator.com")
NAME_TAILS = {"technology", "technologies", "tech", "inc", "ltd", "llc", "corp", "corporation", "gmbh", "bv", "pvt", "limited", "company", "co"}
LABEL_SUFFIX = {"ai", "hq", "labs", "lab", "app", "io", "tech", "technology", "technologies", "world", "inc", "corp", "group",
                "systems", "software", "cloud", "data", "health", "robotics", "analytics"}
AI_WORDS = re.compile(r"\b(a\.?i\.?|artificial intelligence|machine learning|deep learning|llms?|large language|generative|neural|"
                      r"computer vision|foundation models?|inference|gpus?|models?|analytics|automation|algorithms?|software|saas|cloud|platform|enterprise|"
                      r"api|apps?|crm|digital|technology|technologies|data|it services)\b", re.I)


def _blocked(host: str) -> bool:
    return any(host == b or host.endswith("." + b) for b in BLOCKED_SITES)


def _variants(name: str) -> tuple[str, str]:
    """(full, core) compact names: 'AICUDA Technology' -> ('aicudatechnology', 'aicuda')."""
    words = re.findall(r"[A-Za-z0-9]+", name)
    core = list(words)
    while len(core) > 1 and core[-1].lower() in NAME_TAILS:
        core.pop()
    return norm(name), norm(" ".join(core))


def _domain_grade(host: str, full: str, core: str) -> int:
    """3 = the domain IS the name, 2 = name + a small suffix (getx, xai, xhq), 1 = name inside a longer word (weak), 0 = unrelated."""
    parts = host.lower().removeprefix("www.").split(".")
    sld = parts[-3] if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "ac") else (parts[-2] if len(parts) >= 2 else parts[0])
    labels = {re.sub(r"[^a-z0-9]", "", x) for x in {parts[0], sld}}
    compact = labels | {sld.replace("-", "") + parts[-1]}  # mistral + ai -> mistralai
    variants = [v for v in {full, core} if len(v) >= 3]
    if any(c in variants for c in compact):
        return 3
    best = 0
    for c in labels:
        for v in variants:
            if (c.startswith(v) and c[len(v):] in LABEL_SUFFIX) or (c.endswith(v) and c[:-len(v)] in LABEL_SUFFIX):
                best = max(best, 2)
            elif v in c:
                best = max(best, 1)
    return best


def _facts(html: str) -> dict:
    """Name-related facts of a homepage: title, site name, JSON-LD organisation names, h1, description, copyright line."""
    def first(rx):
        m = re.search(rx, html, re.I | re.S)
        return re.sub(r"<[^>]+>|\s+", " ", m.group(1)).strip() if m else ""
    names = []
    for blob in re.findall(r'<script[^>]+application/ld\+json[^>]*>(.*?)</script>', html, re.I | re.S):
        try:
            for o in (lambda d: d if isinstance(d, list) else [d])(json.loads(blob)):
                if isinstance(o, dict) and o.get("name") and str(o.get("@type", "")).lower() in ("organization", "corporation", "website", "localbusiness", "softwareapplication"):
                    names.append(str(o["name"]))
        except Exception:
            pass
    text = re.sub(r"<(script|style)[^>]*>.*?</\1>|<[^>]+>", " ", html, flags=re.I | re.S)[:20000]
    return {"title": first(r"<title[^>]*>(.*?)</title>"),
            "site_name": first(r'property=["\']og:site_name["\'][^>]*content=["\']([^"\']+)') or first(r'name=["\']application-name["\'][^>]*content=["\']([^"\']+)'),
            "ld_names": names, "h1": first(r"<h1[^>]*>(.*?)</h1>"),
            "desc": first(r'name=["\']description["\'][^>]*content=["\']([^"\']+)') or first(r'property=["\']og:description["\'][^>]*content=["\']([^"\']+)'),
            "copyright": first(r"(?:©|&copy;|copyright)\s*(?:\d{4}\s*[-–]?\s*\d{0,4})?\s*([^<\n|.]{2,60})"),
            "text": text}


def _page_points(f: dict, full: str, core: str) -> tuple[int, str]:
    variants = [v for v in {full, core} if len(v) >= 3]
    has = lambda t: bool(t) and any(v in norm(t) for v in variants)
    eq = lambda t: bool(t) and any(norm(t) == v or (norm(t).startswith(v) and norm(t)[len(v):] in LABEL_SUFFIX) for v in variants)
    pts, why = 0, []
    brand = [f["site_name"]] + f["ld_names"]
    if any(eq(b) for b in brand if b):
        pts, why = 3, ["site name"]
    elif any(has(b) for b in brand if b):
        pts, why = 2, ["site name contains it"]
    if has(f["title"]):
        pts, why = max(pts, 2), why + ["title"]
    seg = re.split(r"\s*[|\-\u2013\u2014:.,]\s*", (f["title"] or "").strip())[0]  # 'Amazon.com. Spend less' -> 'Amazon'
    if seg and norm(seg) in variants:
        pts, why = max(pts, 3), why + ["title is the name"]
    extra = sum(1 for t in (f["h1"], f["desc"], f["copyright"]) if has(t))
    pts += min(extra, 2)
    if extra:
        why.append("page text")
    if any(b for b in brand if b) and not any(has(b) for b in brand if b):
        pts -= 3  # the page calls itself something else
        why.append("DIFFERENT site name")
    return pts, ", ".join(why) or "name not on the page"


def _check_site(host: str, source: str, name: str, fetch: Fetcher, ai: bool = True, want: tuple = ()) -> Optional[tuple]:
    """-> (site, how, verified, score, page title) or None when the strict policy rejects the candidate.
    `want` = words of the user's hint (sector, product, country): a page that contains them scores higher."""
    full, core = _variants(name)
    grade = _domain_grade(host, full, core)
    html = None
    for url in (f"https://{host}", f"https://www.{host}"):
        try:
            html = fetch(url).decode("utf-8", "ignore")
            break
        except Exception:
            pass
    if html is None and grade >= 2:  # blocked for plain scripts (403): read it like a browser
        try:
            html = rendered_html(f"https://{host}") or None
        except Exception:
            html = None
    if html is None:  # homepage unreadable: only an exact domain match from a trusted source passes
        if grade == 3 and source in ("wikidata", "web search", "company site"):
            return f"https://{host}", f"{source}; domain equals the name, homepage unreadable", None, (9 if (not ai and host.endswith(".com")) else 5), ""
        return None
    f = _facts(html)
    pts, why = _page_points(f, full, core)
    hits = len(AI_WORDS.findall(" ".join([f["title"], f["desc"], f["h1"], f["text"][:6000]])))
    ai_pt = 1 if hits >= 3 else 0  # an AI / software / tech page is preferred over a same-named company from another field
    if ai and hits < 3:  # a page without any AI wording is accepted only when its title is exactly the company name (Google, Amazon ...)
        ai_pt = (-1 if "title is the name" in why else -2) if hits == 0 else 0
    page_text = (" ".join([f["title"], f["desc"], f["h1"], f["text"][:6000]])).lower()
    hint_pt = min(2, sum(1 for w in want if w in page_text))  # the user's hint words found on the page
    score = grade + pts + ai_pt + hint_pt
    ok = (grade >= 1 and pts >= 2 and score >= 5) or (source == "wikidata" and pts >= 2 and score >= 3)
    if not ok:
        return None
    return (f"https://{host}", f"{source}: score {score} (domain {grade}/3; {why}{'; tech page' if ai_pt > 0 else ''}{'; hint matches' if hint_pt else ''})",
            True, score, f["title"] or f["site_name"])


def homepage_matches(domain: str, name: str, fetch: Fetcher) -> Optional[bool]:
    """Kept for compatibility: does the homepage of `domain` pass the strict name check?  None = homepage unreadable."""
    r = _check_site(domain, "web search", name, fetch, ai=False)
    return None if (r and r[2] is None) else bool(r)


_SEARCH_FAILS = 0  # consecutive failed web searches in this batch; after 2 the search is skipped (blocked / rate-limited network)


def _web_search(q: str, max_results: int = 8) -> list[dict]:
    """Web search through several engines (one may be blocked while another works). -> [{'domain', 'url', 'title'}]"""
    try:
        from ddgs import DDGS
    except Exception:
        DDGS = None
    if DDGS is None:
        from search.ddgs_search import search_web
        return search_web(q, max_results=max_results)
    for backend in ("auto", "bing", "brave"):
        try:
            with DDGS(timeout=6) as d:
                res = list(d.text(q, max_results=max_results, backend=backend))
        except Exception:
            continue
        if res:
            return [{"url": r.get("href") or r.get("url", ""), "domain": domain_of(r.get("href") or r.get("url", "")), "title": r.get("title", "")} for r in res]
    return []


def _search_hosts(queries: list[str]) -> list[str]:
    """Candidate hosts from the results of these queries (social sites, directories and news sites are dropped)."""
    global _SEARCH_FAILS
    hosts: list[str] = []
    for q in queries:
        if _SEARCH_FAILS >= 2:
            break
        try:
            results = _web_search(q)
        except Exception:
            results = []
        _SEARCH_FAILS = 0 if results else _SEARCH_FAILS + 1
        for r in results or []:
            h = (r.get("domain") or domain_of(r.get("url", ""))).lower().removeprefix("www.")
            if h and not _blocked(h) and h not in hosts:
                hosts.append(h)
    return hosts


def _site_links(site: str, fetch: Fetcher) -> list[tuple[str, str]]:
    """Outgoing links of the company's OWN website (home, customers, partners, clients, case studies ...): (visible text + alt text, host).
    Customers and partners of small companies are usually named and linked there."""
    out, base = [], domain_of(site).removeprefix("www.")
    for path in ("", "/customers", "/partners", "/clients", "/case-studies", "/about", "/company", "/our-customers", "/ecosystem"):
        try:
            html = fetch(site.rstrip("/") + path).decode("utf-8", "ignore")
        except Exception:
            continue
        for m in re.finditer(r'<a\b[^>]*href=["\'](https?://[^"\']+)["\'][^>]*>(.*?)</a>', html, re.I | re.S):
            host = domain_of(m.group(1)).lower().removeprefix("www.")
            if not host or host == base or _blocked(host):
                continue
            label = re.sub(r"<[^>]+>", " ", m.group(2)) + " " + " ".join(re.findall(r'(?:alt|title|aria-label)=["\']([^"\']+)', m.group(0)))
            out.append((norm(label), host))
    return out


def _guess_hosts(name: str, ai: bool) -> list[str]:
    words = re.findall(r"[a-z0-9]+", name.lower())
    full, core = _variants(name)
    bases = []
    for b in (full, core, "-".join(words), "".join(words[:-1]) if len(words) > 2 else ""):
        if b and len(b) >= 3 and b not in bases:
            bases.append(b)
    tlds = ("ai", "com", "io", "co", "net", "org", "tech", "app", "dev", "cloud", "world", "in", "co.uk", "de", "eu", "systems") if ai else \
           ("com", "ai", "io", "co", "net", "org", "in", "co.uk", "de", "eu", "tech", "app", "cloud", "world")
    hosts = [f"{b}.{t}" for b in bases for t in tlds]
    hosts += [f"{p}{bases[0]}{q}.com" for p, q in (("get", ""), ("", "hq"), ("try", ""), ("", "app"), ("use", ""))] if bases else []
    return hosts[:44]


LAST_CANDIDATES: dict = {}  # name -> {"list": [{site, title, score, how}], "ambiguous": bool}  (shown in the Fix box)


def _rank(host: str, r: tuple, full: str, core: str, ai: bool) -> tuple:
    """Order of the candidates: (1) how closely the DOMAIN equals the name (zoho.com beats zohomail.com), (2) score + preferred ending."""
    tld = host.rsplit(".", 1)[-1]
    pref = {"ai": (1.0 if ai else 0.5), "io": 0.5, "com": (0.6 if ai else 1.0)}.get(tld, 0.0)
    return (_domain_grade(host, full, core), round(r[3] + pref - (0.4 if host.count(".") > 1 and not host.startswith("www.") else 0), 1))


def resolve_website(name: str, fetch: Fetcher, overrides: dict[str, str], ai: bool = True, hint: str = "", context: str = "",
                    site_links: Optional[list] = None) -> tuple[Optional[str], str, Optional[bool]]:
    """STEP 1 of every logo (and of the research step): the OFFICIAL website of a company, under the strict policy above.
    It LOOPS through rounds until one passes the strict check, so small (tier 3 / tier 4) companies are found too:
      0 your company_domains.json (trusted)       1 links on the main company's own website (its customers / partners page)
      2 Wikidata                                   3 web search: official website
      4 web search with your hint / the sector     5 web search: about / contact
      6 guessed domains (name variants x many endings)
    Inside a round ALL passing candidates are compared: the domain that equals the name wins over a longer look-alike
    (zoho.com over zohomail.com), a page that matches your hint wins over a same-named company from another field, and when
    two candidates are too close the choice is flagged (LAST_CANDIDATES) so you can pick the right one.
    -> (website, how, verified). verified True = domain and homepage match; None = domain equals the name but the homepage
    could not be read; (None, 'not found after: ...', None) = nothing passed, type the website (and a hint) in the Fix box."""
    import time
    if norm(name) in overrides:
        return overrides[norm(name)], "override", True
    full, core = _variants(name)
    want = tuple(sorted({w for w in re.findall(r"[a-z]{4,}", (hint or "").lower())}))
    tried: set = set()
    found: list = []  # (host, result tuple) of the current round

    def consider(hosts, source, prefilter=True):
        for host in hosts:
            if host in tried or len(tried) > 36:
                continue
            if prefilter and _domain_grade(host, full, core) < 1:
                continue  # an unrelated domain is never even opened
            tried.add(host)
            r = _check_site(host, source, name, fetch, ai, want)
            if r:
                found.append((host, r))

    def finish(label):
        pool = [(h, r) for h, r in found if _domain_grade(h, full, core) >= 2] or found  # a weak look-alike only if nothing closer passed
        ranked = sorted(pool, key=lambda hr: _rank(hr[0], hr[1], full, core, ai), reverse=True)
        top, second = ranked[0], (ranked[1] if len(ranked) > 1 else None)
        ambiguous = bool(second and _rank(second[0], second[1], full, core, ai)[0] == _rank(top[0], top[1], full, core, ai)[0]
                         and _rank(top[0], top[1], full, core, ai)[1] - _rank(second[0], second[1], full, core, ai)[1] < 1.5
                         and re.sub(r"\.[a-z.]+$", "", top[0]) != re.sub(r"\.[a-z.]+$", "", second[0]))  # same brand, other country ending is not a conflict
        LAST_CANDIDATES[name] = {"ambiguous": ambiguous, "list": [{"site": r[0], "title": r[4], "score": r[3], "how": r[1]} for _, r in ranked[:4]]}
        r = top[1]
        how = r[1].replace("web search:", "web search (" + label.replace("web search: ", "") + "):", 1) if label.startswith("web search") else r[1]
        return r[0], how, r[2]

    rounds = [
        ("company site links", lambda: consider([h for lab, h in (site_links or []) if (full in lab or core in lab)], "company site", prefilter=False)),
        ("Wikidata", lambda: (lambda wd: consider([domain_of(wd["website"]).removeprefix("www.")], "wikidata", prefilter=False) if wd and wd.get("website") else None)(wikidata_lookup(name, fetch))),
        ("web search: official website", lambda: consider(_search_hosts([f'"{name}" official website']), "web search")),
        ("web search: hint / sector", lambda: consider(_search_hosts([q for q in (f"{name} {hint}" if hint else "", f"{name} {context}" if context else "",
                                                                                   f"{name} AI company" if ai else f"{name} company homepage") if q]), "web search")),
        ("web search: about / contact", lambda: consider(_search_hosts([f"{name} about us", f"{name} contact"]), "web search")),
    ]
    done = []
    for label, run in rounds:
        done.append(label)
        found.clear()
        try:
            run()
        except Exception:
            pass
        if found:
            return finish(label)

    done.append("guessed domains")  # last resort: guessed domains, accepted only with a readable, matching homepage (45 s budget)
    found.clear()
    deadline = time.time() + 45
    for host in _guess_hosts(name, ai):
        if time.time() > deadline:
            break
        if host in tried:
            continue
        tried.add(host)
        r = _check_site(host, "guessed", name, fetch, ai, want)
        if r and r[2]:
            found.append((host, r))
            if _domain_grade(host, full, core) == 3:
                break
    if found:
        return finish("guessed domains")
    host = f"{full}.com"  # the .com exists but blocks plain scripts (e.g. amazon.com): accepted, flagged for review
    try:
        import socket
        for u in (f"https://{host}", f"https://www.{host}"):
            try:
                fetch(u)
                raise LookupError("readable page that failed the name check stays rejected")
            except LookupError:
                raise
            except Exception:
                pass
        socket.gethostbyname(host)
        return f"https://{host}", "guessed .com; domain equals the name, homepage unreadable", None
    except Exception:
        pass
    return None, "not found after: " + ", ".join(done) + " - type the website (and a hint) in the Fix box", None


# ------------------------------------------------------------------ batch run
def run_batch(schema_path, out_path, logo_dir="logos", company_website=None, domains_file=None,
              max_per_row=4, refresh=False, fetch: Fetcher = http_get, log=print, browser=True, debug=False) -> list[dict]:
    schema_path, out_path, logo_dir = Path(schema_path), Path(out_path), Path(logo_dir)
    ok, why = check_web(fetch) if fetch is http_get else (True, "")
    if not ok:
        raise RuntimeError(f"cannot fetch logos from the official websites: {why}")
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

    # ---- resolve websites (parallel; each distinct name once)
    names = {s["entry"]["name"] for s in slots if not s["entry"].get("website") and not s["entry"].get("logo_url") and not s["entry"].get("logo_path")}
    # partners and customers can be ANY company (Google, Amazon, a bank ...): only the company itself and its competitors must look like AI / tech
    ai_names = {n for n in names if all(sl["row"] in ("company_logo", "competitors") for sl in slots if sl["entry"]["name"] == n)}
    global _SEARCH_FAILS
    _SEARCH_FAILS = 0
    sites_file = cache / "websites.json"  # step 1 results are remembered, so a re-run uses the same websites
    known = json.load(open(sites_file, encoding="utf-8")) if sites_file.exists() else {}
    cand_file = cache / "candidates.json"
    LAST_CANDIDATES.update(json.load(open(cand_file, encoding="utf-8")) if cand_file.exists() else {})
    hint_of = {sl["entry"]["name"]: sl["entry"].get("hint", "") for sl in slots if sl["entry"].get("hint")}
    vm_c, vm_k = _find(schema, ("vertical_market",))
    context = " ".join(str((vm_c or {}).get(vm_k) or "").replace(",", " ").split()[:6])  # sector words of the main company
    todo = sorted(n for n in names if norm(n) not in known or n in hint_of)
    why_not: dict = {}  # name -> the rounds that were tried (shown instead of a bare "not found")

    def resolve(n, links=None):
        return resolve_website(n, fetch, overrides, ai=n in ai_names, hint=hint_of.get(n, ""), context=context, site_links=links)

    company_site = own_site
    if own_name in todo and not own_site:  # the main company first: its own pages name the customers and partners
        r = resolve(own_name)
        if r[0]:
            known[norm(own_name)] = list(r)
            company_site = r[0]
        else:
            why_not[own_name] = r[1]
        todo.remove(own_name)
    elif not company_site and norm(own_name) in known:
        company_site = known[norm(own_name)][0]
    links = _site_links(company_site, fetch) if company_site else []
    with ThreadPoolExecutor(max_workers=3) as pool:
        for n, r in zip(todo, pool.map(lambda n: resolve(n, links), todo)):
            if r[0]:
                known[norm(n)] = list(r)
            else:
                why_not[n] = r[1]
    cache.mkdir(parents=True, exist_ok=True)
    json.dump(LAST_CANDIDATES, open(cand_file, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
    json.dump(known, open(sites_file, "w", encoding="utf-8"), indent=1)
    resolved = {n: (tuple(known[norm(n)]) if norm(n) in known else (None, why_not.get(n, "not found"), None)) for n in names}
    log("STEP 1 - official websites")
    for n in sorted(names):
        w, how, ver = resolved[n]
        log(f"  {n:<24}{w or '-':<34}({how}{'' if ver is not None else ', CHECK: homepage could not be read'})")
    log("STEP 2 - logos from those websites")

    # ---- fetch logos
    report, by_name = [], {}
    for s in slots:
        e = s["entry"]
        how, verified = ("given in schema", None) if (e.get("website") or e.get("logo_url") or e.get("logo_path")) else (None, None)
        if how is None:
            e["website"], how, verified = resolved.get(e["name"], (None, "not found", None))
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
               "website": e.get("website"), "website_from": how, "website_verified": verified, "logo_file": None, "note": "",
               "candidates": (LAST_CANDIDATES.get(e["name"]) or {}).get("list", []), "ambiguous": (LAST_CANDIDATES.get(e["name"]) or {}).get("ambiguous", False)}
        if png:
            dest = logo_dir / f"{slug(e['name'])}.png"
            shutil.copyfile(png, dest)
            side = max(Image.open(dest).size)
            e["logo_path"] = os.path.relpath(dest, out_path.parent).replace("\\", "/")
            row["logo_file"] = str(dest)
            src = next((m for m in msgs if m.startswith("logo for")), "")
            row["note"] = ("LOW-RES - " if side < GOOD_SIDE else "") + (src.split(" from ", 1)[1] if " from " in src else "cached")
            if "Wikimedia" in row["note"] or "not from the company site" in row["note"]:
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
    ap.add_argument("--debug", action="store_true", help="print every candidate image and why it was taken or rejected")
    ap.add_argument("--browser", action="store_true", help="read the page after JavaScript ran (needs crawl4ai) for sites that build the header in the browser")
    ap.add_argument("--name", default="")
    ap.add_argument("--website", default="")
    ap.add_argument("--logo-url", default="")
    ap.add_argument("--out-dir", default=".logo_cache")
    a = ap.parse_args()
    if a.schema:
        out = a.out or str(Path(a.schema).with_name(Path(a.schema).stem + "_with_logos.json"))
        rep = run_batch(a.schema, out, a.logo_dir, a.company_website, a.domains, a.max_per_row, a.refresh, browser=a.browser, debug=a.debug)
        sys.exit(0 if all(r["logo_file"] for r in rep) else 1)
    show = print if a.debug else (lambda m: print(m) if not m.startswith("  ") else None)
    print(get_logo({"name": a.name, "website": a.website, "logo_url": a.logo_url}, a.out_dir, log=show, browser=a.browser))
