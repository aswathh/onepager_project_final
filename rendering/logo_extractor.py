# ============================================================
# FILE: pptx_generation/logo_extractor.py
# PURPOSE:
#   Extract company, GTM partner, customer and competitor logos.
#
#   PIPELINE (identical for the company and every partner,
#   customer and competitor):
#
#     1. Find the OFFICIAL WEBSITE of the organisation
#          a. website already present in the JSON
#          b. manual override  (company_domains.json)
#          c. website cache    (logo_assets/.cache/websites.json)
#          d. Wikidata         (official-website property P856)
#          e. Web search       (DuckDuckGo, result must be validated)
#          f. Validated domain guess (name.com / .io / .ai / .co)
#
#     2. Fetch the CORRECT LOGO from that official website
#          - JSON-LD Organization logo
#          - header / nav logo (home-link image or inline SVG)
#          - images whose alt/class/file name carries the brand
#          - apple-touch-icon, favicon, og:image, Google favicon
#          Candidates are scored; logos that sit inside
#          "customers / partners / clients / testimonials"
#          sections are ignored so that we never pick up
#          somebody else's logo from the homepage.
#
#   Logos are saved into category-specific folders and a
#   separate JSON with the logo paths is written.
#   The original final one-pager JSON is never modified.
#
# DEPENDENCIES:
#   pip install requests beautifulsoup4 pillow cairosvg
#   (cairosvg is optional but needed for SVG logos)
# ============================================================

from __future__ import annotations

import argparse
import base64
import hashlib
import json
import os
import re
import shutil
import time

from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urljoin, urlparse

import requests

from bs4 import BeautifulSoup

from PIL import Image, ImageChops


# ============================================================
# CONFIGURATION
# ============================================================

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0 Safari/537.36"
)

MAX_BYTES = 6_000_000

MIN_SIDE = 24            # minimum side for real logos
ICON_MIN_SIDE = 32       # minimum side for favicon-type fallbacks
MAX_ASPECT_RATIO = 10.0  # reject extreme banners / strips

REQUEST_TIMEOUT = 15

MAX_CANDIDATES_TO_TRY = 14

SEARCH_DELAY_SECONDS = 0.6   # politeness delay for web search

GUESS_TLDS = [".com", ".io", ".ai", ".co"]

WIKIDATA_API = "https://www.wikidata.org/w/api.php"


# ============================================================
# LOGO FOLDER STRUCTURE
# ============================================================

LOGO_SUBFOLDERS = {
    "company_logo": "company",
    "gtm_partners": "gtm_partners",
    "key_customers": "customers",
    "competitors": "competitors",
}


# ============================================================
# JSON FIELD MAPPING
# ============================================================

ROWS = {
    "gtm_partners": [
        "gtm_partners",
        "gtm_partner",
        "partners",
    ],

    "key_customers": [
        "key_customers",
        "customers",
    ],

    "competitors": [
        "competitors",
        "main_competitors",
    ],
}


ROW_LABELS = {
    "company_logo": "Company",
    "gtm_partners": "GTM Partners",
    "key_customers": "Key Customers",
    "competitors": "Main Competitors",
}


NAME_KEYS = [
    "company_name",
    "name",
]


WEBSITE_KEYS = [
    "website",
    "company_website",
    "official_website",
    "website_url",
    "url",
]


NOT_A_NAME = {
    "",
    "none",
    "n/a",
    "na",
    "null",
    "unknown",
    "not available",
    "not specified",
    "etc",
    "others",
}


# Trailing legal suffixes that are removed when searching/matching.
LEGAL_SUFFIXES = {
    "inc", "incorporated", "llc", "ltd", "limited", "corp",
    "corporation", "plc", "gmbh", "ag", "sa", "pvt", "pte",
    "lp", "llp", "co",
}


# Domains that are never an organisation's own official website.
BLOCKED_DOMAINS = (
    "wikipedia.org", "wikidata.org", "linkedin.com", "facebook.com",
    "twitter.com", "x.com", "instagram.com", "youtube.com",
    "crunchbase.com", "bloomberg.com", "reuters.com", "forbes.com",
    "glassdoor.com", "indeed.com", "zoominfo.com", "dnb.com",
    "pitchbook.com", "g2.com", "capterra.com", "trustpilot.com",
    "gartner.com", "owler.com", "tracxn.com", "craft.co",
    "rocketreach.co", "apollo.io", "cbinsights.com", "yelp.com",
    "amazon.com", "play.google.com", "apps.apple.com",
    "github.com", "medium.com", "reddit.com", "quora.com",
    "duckduckgo.com", "google.com", "bing.com", "yahoo.com",
)


# Words in an image URL that mean "this is not a company logo".
BAD_LOGO_HINTS = (
    "sprite", "facebook", "twitter", "linkedin", "instagram",
    "youtube", "pinterest", "whatsapp", "tiktok", "payment",
    "visa", "mastercard", "paypal", "badge", "trustpilot",
    "capterra", "appstore", "app-store", "google-play",
    "googleplay", "play-store", "avatar", "gravatar",
    "placeholder", "pixel", "tracking", "1x1", "spacer",
)


# Page sections whose logos belong to OTHER companies.
NOISE_RE = re.compile(
    r"customer|client|partner|testimonial|trusted|carousel|"
    r"slider|marquee|sponsor|integration|case-?stud|"
    r"as-?seen|featured-?in|logo-?(grid|strip|wall|cloud)|"
    r"(?<![a-z])press(?![a-z])|(?<![a-z])reviews?(?![a-z])|"
    r"(?<![a-z])awards?(?![a-z])",
    re.I,
)

HEADER_RE = re.compile(
    r"header|navbar|nav-bar|masthead|topbar|top-bar|"
    r"site-head|main-nav|navigation",
    re.I,
)

SITE_LOGO_RE = re.compile(
    r"site-?logo|custom-?logo|brand|navbar|header|"
    r"main-?logo|logo-?main|logo-?default|logo-?primary",
    re.I,
)

HOME_PATH_RE = re.compile(
    r"^/?([a-z]{2}([-_][a-z]{2})?/?)?(index\.(html?|php))?$",
    re.I,
)


# ============================================================
# BASIC HELPERS
# ============================================================

def log(message: str) -> None:
    """Print a progress message."""

    print(message)


def slug(text: str) -> str:
    """Convert a name into a safe filename."""

    text = str(text or "").strip().lower()

    text = re.sub(r"[^a-z0-9]+", "_", text)

    text = text.strip("_")

    return text or "unknown_logo"


def normalise_name(text: str) -> str:
    """Normalise a name for comparison."""

    text = str(text or "").lower()

    return re.sub(r"[^a-z0-9]", "", text)


def strip_legal_suffix(name: str) -> str:
    """
    Remove bracketed notes and trailing legal suffixes.

    "Acme Technologies Pvt. Ltd. (formerly Foo)"
        -> "Acme Technologies"
    """

    text = re.sub(r"\(.*?\)", " ", str(name or ""))

    tokens = re.sub(r"[.,]", " ", text).split()

    while len(tokens) > 1 and tokens[-1].lower() in LEGAL_SUFFIXES:
        tokens.pop()

    return " ".join(tokens).strip()


def clean_name(value) -> str | None:
    """Remove empty or invalid organisation names."""

    if value is None:
        return None

    name = str(value).strip()

    if name.lower() in NOT_A_NAME:
        return None

    return name


def domain_of(url: str) -> str:
    """Extract the domain (without www.) from a website URL."""

    if not url:
        return ""

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    host = urlparse(url).netloc.lower()

    if host.startswith("www."):
        host = host[4:]

    return host


def normalise_url(url: str | None) -> str | None:
    """Ensure that a URL has a valid scheme."""

    if not url:
        return None

    url = str(url).strip()

    if not url:
        return None

    if url.startswith("//"):
        url = "https:" + url

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    return url.rstrip("/")


def site_root(url: str) -> str:
    """Return scheme + host of a URL (the homepage)."""

    parsed = urlparse(url)

    return f"{parsed.scheme}://{parsed.netloc}"


def is_blocked_domain(url: str) -> bool:
    """True for search engines, directories, social sites, etc."""

    domain = domain_of(url)

    return any(
        domain == blocked or domain.endswith("." + blocked)
        for blocked in BLOCKED_DOMAINS
    )


def file_hash(value: str) -> str:
    """Generate a SHA-256 hash for cache filenames."""

    return hashlib.sha256(value.encode("utf-8")).hexdigest()


# ============================================================
# HTTP REQUEST
# ============================================================

def http_get_ex(
    url: str,
    timeout: int = REQUEST_TIMEOUT
) -> tuple[bytes | None, str]:
    """
    Download content from a URL.

    Returns (content, final_url_after_redirects).
    Download size is limited to MAX_BYTES.
    """

    try:
        response = requests.get(
            url,
            headers={
                "User-Agent": USER_AGENT,
                "Accept-Language": "en-US,en;q=0.9",
            },
            timeout=timeout,
            stream=True,
            allow_redirects=True,
        )

        response.raise_for_status()

        content = bytearray()

        for chunk in response.iter_content(chunk_size=8192):

            if not chunk:
                continue

            content.extend(chunk)

            if len(content) > MAX_BYTES:
                log(f"  Skipped oversized file: {url}")
                return None, url

        return bytes(content), response.url

    except Exception as exc:
        log(f"  Request failed: {url} ({exc})")
        return None, url


def http_get(
    url: str,
    timeout: int = REQUEST_TIMEOUT
) -> bytes | None:
    """Download content from a URL (bytes only)."""

    data, _ = http_get_ex(url, timeout=timeout)

    return data


def fetch_page(url: str, fetch=http_get) -> tuple[bytes | None, str]:
    """
    Fetch an HTML page and return (html, final_url).

    The final URL (after redirects) is needed to resolve
    relative logo URLs correctly. Falls back from https to http
    for old websites.
    """

    def attempt(target: str) -> tuple[bytes | None, str]:

        if fetch is http_get:
            data, final = http_get_ex(target)
            return data, final or target

        return fetch(target), target

    data, final = attempt(url)

    if not data and url.startswith("https://"):
        data, final = attempt("http://" + url[len("https://"):])

    return data, final


def decode_data_uri(uri: str) -> bytes | None:
    """Decode a data: URI into bytes."""

    try:
        header, payload = uri.split(",", 1)

        if ";base64" in header:
            return base64.b64decode(payload)

        return unquote(payload).encode("utf-8")

    except Exception:
        return None


# ============================================================
# SVG CONVERSION
# ============================================================

_SVG_WARNED = False


def svg_to_png(data: bytes) -> bytes | None:
    """
    Convert SVG image data into PNG format.

    Requires CairoSVG (pip install cairosvg).
    """

    global _SVG_WARNED

    try:
        import cairosvg

        return cairosvg.svg2png(
            bytestring=data,
            output_width=800,
        )

    except ImportError:

        if not _SVG_WARNED:
            log(
                "  CairoSVG is not installed - SVG logos are "
                "skipped. Install with: pip install cairosvg"
            )
            _SVG_WARNED = True

        return None

    except Exception as exc:
        log(f"  SVG conversion failed: {exc}")
        return None


# ============================================================
# IMAGE PROCESSING
# ============================================================

def trim_image(image: Image.Image) -> Image.Image:
    """
    Remove unnecessary margins around a logo.

    Transparent margins are removed first.
    A uniform opaque background margin is then trimmed.
    """

    image = image.convert("RGBA")

    alpha_bbox = image.getchannel("A").getbbox()

    if alpha_bbox:
        image = image.crop(alpha_bbox)

    corner = image.getpixel((0, 0))

    # Only trim when the background colour is opaque.
    if corner[3] > 0:

        background = Image.new("RGBA", image.size, corner)

        bbox = ImageChops.difference(image, background).getbbox()

        if bbox:
            image = image.crop(bbox)

    return image


def normalise_image(
    data: bytes,
    min_side: int = MIN_SIDE
) -> Image.Image | None:
    """
    Convert raw bytes into a clean, trimmed RGBA image.

    Supports raster formats and SVG. Rejects tiny images,
    extreme banners and blank images.
    """

    if not data:
        return None

    try:

        head = data[:4096].lower()

        if b"<svg" in head:

            converted = svg_to_png(data)

            if converted is None:
                return None

            data = converted

        image = Image.open(BytesIO(data))

        image.load()

        image = image.convert("RGBA")

        if image.width < min_side or image.height < min_side:
            return None

        image = trim_image(image)

        if image.width < min_side or image.height < min_side:
            return None

        ratio = max(image.width / image.height,
                    image.height / image.width)

        if ratio > MAX_ASPECT_RATIO:
            return None

        # Reject blank / single-colour images.
        extrema = image.convert("RGB").getextrema()

        if all(low == high for low, high in extrema) \
                and image.getchannel("A").getextrema()[0] == 255:
            return None

        return image

    except Exception as exc:
        log(f"  Image processing failed: {exc}")
        return None


def save_normalised_image(
    image: Image.Image,
    destination: Path
) -> Path:
    """Save a normalised image as PNG."""

    destination.parent.mkdir(parents=True, exist_ok=True)

    image.save(destination, format="PNG", optimize=True)

    return destination


# ============================================================
# JSON-LD LOGO EXTRACTION
# ============================================================

def extract_jsonld_logos(soup) -> list[str]:
    """
    Extract logo URLs from JSON-LD structured data.

    Many company websites publish their official logo
    through schema.org Organization markup.
    """

    results: list[str] = []

    scripts = soup.find_all("script", type="application/ld+json")

    def inspect(item):

        if isinstance(item, dict):

            logo = item.get("logo")

            if isinstance(logo, str):
                results.append(logo)

            elif isinstance(logo, dict):

                for key in ("url", "contentUrl"):
                    if isinstance(logo.get(key), str):
                        results.append(logo[key])

            elif isinstance(logo, list):

                for entry in logo:
                    if isinstance(entry, str):
                        results.append(entry)
                    elif isinstance(entry, dict):
                        for key in ("url", "contentUrl"):
                            if isinstance(entry.get(key), str):
                                results.append(entry[key])

            for value in item.values():
                inspect(value)

        elif isinstance(item, list):

            for value in item:
                inspect(value)

    for script in scripts:

        try:
            data = json.loads(script.string or script.get_text())
        except Exception:
            continue

        inspect(data)

    return results


# ============================================================
# HTML HELPERS FOR LOGO DISCOVERY
# ============================================================

def attr_text(tag) -> str:
    """Join class / id / aria-label of a tag into one string."""

    classes = tag.get("class", [])

    if isinstance(classes, list):
        classes = " ".join(classes)

    return " ".join([
        str(classes or ""),
        str(tag.get("id", "") or ""),
        str(tag.get("aria-label", "") or ""),
    ])


def ancestors(tag, depth: int = 8):
    """Yield up to `depth` parent tags."""

    node = tag.parent
    count = 0

    while node is not None and count < depth:

        if getattr(node, "name", None):
            yield node

        node = node.parent
        count += 1


def in_noise_section(tag) -> bool:
    """True if the tag sits inside a customers/partners/etc. block."""

    for parent in ancestors(tag):

        if NOISE_RE.search(attr_text(parent)):
            return True

    return False


def in_header_section(tag) -> bool:
    """True if the tag sits inside a header / navigation block."""

    for parent in ancestors(tag):

        if parent.name in ("header", "nav"):
            return True

        if HEADER_RE.search(attr_text(parent)):
            return True

    return False


def links_home(anchor, base_url: str) -> bool:
    """True if an <a> tag points to the site's homepage."""

    if anchor is None:
        return False

    href = (anchor.get("href") or "").strip()

    if href in ("", "#", "/", "./"):
        return True

    parsed = urlparse(urljoin(base_url, href))

    root = urlparse(base_url)

    if domain_of(parsed.netloc) != domain_of(root.netloc):
        return False

    return bool(HOME_PATH_RE.match(parsed.path or "/"))


def closest_anchor(tag):
    """Return the nearest enclosing <a> tag, if any."""

    for parent in ancestors(tag, depth=4):

        if parent.name == "a":
            return parent

    return None


def pick_image_source(img) -> str | None:
    """Return the best usable image URL of an <img> tag."""

    for attribute in (
        "src",
        "data-src",
        "data-lazy-src",
        "data-original",
    ):

        value = (img.get(attribute) or "").strip()

        if not value:
            continue

        # Skip lazy-load placeholders.
        if value.startswith("data:image/gif"):
            continue

        return value

    srcset = (img.get("srcset") or img.get("data-srcset") or "").strip()

    if srcset:

        parts = [p.strip().split(" ")[0] for p in srcset.split(",")]

        parts = [p for p in parts if p]

        if parts:
            return parts[-1]   # usually the largest

    return None


def icon_size_bonus(link) -> int:
    """Small score bonus for larger declared icon sizes."""

    sizes = str(link.get("sizes", "") or "").lower()

    match = re.search(r"(\d+)x\d+", sizes)

    if match:
        return min(int(match.group(1)) // 64, 5)

    if str(link.get("href", "")).lower().endswith(".svg"):
        return 5

    return 0


# ============================================================
# LOGO CANDIDATE DISCOVERY
# ============================================================

def find_logo_candidates(
    website: str,
    name: str,
    fetch=http_get
) -> list[dict]:
    """
    Find and rank possible logo images on an official website.

    Score guide (higher is better):

      100  JSON-LD Organization logo
       90+ header/nav logo (home-link image or logo-named image)
       92  inline <svg> logo inside the header
       75  image with logo + brand name in alt/class/file name
       65  image with site-logo / brand / navbar class
       60  home-link image carrying the brand name
       50  og:image whose URL says "logo"
       35  apple-touch-icon
       30  <link rel="icon">
       22  og:image
       15  other image containing "logo"
       12  /favicon.ico
        5  Google favicon service (last resort)

    Logos inside customer / partner / testimonial sections
    are ignored.
    """

    website = normalise_url(website)

    if not website:
        return []

    root = site_root(website)

    candidates: dict[str, dict] = {}

    def add(value, score, source, data=None):

        if not value:
            return

        value = str(value).strip()

        if not value or value.startswith(("javascript:", "#")):
            return

        if value.startswith("data:"):
            url = value

        else:
            url = urljoin(base_url + "/", value)

        lowered = url.lower()

        if not url.startswith("data:") and any(
            hint in lowered for hint in BAD_LOGO_HINTS
        ):
            return

        existing = candidates.get(url)

        if existing and existing["score"] >= score:
            return

        candidates[url] = {
            "url": url,
            "score": score,
            "source": source,
            "data": data,
        }

    html, final_url = fetch_page(root, fetch)

    base_url = final_url or root

    name_key = normalise_name(strip_legal_suffix(name))

    soup = None

    if html:

        try:
            soup = BeautifulSoup(html, "html.parser")
        except Exception:
            soup = None

    if soup is not None:

        base_tag = soup.find("base", href=True)

        if base_tag:
            base_url = urljoin(base_url, base_tag["href"])

        # ----------------------------------------------------
        # 1. JSON-LD logos
        # ----------------------------------------------------

        for logo in extract_jsonld_logos(soup):
            add(logo, 100, "json-ld")

        # ----------------------------------------------------
        # 2. Inline SVG logos in the header
        # ----------------------------------------------------

        svg_count = 0

        for svg in soup.find_all("svg"):

            if svg_count >= 3:
                break

            text = attr_text(svg)

            anchor = closest_anchor(svg)

            looks_like_logo = (
                "logo" in text.lower()
                or (anchor is not None
                    and links_home(anchor, base_url)
                    and in_header_section(svg))
            )

            if not looks_like_logo or in_noise_section(svg):
                continue

            markup = str(svg)

            if len(markup) > 500_000 or "<path" not in markup \
                    and "<g" not in markup and "<image" not in markup:
                continue

            if "xmlns=" not in markup[:300]:
                markup = markup.replace(
                    "<svg",
                    '<svg xmlns="http://www.w3.org/2000/svg"',
                    1,
                )

            svg_count += 1

            add(
                f"inline-svg:{svg_count}",
                92,
                "inline-svg",
                data=markup.encode("utf-8"),
            )

        # ----------------------------------------------------
        # 3. <img> logos
        # ----------------------------------------------------

        for img in soup.find_all("img"):

            src = pick_image_source(img)

            if not src:
                continue

            description = " ".join([
                str(img.get("alt", "") or ""),
                attr_text(img),
                str(img.get("title", "") or ""),
                src,
            ]).lower()

            has_logo = "logo" in description

            name_in_desc = bool(
                name_key and name_key in normalise_name(description)
            )

            anchor = closest_anchor(img)

            home_link = links_home(anchor, base_url) if anchor else False

            if in_noise_section(img):
                continue

            in_header = in_header_section(img)

            score = None

            if in_header and (has_logo or home_link or name_in_desc):

                score = 90

                if home_link:
                    score += 5

                if name_in_desc:
                    score += 3

            elif has_logo and name_in_desc:
                score = 75

            elif has_logo and SITE_LOGO_RE.search(description):
                score = 65

            elif home_link and name_in_desc:
                score = 60

            elif has_logo:
                score = 15

            if score is None:
                continue

            if src.lower().split("?")[0].endswith(".svg"):
                score += 2

            add(src, score, "img")

        # ----------------------------------------------------
        # 4. Icons and social-preview image
        # ----------------------------------------------------

        for link in soup.find_all("link"):

            rel = link.get("rel", [])

            if isinstance(rel, str):
                rel = [rel]

            rel_text = " ".join(rel).lower()

            href = link.get("href")

            if not href:
                continue

            if "apple-touch-icon" in rel_text:
                add(href, 35 + icon_size_bonus(link), "apple-touch-icon")

            elif "icon" in rel_text and "mask-icon" not in rel_text:
                add(href, 30 + icon_size_bonus(link), "favicon")

        for meta in soup.find_all("meta"):

            prop = (
                meta.get("property") or meta.get("name") or ""
            ).lower()

            if prop in ("og:image", "twitter:image"):

                content = meta.get("content") or ""

                score = 50 if "logo" in content.lower() else 22

                add(content, score, "og:image")

    # --------------------------------------------------------
    # 5. Standard fallbacks (work even if the homepage failed)
    # --------------------------------------------------------

    add("/favicon.ico", 12, "favicon.ico")

    add(
        "https://www.google.com/s2/favicons?domain="
        f"{domain_of(root)}&sz=256",
        5,
        "google-favicon",
    )

    ranked = sorted(
        candidates.values(),
        key=lambda item: item["score"],
        reverse=True,
    )

    return ranked


# ============================================================
# LOGO DOWNLOAD AND CACHE
# ============================================================

def get_logo(
    entry,
    cache_dir: Path,
    base_dir: Path,
    fetch=http_get,
    refresh: bool = False
) -> tuple[Path | None, str | None]:
    """
    Get a logo for one company or organisation.

    Entry format (dictionary):
        {
            "name": "Company Name",
            "website": "https://example.com",   # official website
            "logo_url": "https://example.com/logo.png",   # optional
            "logo_path": "logos/company.png"               # optional
        }

    Returns:
        (path_to_cached_png, description_of_source)
        or (None, None)
    """

    if isinstance(entry, str):
        entry = {"name": entry}

    if not isinstance(entry, dict):
        return None, None

    name = clean_name(entry.get("name") or entry.get("company_name"))

    if not name:
        return None, None

    cache_dir.mkdir(parents=True, exist_ok=True)

    # --------------------------------------------------------
    # 1. Local logo path supplied in the JSON
    # --------------------------------------------------------

    local_logo = entry.get("logo_path")

    if local_logo:

        local_path = Path(local_logo)

        if not local_path.is_absolute():
            local_path = base_dir / local_path

        if local_path.exists():

            try:

                image = Image.open(local_path)

                image.load()

                image = trim_image(image)

                destination = cache_dir / f"{slug(name)}_local.png"

                return (
                    save_normalised_image(image, destination),
                    "local file",
                )

            except Exception as exc:

                log(f"  Local logo could not be read: "
                    f"{local_path} ({exc})")

    # --------------------------------------------------------
    # 2. Cache lookup
    # --------------------------------------------------------

    website = normalise_url(
        entry.get("website")
        or entry.get("company_website")
        or entry.get("official_website")
        or entry.get("website_url")
    )

    logo_url = entry.get("logo_url")

    cache_key = file_hash(str(logo_url or website or name))

    cached_file = cache_dir / f"{cache_key}.png"

    if cached_file.exists() and not refresh:
        return cached_file, "cache"

    # --------------------------------------------------------
    # 3. Direct logo URL supplied in the JSON
    # --------------------------------------------------------

    if logo_url:

        data = fetch(logo_url)

        image = normalise_image(data) if data else None

        if image:

            return (
                save_normalised_image(image, cached_file),
                logo_url,
            )

    # --------------------------------------------------------
    # 4. Discover the logo on the OFFICIAL website
    # --------------------------------------------------------

    if not website:

        log(f"  No official website available for {name}")

        return None, None

    candidates = find_logo_candidates(website, name, fetch=fetch)

    for candidate in candidates[:MAX_CANDIDATES_TO_TRY]:

        if candidate.get("data"):
            data = candidate["data"]

        elif candidate["url"].startswith("data:"):
            data = decode_data_uri(candidate["url"])

        else:
            data = fetch(candidate["url"])

        if not data:
            continue

        min_side = (
            MIN_SIDE if candidate["score"] >= 40 else ICON_MIN_SIDE
        )

        image = normalise_image(data, min_side=min_side)

        if image:

            description = (
                f"{candidate['source']} "
                f"(score {candidate['score']}): "
                f"{candidate['url'][:120]}"
            )

            log(f"  Logo found: {description}")

            return (
                save_normalised_image(image, cached_file),
                description,
            )

    log(f"  No usable logo found for {name}")

    return None, None


# ============================================================
# JSON FIELD HELPERS
# ============================================================

def find_field(data: dict, keys: list[str]):
    """
    Find a field at the top level or one level inside
    a nested dictionary.
    """

    if not isinstance(data, dict):
        return None

    for key in keys:

        if key in data and data[key] is not None:
            return data[key]

    for value in data.values():

        if isinstance(value, dict):

            for key in keys:

                if key in value and value[key] is not None:
                    return value[key]

    return None


def split_entries(value) -> list:
    """
    Convert JSON values into a list of organisation entries.

    Supported:
      - None
      - String ("A, B; C")
      - List of strings
      - List of dictionaries
      - Single dictionary

    Duplicate names are removed while preserving order.
    """

    if value is None:
        return []

    if isinstance(value, list):
        entries = value

    elif isinstance(value, dict):
        entries = [value]

    elif isinstance(value, str):

        value = value.strip()

        if not value or value.lower() in NOT_A_NAME:
            return []

        entries = re.split(r"[,;\n]+", value)

    else:
        return []

    results = []

    seen = set()

    for item in entries:

        if isinstance(item, dict):

            name = clean_name(
                item.get("name") or item.get("company_name")
            )

            if not name:
                continue

            key = normalise_name(name)

            if key in seen:
                continue

            seen.add(key)

            cleaned = dict(item)

            cleaned["name"] = name

            results.append(cleaned)

        else:

            name = clean_name(item)

            if not name:
                continue

            key = normalise_name(name)

            if key in seen:
                continue

            seen.add(key)

            results.append({"name": name})

    return results


# ============================================================
# WEBSITE OVERRIDES AND CACHE
# ============================================================

def load_json_dict(path: Path | None) -> dict:
    """Read a JSON object from disk (empty dict on any problem)."""

    if not path or not path.exists():
        return {}

    try:

        with open(path, "r", encoding="utf-8") as file:
            data = json.load(file)

        return data if isinstance(data, dict) else {}

    except Exception as exc:

        log(f"Could not read {path}: {exc}")

        return {}


def load_domain_overrides(path: Path | None) -> dict:
    """
    Read manually verified official website mappings.

    Example company_domains.json:

    {
        "Company A": "https://www.companya.com",
        "Partner A": "https://www.partnera.com"
    }
    """

    return load_json_dict(path)


def get_override_website(name: str, overrides: dict) -> str | None:
    """Find a manually supplied website for an organisation."""

    target = normalise_name(name)

    target_clean = normalise_name(strip_legal_suffix(name))

    for key, value in overrides.items():

        key_norm = normalise_name(key)

        if key_norm not in (target, target_clean):
            continue

        if isinstance(value, dict):
            value = value.get("website") or value.get("url")

        if isinstance(value, str):
            return normalise_url(value)

    return None


def save_website_cache(path: Path, cache: dict) -> None:
    """Persist discovered websites so reruns are consistent."""

    try:

        path.parent.mkdir(parents=True, exist_ok=True)

        with open(path, "w", encoding="utf-8") as file:
            json.dump(cache, file, indent=2, ensure_ascii=False)

    except Exception as exc:

        log(f"Could not save website cache: {exc}")


# ============================================================
# HOMEPAGE VALIDATION
# ============================================================

def homepage_matches(
    name: str,
    website: str,
    fetch=http_get,
    strict: bool = False
) -> bool:
    """
    Check that a website really belongs to the named organisation.

    Lenient mode (default):
      - domain contains the name (or vice versa), OR
      - name appears in page title / site name / meta description.

    Strict mode (used for guessed domains):
      - name must appear in the page title / site name / og:title.
    """

    company = normalise_name(strip_legal_suffix(name))

    if not company:
        return False

    label = normalise_name(domain_of(website).split(".")[0])

    if not strict:

        if company in label:
            return True

        if len(label) >= 4 and label in company:
            return True

    html, _ = fetch_page(website, fetch)

    if not html:
        return False

    try:

        soup = BeautifulSoup(html, "html.parser")

        parts = []

        if soup.title:
            parts.append(soup.title.get_text(" ", strip=True))

        for key in ("og:site_name", "og:title", "application-name"):

            meta = (
                soup.find("meta", attrs={"property": key})
                or soup.find("meta", attrs={"name": key})
            )

            if meta and meta.get("content"):
                parts.append(meta["content"])

        identity = normalise_name(" ".join(parts))

        if company in identity:
            return True

        if not strict:

            meta = soup.find("meta", attrs={"name": "description"})

            if meta and company in normalise_name(
                meta.get("content", "")
            ):
                return True

        return False

    except Exception:
        return False


# ============================================================
# WEBSITE DISCOVERY SOURCES
# ============================================================

def wikidata_websites(name: str, fetch=http_get) -> list[dict]:
    """
    Look up official-website (P856) claims on Wikidata.

    Returns candidates ranked best-first:
        [{"website": ..., "exact": bool, "label": ...}, ...]

    `exact` is True when the Wikidata label/alias equals the
    organisation name - such matches are very reliable.
    """

    wanted = {
        normalise_name(name),
        normalise_name(strip_legal_suffix(name)),
    }

    queries = []

    for query in (name, strip_legal_suffix(name)):
        if query and query not in queries:
            queries.append(query)

    hits: list[dict] = []

    seen_ids = set()

    try:

        for query in queries:

            url = (
                f"{WIKIDATA_API}?action=wbsearchentities"
                f"&search={quote(query)}&language=en"
                "&type=item&format=json&limit=7"
            )

            raw = fetch(url)

            if not raw:
                continue

            for result in json.loads(raw).get("search", []):

                entity_id = result.get("id")

                if not entity_id or entity_id in seen_ids:
                    continue

                seen_ids.add(entity_id)

                matched = (result.get("match") or {}).get("text", "")

                hits.append({
                    "id": entity_id,
                    "label": result.get("label", ""),
                    "exact": (
                        normalise_name(matched) in wanted
                        or normalise_name(result.get("label", ""))
                        in wanted
                    ),
                })

        if not hits:
            return []

        ids = "|".join(hit["id"] for hit in hits)

        raw = fetch(
            f"{WIKIDATA_API}?action=wbgetentities"
            f"&ids={quote(ids)}&props=claims&format=json"
        )

        if not raw:
            return []

        entities = json.loads(raw).get("entities", {})

    except Exception as exc:

        log(f"  Wikidata lookup failed for {name}: {exc}")

        return []

    results = []

    for hit in hits:

        claims = (
            entities.get(hit["id"], {})
            .get("claims", {})
            .get("P856", [])
        )

        # Preferred rank first, skip deprecated / ended claims.
        claims = sorted(
            claims,
            key=lambda c: 0 if c.get("rank") == "preferred" else 1,
        )

        for claim in claims:

            if claim.get("rank") == "deprecated":
                continue

            if "P582" in (claim.get("qualifiers") or {}):
                continue   # website has an end date

            value = (
                claim.get("mainsnak", {})
                .get("datavalue", {})
                .get("value")
            )

            if isinstance(value, str) and value:

                results.append({
                    "website": normalise_url(value),
                    "exact": hit["exact"],
                    "label": hit["label"],
                })

                break

    # Exact matches first, otherwise keep Wikidata's relevance order.
    results.sort(key=lambda item: 0 if item["exact"] else 1)

    return results


def search_websites(name: str, fetch=http_get) -> list[str]:
    """
    Find candidate official websites with a web search.

    Uses the DuckDuckGo HTML endpoint. Directories, social
    networks and encyclopedias are filtered out; only the
    homepage (scheme + host) of each hit is returned.
    """

    query = f"{strip_legal_suffix(name)} official website"

    url = "https://html.duckduckgo.com/html/?q=" + quote(query)

    time.sleep(SEARCH_DELAY_SECONDS)

    raw = fetch(url)

    if not raw:
        return []

    results: list[str] = []

    try:

        soup = BeautifulSoup(raw, "html.parser")

        for anchor in soup.select("a.result__a, a.result-link"):

            href = anchor.get("href", "")

            if "uddg=" in href:

                parsed = parse_qs(urlparse(href).query)

                href = unquote((parsed.get("uddg") or [""])[0])

            if not href.startswith(("http://", "https://")):
                continue

            if is_blocked_domain(href):
                continue

            home = site_root(href)

            if home not in results:
                results.append(home)

            if len(results) >= 5:
                break

    except Exception as exc:

        log(f"  Web search failed for {name}: {exc}")

    return results


def guess_websites(name: str) -> list[str]:
    """Build likely homepage URLs from the organisation name."""

    base = normalise_name(strip_legal_suffix(name))

    if len(base) < 3:
        return []

    return [f"https://www.{base}{tld}" for tld in GUESS_TLDS]


# ============================================================
# RESOLVE OFFICIAL WEBSITE
# ============================================================

def resolve_website(
    name: str,
    supplied_website: str | None = None,
    overrides: dict | None = None,
    fetch=http_get,
    website_cache: dict | None = None,
    use_search: bool = True,
    use_guess: bool = True,
) -> tuple[str | None, str]:
    """
    Find the official website of an organisation.

    Returns (website_or_None, source) where source is one of:
        input_json | override | cache | wikidata | wikidata_verified |
        web_search | guessed_verified | not_found

    Priority:
      1. Website supplied in the JSON
      2. Manually verified company_domains.json entry
      3. Previously discovered website (cache)
      4. Wikidata official website (P856)
      5. Web search, validated against the homepage
      6. Guessed domain, strictly validated against the homepage
    """

    # 1. Website already present in the JSON.
    website = normalise_url(supplied_website)

    if website:
        return website, "input_json"

    # 2. Manual overrides.
    website = get_override_website(name, overrides or {})

    if website:
        return website, "override"

    # 3. Cache from an earlier run.
    cache_key = normalise_name(strip_legal_suffix(name))

    if website_cache is not None:

        cached = website_cache.get(cache_key)

        if isinstance(cached, dict) and cached.get("website"):
            return cached["website"], "cache"

    def remember(site: str, source: str) -> tuple[str, str]:

        if website_cache is not None:
            website_cache[cache_key] = {
                "name": name,
                "website": site,
                "source": source,
            }

        return site, source

    # 4. Wikidata.
    for item in wikidata_websites(name, fetch=fetch):

        site = item["website"]

        if not site or is_blocked_domain(site):
            continue

        if item["exact"]:
            return remember(site, "wikidata")

        if homepage_matches(name, site, fetch=fetch):
            return remember(site, "wikidata_verified")

    # 5. Web search.
    if use_search:

        for site in search_websites(name, fetch=fetch):

            if homepage_matches(name, site, fetch=fetch):
                return remember(site, "web_search")

    # 6. Domain guess (strict validation only).
    if use_guess:

        for site in guess_websites(name):

            if homepage_matches(name, site, fetch=fetch, strict=True):
                return remember(site, "guessed_verified")

    return None, "not_found"


# ============================================================
# BUILD LOGO ENTRIES
# ============================================================

def _first_website(entry: dict) -> str | None:
    """Return the first website-like value found in an entry."""

    for key in WEBSITE_KEYS:

        value = entry.get(key)

        if isinstance(value, str) and value.strip():
            return value

    return None


def build_logo_entries(
    schema: dict,
    max_per_row: int = 4
) -> list[dict]:
    """
    Build the list of organisations to process.

    Order: Company, GTM Partners, Key Customers, Competitors.
    The order inside each category follows the input JSON.
    """

    entries = []

    # --------------------------------------------------------
    # 1. COMPANY
    # --------------------------------------------------------

    company_data = schema.get("company", {})

    if not isinstance(company_data, dict):
        company_data = {}

    company_name = clean_name(
        company_data.get("company_name") or schema.get("company_name")
    )

    if company_name:

        entries.append({
            "name": company_name,
            "row": "company_logo",
            "website": _first_website(company_data),
            "logo_url": company_data.get("logo_url"),
            "logo_path": company_data.get("logo_path"),
            "original": {},
        })

    # --------------------------------------------------------
    # 2. GTM PARTNERS, CUSTOMERS AND COMPETITORS
    # --------------------------------------------------------

    for row, keys in ROWS.items():

        value = find_field(schema, keys)

        category_entries = split_entries(value)

        selected = category_entries[:max_per_row]

        if len(category_entries) > max_per_row:

            log(
                f"{ROW_LABELS[row]}: only the first "
                f"{max_per_row} entries will be processed."
            )

        for entry in selected:

            entries.append({
                "name": entry["name"],
                "row": row,
                "website": _first_website(entry),
                "logo_url": entry.get("logo_url"),
                "logo_path": entry.get("logo_path"),
                "original": entry,
            })

    return entries


# ============================================================
# MAIN BATCH PROCESS
# ============================================================

def run_batch(
    schema_path: Path,
    out_path: Path,
    logo_dir: Path,
    company_website: str | None = None,
    domains_file: Path | None = None,
    max_per_row: int = 4,
    refresh: bool = False,
    use_search: bool = True,
    use_guess: bool = True,
    fetch=http_get,
) -> None:
    """
    Extract logos for the company and related organisations.

    Original JSON  : output/final one pager.json   (never modified)
    Processed JSON : output/final one pager_with_logos.json
    """

    schema_path = schema_path.resolve()
    out_path = out_path.resolve()
    logo_dir = logo_dir.resolve()

    # --------------------------------------------------------
    # 1. Validate and load input JSON
    # --------------------------------------------------------

    if not schema_path.exists():
        raise FileNotFoundError(f"Input JSON not found: {schema_path}")

    with open(schema_path, "r", encoding="utf-8") as file:
        schema = json.load(file)

    if not isinstance(schema, dict):
        raise ValueError("The input JSON must contain a JSON object.")

    output_schema = json.loads(json.dumps(schema))

    # --------------------------------------------------------
    # 2. Create logo folders
    # --------------------------------------------------------

    logo_dir.mkdir(parents=True, exist_ok=True)

    for folder in LOGO_SUBFOLDERS.values():
        (logo_dir / folder).mkdir(parents=True, exist_ok=True)

    cache_dir = logo_dir / ".cache"

    cache_dir.mkdir(parents=True, exist_ok=True)

    # --------------------------------------------------------
    # 3. Website overrides and website cache
    # --------------------------------------------------------

    overrides = load_domain_overrides(domains_file)

    website_cache_path = cache_dir / "websites.json"

    website_cache = {} if refresh else load_json_dict(website_cache_path)

    # --------------------------------------------------------
    # 4. Build entries
    # --------------------------------------------------------

    entries = build_logo_entries(schema, max_per_row=max_per_row)

    if not entries:

        log("No company or related organisation names found.")

        return

    log("\nStarting website + logo extraction...")

    log(f"Total organisations: {len(entries)}")

    # --------------------------------------------------------
    # 5. Prepare company JSON section
    # --------------------------------------------------------

    company_output = output_schema.setdefault("company", {})

    if not isinstance(company_output, dict):
        raise ValueError("The 'company' section must be a JSON object.")

    for row in ROWS:
        company_output[row] = []

    unresolved: list[str] = []

    missing_logo: list[str] = []

    # --------------------------------------------------------
    # 6. Process each organisation
    # --------------------------------------------------------

    for entry in entries:

        name = entry["name"]

        row = entry["row"]

        log("\n" + "-" * 55)

        log(f"[{ROW_LABELS[row]}] {name}")

        # ----------------------------------------------------
        # STEP 1: official website
        # ----------------------------------------------------

        supplied_website = entry.get("website")

        if row == "company_logo" and company_website:
            supplied_website = company_website

        website, website_source = resolve_website(
            name=name,
            supplied_website=supplied_website,
            overrides=overrides,
            fetch=fetch,
            website_cache=website_cache,
            use_search=use_search,
            use_guess=use_guess,
        )

        if website:
            log(f"  Official website: {website}  [{website_source}]")
        else:
            log("  Official website: NOT FOUND")
            unresolved.append(name)

        # ----------------------------------------------------
        # STEP 2: logo from the official website
        # ----------------------------------------------------

        cached_logo, logo_source = get_logo(
            entry={
                "name": name,
                "website": website,
                "logo_url": entry.get("logo_url"),
                "logo_path": entry.get("logo_path"),
            },
            cache_dir=cache_dir,
            base_dir=schema_path.parent,
            fetch=fetch,
            refresh=refresh,
        )

        final_logo_path = None

        if cached_logo and cached_logo.exists():

            category_folder = logo_dir / LOGO_SUBFOLDERS[row]

            category_folder.mkdir(parents=True, exist_ok=True)

            destination = category_folder / f"{slug(name)}.png"

            if cached_logo.resolve() != destination.resolve():
                shutil.copyfile(cached_logo, destination)

            final_logo_path = Path(
                os.path.relpath(destination, out_path.parent)
            ).as_posix()

            log(f"  Saved logo: {destination}")

        else:

            log(f"  Logo unavailable: {name}")

            missing_logo.append(name)

        # ----------------------------------------------------
        # Processed JSON entry (original fields are preserved)
        # ----------------------------------------------------

        result_entry = dict(entry.get("original") or {})

        result_entry.update({
            "name": name,
            "website": website,
            "website_source": website_source,
            "logo_path": final_logo_path,
            "logo_source": logo_source,
        })

        result_entry.pop("logo_url", None)

        if row == "company_logo":

            company_output["company_logo"] = result_entry

        else:

            company_output[row].append(result_entry)

    # --------------------------------------------------------
    # 7. Save website cache and processed JSON
    # --------------------------------------------------------

    save_website_cache(website_cache_path, website_cache)

    out_path.parent.mkdir(parents=True, exist_ok=True)

    with open(out_path, "w", encoding="utf-8") as file:
        json.dump(output_schema, file, indent=4, ensure_ascii=False)

    # --------------------------------------------------------
    # 8. Summary
    # --------------------------------------------------------

    log("\n" + "=" * 55)

    log("LOGO EXTRACTION COMPLETED")

    log("=" * 55)

    company_logo = company_output.get("company_logo") or {}

    log(
        "Company logo: "
        + ("Found" if company_logo.get("logo_path") else "Not found")
    )

    for row in ROWS:

        items = company_output.get(row, [])

        sites = sum(1 for item in items if item.get("website"))

        logos = sum(1 for item in items if item.get("logo_path"))

        log(
            f"{ROW_LABELS[row]}: {sites}/{len(items)} websites, "
            f"{logos}/{len(items)} logos"
        )

    if unresolved:

        log(
            "\nWebsite not found for: " + ", ".join(unresolved)
        )

        log(
            "  -> add them to company_domains.json, e.g. "
            '{"Name": "https://www.example.com"}'
        )

    if missing_logo:

        log("\nLogo missing for: " + ", ".join(missing_logo))

    log(f"\nLogo folder: {logo_dir}")

    log(f"Output JSON: {out_path}")

    log("=" * 55)


# ============================================================
# PROJECT PATH CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent

INPUT_JSON = BASE_DIR / "output" / "final one pager.json"

OUTPUT_JSON = BASE_DIR / "output" / "final one pager_with_logos.json"

LOGO_DIR = BASE_DIR / "logo_assets"

DOMAINS_FILE = BASE_DIR / "company_domains.json"


# ============================================================
# MAIN FUNCTION
# ============================================================

def parse_args() -> argparse.Namespace:

    parser = argparse.ArgumentParser(
        description="Extract official websites and logos for the "
                    "company, GTM partners, customers and competitors."
    )

    parser.add_argument("--input", default=str(INPUT_JSON))
    parser.add_argument("--output", default=str(OUTPUT_JSON))
    parser.add_argument("--logo-dir", default=str(LOGO_DIR))
    parser.add_argument("--domains", default=str(DOMAINS_FILE))
    parser.add_argument("--company-website", default=None)
    parser.add_argument("--max-per-row", type=int, default=4)
    parser.add_argument(
        "--refresh", action="store_true",
        help="Ignore cached websites and logos."
    )
    parser.add_argument(
        "--no-search", action="store_true",
        help="Disable web-search website discovery."
    )
    parser.add_argument(
        "--no-guess", action="store_true",
        help="Disable validated domain guessing."
    )

    return parser.parse_args()


def main():

    args = parse_args()

    input_json = Path(args.input)

    output_json = Path(args.output)

    logo_dir = Path(args.logo_dir)

    print("\n========================================")
    print("       ONE-PAGER LOGO EXTRACTOR")
    print("========================================\n")

    if not input_json.exists():
        raise FileNotFoundError(f"Input JSON not found: {input_json}")

    logo_dir.mkdir(parents=True, exist_ok=True)

    run_batch(
        schema_path=input_json,
        out_path=output_json,
        logo_dir=logo_dir,
        company_website=args.company_website,
        domains_file=Path(args.domains),
        max_per_row=args.max_per_row,
        refresh=args.refresh,
        use_search=not args.no_search,
        use_guess=not args.no_guess,
    )

    print(f"\nInput JSON : {input_json}")
    print(f"Output JSON: {output_json}")
    print(f"Logo folder: {logo_dir}")


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":
    main()
