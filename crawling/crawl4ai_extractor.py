 
import asyncio
import hashlib
import json
import time
from pathlib import Path
from urllib.parse import urlparse

from crawl4ai import (
    AsyncWebCrawler,
    BrowserConfig,
    CrawlerRunConfig,
    CacheMode
)


# Pages with less text than this are treated as failed (login walls,
# empty JS shells) and replaced by the search snippet.
MIN_USEFUL_CHARACTERS = 300

# Crawl the highest-priority pages first and stop at this many.
MAX_PAGES = 15          # was 30: the official site and the best sources come first, the rest rarely adds facts
CONCURRENT_PAGES = 4    # pages crawled at the same time (was one after another)
PAGE_CACHE_DIR = Path("output/.cache/pages")   # a page crawled in the last 7 days is not crawled again
PAGE_CACHE_DAYS = 7


# ============================================================
# STEP 1: Extract markdown from Crawl4AI response
# ============================================================

def extract_markdown(result):
    """
    Handle different Crawl4AI markdown response formats.

    raw_markdown is preferred: fit_markdown prunes "low value" blocks
    and often removes short facts (employee count, headquarters,
    customer/partner names).
    """

    markdown = getattr(result, "markdown", None)

    if markdown is None:
        return ""

    raw = getattr(markdown, "raw_markdown", None)

    if isinstance(raw, str) and raw.strip():
        return raw

    fit = getattr(markdown, "fit_markdown", None)

    if isinstance(fit, str) and fit.strip():
        return fit

    if isinstance(markdown, str):
        return markdown

    return ""


# ============================================================
# STEP 2: Extract domain from URL
# ============================================================

def get_domain(url):
    """
    Extract domain from a URL.
    """

    if not url:
        return ""

    return urlparse(url).netloc.lower().removeprefix("www.")


# ============================================================
# STEP 3: Crawl one webpage
# ============================================================

def snippet_fallback(page, error):
    """
    Use the search-result title and snippet when the page itself
    cannot be read (LinkedIn login wall, blocked site, timeout).
    Snippets often contain exactly the fact that was searched.
    """

    snippet = (page.get("snippet") or "").strip()
    title = (page.get("title") or "").strip()

    content = f"{title}\n{snippet}".strip() if snippet else ""

    return {
        **page,
        "final_url": page.get("url", ""),
        "success": bool(content),
        "content": content,
        "content_length": len(content),
        "content_source": "search_snippet" if content else None,
        "error": error
    }


async def crawl_single_url(crawler, page, run_config):
    """
    Crawl one webpage while preserving its search and
    company-identity metadata.
    """

    url = page.get("url", "")

    try:
        result = await crawler.arun(
            url=url,
            config=run_config
        )

        if not result.success:
            return snippet_fallback(
                page,
                getattr(result, "error_message", "Crawling failed")
            )

        content = extract_markdown(result)

        if len(content.strip()) < MIN_USEFUL_CHARACTERS:

            fallback = snippet_fallback(
                page,
                "Page text too short (login wall or empty page)"
            )

            # Keep whichever text is longer.
            if len(fallback["content"]) > len(content.strip()):
                return fallback

        final_url = getattr(result, "url", url)

        return {
            **page,
            "final_url": final_url,
            "success": True,
            "content": content,
            "content_length": len(content),
            "content_source": "page",
            "error": None
        }

    except Exception as error:

        return snippet_fallback(page, str(error))


# ============================================================
# STEP 4: Collect unique verified URLs
# ============================================================

def collect_unique_pages(search_results):
    """
    Collect unique URLs from identity-filtered search results.

    Preserve:
    - Company identity verification
    - Source type and priority
    - Related missing fields
    - Search result metadata
    """

    unique_pages = {}

    for field, field_data in search_results.items():

        for item in field_data.get("results", []):

            url = item.get("url")

            if not url:
                continue

            # Only crawl results accepted by company identity filter.
            if item.get("identity_verified") is not True:
                print(
                    "\nSkipping unverified webpage:",
                    url
                )
                continue

            if url not in unique_pages:

                unique_pages[url] = {
                    "title": item.get("title", ""),
                    "url": url,
                    "domain": (
                        item.get("domain")
                        or get_domain(url)
                    ),
                    "snippet": item.get("snippet", ""),

                    # Identity metadata
                    "identity_verified": True,
                    "identity_reason": item.get(
                        "identity_reason", ""
                    ),

                    # Source metadata
                    "source_type": item.get(
                        "source_type", "other"
                    ),
                    "source_priority": item.get(
                        "source_priority", 4
                    ),

                    # Missing fields associated with this URL
                    "related_fields": []
                }

            # Associate one webpage with multiple missing fields.
            if field not in unique_pages[url]["related_fields"]:
                unique_pages[url]["related_fields"].append(field)

    return list(unique_pages.values())


# ============================================================
# STEP 5: Crawl all unique webpages
# ============================================================

def _cache_file(url):
    return PAGE_CACHE_DIR / (hashlib.md5(url.encode("utf-8")).hexdigest() + ".json")


def load_cached_page(page):
    """Crawled content of this URL from the last 7 days, with THIS run's search metadata on top."""
    f = _cache_file(page.get("url", ""))
    try:
        if f.exists() and time.time() - f.stat().st_mtime < PAGE_CACHE_DAYS * 86400:
            return {**json.load(open(f, encoding="utf-8")), **page}
    except Exception:
        pass
    return None


def save_cached_page(result):
    try:
        if result.get("success") and result.get("content_length", 0) > 200:
            PAGE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
            json.dump(result, open(_cache_file(result.get("url", "")), "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass


async def crawl_webpages(search_results):
    """
    Crawl unique, identity-verified URLs.

    Returns crawled webpage data with identity and source
    metadata preserved for downstream processing.
    """

    unique_pages = collect_unique_pages(search_results)

    # Official website first, then LinkedIn, then others.
    unique_pages.sort(
        key=lambda item: item.get("source_priority", 4)
    )

    unique_pages = unique_pages[:MAX_PAGES]

    print("\nUnique verified URLs to crawl:", len(unique_pages))

    if not unique_pages:
        print(
            "\nNo identity-verified webpages available for crawling."
        )
        return []

    browser_config = BrowserConfig(
        headless=True,
        verbose=False
    )

    # word_count_threshold=30 used to delete every text block shorter
    # than 30 words, which removed short facts such as
    # "Employees: 25" or "Headquarters: <city>" and logo/name lists.
    run_config = CrawlerRunConfig(
        cache_mode=CacheMode.BYPASS,
        word_count_threshold=0,
        page_timeout=40000,
        delay_before_return_html=0.6,
        remove_overlay_elements=True
    )

    semaphore = asyncio.Semaphore(CONCURRENT_PAGES)

    async def crawl_one(index, page):
        cached = load_cached_page(page)
        if cached:
            print(f"[{index}/{len(unique_pages)}] from cache: {page['url']}")
            return cached
        async with semaphore:  # at most CONCURRENT_PAGES pages at a time
            print(f"[{index}/{len(unique_pages)}] Crawling: {page['url']}")
            crawl_result = await crawl_single_url(crawler, page, run_config)
        print(f"[{index}/{len(unique_pages)}] success={crawl_result['success']} chars={crawl_result['content_length']}")
        save_cached_page(crawl_result)
        return crawl_result

    async with AsyncWebCrawler(
        config=browser_config
    ) as crawler:
        crawled_pages = list(await asyncio.gather(
            *[crawl_one(i, pg) for i, pg in enumerate(unique_pages, start=1)]
        ))

    return crawled_pages


# ============================================================
# STEP 6: Synchronous entry point
# ============================================================

def crawl_search_results(search_results):
    """
    Synchronous entry point for the crawler.
    """

    return asyncio.run(
        crawl_webpages(search_results)
    )
