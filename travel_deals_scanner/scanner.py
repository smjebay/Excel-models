"""Fetches deal sources, parses them, and stores new deals in the DB."""
import sys
import urllib.parse

import feedparser
import requests

import db
import parser as deal_parser
from sources import (
    BLOG_FEEDS,
    DEFAULT_MAX_PRICE_AIRBNB,
    DEFAULT_MAX_PRICE_HOTEL,
    NEWS_SEARCH_QUERIES,
)

USER_AGENT = (
    "Mozilla/5.0 (compatible; EuropeTravelDealsScanner/1.0; "
    "+https://github.com/)"
)
REQUEST_TIMEOUT = 15
GOOGLE_NEWS_RSS = "https://news.google.com/rss/search?q={q}&hl=en-US&gl=US&ceid=US:en"


def _fetch(url: str):
    resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=REQUEST_TIMEOUT)
    resp.raise_for_status()
    return resp.content


def _news_search_url(query: str) -> str:
    q = urllib.parse.quote(f"{query} when:14d")
    return GOOGLE_NEWS_RSS.format(q=q)


def _iter_sources():
    for feed in BLOG_FEEDS:
        yield feed["name"], feed["url"]
    for query in NEWS_SEARCH_QUERIES:
        yield f"Google News: {query}", _news_search_url(query)


def _entry_to_deal(entry, source_name: str):
    title = deal_parser.strip_html(getattr(entry, "title", "") or "")
    summary = deal_parser.strip_html(getattr(entry, "summary", "") or "")
    link = getattr(entry, "link", None)
    if not link or not title:
        return None

    full_text = f"{title} {summary}"
    if not deal_parser.is_europe_related(full_text):
        return None

    category = deal_parser.classify_category(full_text)
    price_value, currency = deal_parser.extract_lowest_price(full_text)
    location = deal_parser.find_location(full_text)

    threshold = (
        DEFAULT_MAX_PRICE_AIRBNB if category == "airbnb" else DEFAULT_MAX_PRICE_HOTEL
    )
    is_hot_deal = bool(price_value is not None and price_value <= threshold)

    published = getattr(entry, "published", None) or getattr(entry, "updated", None)

    return {
        "url": link,
        "title": title[:500],
        "summary": summary[:1000],
        "source": source_name,
        "category": category,
        "location": location,
        "price_value": price_value,
        "currency": currency,
        "is_europe": 1,
        "is_hot_deal": int(is_hot_deal),
        "published_at": published,
    }


def run_scan(verbose: bool = True) -> dict:
    db.init_db()
    new_count = 0
    seen_count = 0
    errors = []

    for source_name, url in _iter_sources():
        try:
            raw = _fetch(url)
            feed = feedparser.parse(raw)
        except Exception as exc:  # network/parse issues shouldn't abort the whole scan
            errors.append(f"{source_name}: {exc}")
            if verbose:
                print(f"  [skip] {source_name}: {exc}", file=sys.stderr)
            continue

        for entry in feed.entries:
            seen_count += 1
            deal = _entry_to_deal(entry, source_name)
            if deal is None:
                continue
            if db.upsert_deal(deal):
                new_count += 1

    result = {"entries_seen": seen_count, "new_deals": new_count, "errors": errors}
    if verbose:
        print(
            f"Scan complete: {seen_count} entries checked, "
            f"{new_count} new Europe hotel/Airbnb deals stored, "
            f"{len(errors)} source(s) failed."
        )
    return result


if __name__ == "__main__":
    run_scan()
