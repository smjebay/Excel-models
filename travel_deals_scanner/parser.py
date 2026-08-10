"""Text parsing helpers: price extraction and deal classification."""
import re

from sources import (
    AIRBNB_KEYWORDS,
    EUROPE_KEYWORDS,
    FLIGHT_KEYWORDS,
    HOTEL_KEYWORDS,
)

CURRENCY_SYMBOLS = {"€": "EUR", "£": "GBP", "$": "USD"}

# Matches things like "€29", "$49.50", "£35", "29€", "from €19/night"
PRICE_RE = re.compile(
    r"(?:(?P<sym1>[€£$])\s?(?P<num1>\d{1,4}(?:[.,]\d{1,2})?))"
    r"|(?:(?P<num2>\d{1,4}(?:[.,]\d{1,2})?)\s?(?P<sym2>[€£$]))",
)

TAG_STRIP_RE = re.compile(r"<[^>]+>")


def strip_html(text: str) -> str:
    if not text:
        return ""
    return TAG_STRIP_RE.sub(" ", text).replace("&nbsp;", " ").strip()


def extract_lowest_price(text: str):
    """Return (value, currency) for the lowest price mentioned, or (None, None)."""
    if not text:
        return None, None
    matches = []
    for m in PRICE_RE.finditer(text):
        sym = m.group("sym1") or m.group("sym2")
        num = m.group("num1") or m.group("num2")
        if not num:
            continue
        value = float(num.replace(",", "."))
        # Ignore obviously-not-a-price numbers (years, etc.) - prices here
        # are always preceded/followed directly by a currency symbol so this
        # is already fairly safe, but guard against 0.
        if value <= 0:
            continue
        matches.append((value, CURRENCY_SYMBOLS.get(sym, sym)))
    if not matches:
        return None, None
    matches.sort(key=lambda t: t[0])
    return matches[0]


def classify_category(text: str) -> str:
    """Return 'hotel', 'airbnb', 'flight', or 'other' based on keyword hits."""
    lowered = text.lower()
    is_hotel = any(kw in lowered for kw in HOTEL_KEYWORDS)
    is_airbnb = any(kw in lowered for kw in AIRBNB_KEYWORDS)
    is_flight = any(kw in lowered for kw in FLIGHT_KEYWORDS)

    if is_airbnb:
        return "airbnb"
    if is_hotel:
        return "hotel"
    if is_flight:
        return "flight"
    return "other"


def is_europe_related(text: str) -> bool:
    lowered = text.lower()
    return any(kw in lowered for kw in EUROPE_KEYWORDS)


def find_location(text: str):
    """Best-effort: return the first European place name mentioned (capitalized as found)."""
    lowered = text.lower()
    for kw in EUROPE_KEYWORDS:
        if kw in ("europe", "european", "uk"):
            continue
        if kw in lowered:
            return kw.title()
    return None
