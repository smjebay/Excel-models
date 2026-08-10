"""
Data sources for the Europe Travel Deals Scanner.

Design note
------------
Airbnb and most hotel booking sites (Booking.com, Airbnb.com, Hotels.com...)
actively block scraping and forbid it in their Terms of Service. Instead of
scraping those sites directly, this app aggregates from sources that are
*meant* to be syndicated:

1. Curated RSS feeds from well-known travel-deal blogs.
2. Google News RSS search results for hand-picked "cheap hotel / Airbnb in
   Europe" queries -- this pulls in deals written up by many publishers
   across the web without hitting any single site's anti-bot defenses.

If you have API keys for official providers (e.g. Amadeus Hotel Search,
a RapidAPI hotel/vacation-rental aggregator, Booking.com's Affiliate API),
drop a connector into scanners/ that returns Deal-shaped dicts and register
it in `run_scan()` inside scanner.py -- the rest of the pipeline (price
parsing, Europe filtering, storage, UI) works the same regardless of where
a deal came from.
"""

# Plain RSS/Atom feeds from travel-deal publishers (flights + hotels + misc).
BLOG_FEEDS = [
    {"name": "Secret Flying", "url": "https://www.secretflying.com/feed/"},
    {"name": "Fly4Free", "url": "https://www.fly4free.com/feed/"},
    {"name": "The Flight Deal", "url": "https://www.theflightdeal.com/feed/"},
    {"name": "Travel Pirates", "url": "https://www.travelpirates.com/feed"},
]

# Google News RSS search queries. Each query becomes:
# https://news.google.com/rss/search?q=<query>&hl=en-US&gl=US&ceid=US:en
# Kept broad-but-relevant so the scan surfaces hotel + Airbnb/vacation-rental
# deals specifically, not generic travel news.
NEWS_SEARCH_QUERIES = [
    "cheap hotel deal Europe",
    "hotel sale Europe",
    "boutique hotel deal Europe",
    "Airbnb deal Europe",
    "vacation rental deal Europe",
    "apartment rental deal Europe",
    "last minute hotel deal Europe",
    "flash sale hotel Europe",
]

# Countries / cities used to decide whether a deal is actually about Europe.
EUROPE_KEYWORDS = [
    "europe", "european",
    "albania", "andorra", "austria", "belarus", "belgium",
    "bosnia", "bulgaria", "croatia", "cyprus", "czech", "denmark",
    "estonia", "finland", "france", "georgia", "germany", "greece",
    "hungary", "iceland", "ireland", "italy", "kosovo", "latvia",
    "liechtenstein", "lithuania", "luxembourg", "malta", "moldova",
    "monaco", "montenegro", "netherlands", "north macedonia", "norway",
    "poland", "portugal", "romania", "san marino", "serbia", "slovakia",
    "slovenia", "spain", "sweden", "switzerland", "ukraine",
    "united kingdom", "uk", "scotland", "wales", "vatican",
    # Frequently-featured cities
    "amsterdam", "athens", "barcelona", "berlin", "bologna", "bratislava",
    "brussels", "bucharest", "budapest", "copenhagen", "dublin",
    "dubrovnik", "edinburgh", "florence", "geneva", "genoa", "hamburg",
    "helsinki", "istanbul", "krakow", "lisbon", "ljubljana", "london",
    "madrid", "malaga", "milan", "munich", "naples", "nice", "oslo",
    "palermo", "paris", "porto", "prague", "reykjavik", "riga", "rome",
    "rotterdam", "salzburg", "santorini", "seville", "sicily", "sofia",
    "split", "stockholm", "tallinn", "tbilisi", "valencia", "venice",
    "vienna", "vilnius", "warsaw", "zagreb", "zurich",
]

# Words that mark a deal as a *hotel* deal.
HOTEL_KEYWORDS = [
    "hotel", "hotels", "resort", "boutique stay", "inn ", "hostel",
    "b&b", "bed and breakfast", "guesthouse", "spa stay",
]

# Words that mark a deal as an *Airbnb / vacation rental* deal.
AIRBNB_KEYWORDS = [
    "airbnb", "vacation rental", "holiday rental", "apartment rental",
    "vrbo", "villa rental", "cottage rental", "short-term rental",
    "self-catering", "holiday home", "vacation home",
]

# Words that mark a deal as a flight deal (used to de-prioritize / tag,
# since the user asked specifically for hotels & Airbnbs).
FLIGHT_KEYWORDS = [
    "flight", "flights", "fare", "roundtrip", "round-trip", "nonstop",
    "airfare", "business class", "economy class",
]

# Default "exceptionally cheap" price ceilings (EUR-equivalent, per night).
DEFAULT_MAX_PRICE_HOTEL = 60
DEFAULT_MAX_PRICE_AIRBNB = 55
