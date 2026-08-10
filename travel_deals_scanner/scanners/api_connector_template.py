"""
Template for plugging in an official hotel/vacation-rental pricing API
(e.g. Amadeus Hotel Search, a RapidAPI aggregator, Booking.com Affiliate API)
instead of, or alongside, the RSS/news sources in sources.py.

Implement `fetch_deals()` to call your provider and return a list of dicts
shaped exactly like the ones scanner.py::_entry_to_deal produces, then call
it from scanner.run_scan() and pass each result to db.upsert_deal().
"""


def fetch_deals() -> list[dict]:
    """Return a list of deal dicts with the following keys:

    url, title, summary, source, category ('hotel' | 'airbnb'),
    location, price_value, currency, is_europe (0/1), is_hot_deal (0/1),
    published_at
    """
    raise NotImplementedError(
        "Add your API credentials and request logic here, then return "
        "deals in the shape documented above."
    )
