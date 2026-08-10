# Europe Travel Deals Scanner

A small web app that scans the web for **exceptionally cheap hotel and
Airbnb/vacation-rental deals in Europe** and shows them in a filterable,
sortable dashboard.

## How it finds deals

Airbnb and most hotel booking sites actively block scraping and prohibit it
in their Terms of Service, so this app doesn't scrape them directly. Instead
it aggregates from sources that are meant to be read by other software:

- **Curated RSS feeds** from well-known travel-deal blogs (Secret Flying,
  Fly4Free, The Flight Deal, Travel Pirates).
- **Google News RSS search** for hand-picked queries like *"cheap hotel deal
  Europe"* and *"Airbnb deal Europe"* — this surfaces write-ups from dozens
  of publishers across the web without hitting any single site's anti-bot
  protection.

Each article is parsed for:
- **price** (regex over `€`, `£`, `$` amounts),
- **category** (`hotel` vs `airbnb`/vacation-rental vs `flight`, by keyword),
- **European relevance** (country/city keyword match),

and flagged as an "exceptionally cheap" 🔥 deal when the extracted price is
at or below a configurable threshold (defaults: €60/night for hotels,
€55/night for Airbnb/rentals — see `sources.py`).

Flight-only deals are filtered out of the dashboard since you asked for
hotels/Airbnbs specifically, but they're still classified in case you want
to surface them later.

### Adding a real hotel/Airbnb pricing API

For live, structured pricing (not just deal write-ups) you can plug in an
official API — e.g. Amadeus Hotel Search, a RapidAPI hotel/vacation-rental
aggregator, or Booking.com's Affiliate Partner API. Add a connector module
under `scanners/` that returns a list of dicts shaped like the ones in
`scanner.py::_entry_to_deal`, then call it from `run_scan()`. The rest of
the pipeline (storage, filtering, UI) works unchanged.

## Setup

```bash
cd travel_deals_scanner
pip install -r requirements.txt
```

## Run the web app

```bash
python app.py
```

Then open http://localhost:5000. Click **"Scan the web now"** to run a scan
(it fetches all sources, usually takes a few seconds) — new deals are stored
in a local SQLite database (`deals.db`) so repeat scans only add new ones.

## Run a scan from the command line (e.g. for a cron job)

```bash
python scanner.py
```

To refresh automatically, schedule this on a timer, e.g. an hourly cron job:

```cron
0 * * * * cd /path/to/travel_deals_scanner && /usr/bin/python3 scanner.py >> scan.log 2>&1
```

## Filtering the dashboard

- **Category** — Hotels or Airbnb/Rentals.
- **Max price** — e.g. `40` to only show deals at €/£/$40 or less.
- **City or country** — free-text match against the detected location.
- **Sort** — cheapest first, or newest first.

There's also a JSON API at `/api/deals` with the same filters as query
params (`category`, `max_price`, `location`, `sort`) for scripting or
building your own frontend/notifications on top.

## Notes & limitations

- Price extraction is best-effort text parsing of article snippets, not a
  live price feed — always verify the price on the linked site before
  booking.
- "Europe" detection is keyword-based (country + major-city names); very
  obscure destinations may be missed.
- Google News RSS occasionally returns loosely-related results; the
  category/Europe filters trim most noise but it isn't perfect.
