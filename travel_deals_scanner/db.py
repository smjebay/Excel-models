"""SQLite storage for scanned deals."""
import sqlite3
from contextlib import contextmanager
from pathlib import Path

DB_PATH = Path(__file__).parent / "deals.db"

SCHEMA = """
CREATE TABLE IF NOT EXISTS deals (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    url TEXT UNIQUE NOT NULL,
    title TEXT NOT NULL,
    summary TEXT,
    source TEXT NOT NULL,
    category TEXT NOT NULL,       -- hotel | airbnb | flight | other
    location TEXT,
    price_value REAL,
    currency TEXT,
    is_europe INTEGER NOT NULL DEFAULT 0,
    is_hot_deal INTEGER NOT NULL DEFAULT 0,
    published_at TEXT,
    discovered_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_deals_category ON deals(category);
CREATE INDEX IF NOT EXISTS idx_deals_price ON deals(price_value);
CREATE INDEX IF NOT EXISTS idx_deals_discovered ON deals(discovered_at);
"""


@contextmanager
def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def init_db():
    with get_conn() as conn:
        conn.executescript(SCHEMA)


def upsert_deal(deal: dict) -> bool:
    """Insert a deal if its URL isn't already known. Returns True if it was new."""
    with get_conn() as conn:
        cur = conn.execute("SELECT id FROM deals WHERE url = ?", (deal["url"],))
        if cur.fetchone():
            return False
        conn.execute(
            """
            INSERT INTO deals
                (url, title, summary, source, category, location,
                 price_value, currency, is_europe, is_hot_deal, published_at)
            VALUES (:url, :title, :summary, :source, :category, :location,
                    :price_value, :currency, :is_europe, :is_hot_deal, :published_at)
            """,
            deal,
        )
        return True


def query_deals(category=None, max_price=None, location=None, sort="price"):
    clauses = ["is_europe = 1", "category != 'flight'"]
    params = {}

    if category:
        clauses.append("category = :category")
        params["category"] = category
    if max_price is not None:
        clauses.append("(price_value IS NOT NULL AND price_value <= :max_price)")
        params["max_price"] = max_price
    if location:
        clauses.append("location LIKE :location")
        params["location"] = f"%{location}%"

    where = " AND ".join(clauses)
    order = {
        "price": "price_value IS NULL, price_value ASC",
        "newest": "discovered_at DESC",
    }.get(sort, "price_value IS NULL, price_value ASC")

    sql = f"SELECT * FROM deals WHERE {where} ORDER BY {order} LIMIT 300"
    with get_conn() as conn:
        rows = conn.execute(sql, params).fetchall()
        return [dict(r) for r in rows]


def stats():
    with get_conn() as conn:
        total = conn.execute(
            "SELECT COUNT(*) c FROM deals WHERE is_europe = 1 AND category != 'flight'"
        ).fetchone()["c"]
        hot = conn.execute(
            "SELECT COUNT(*) c FROM deals WHERE is_europe = 1 AND is_hot_deal = 1 AND category != 'flight'"
        ).fetchone()["c"]
        last_scan = conn.execute(
            "SELECT MAX(discovered_at) t FROM deals"
        ).fetchone()["t"]
        return {"total": total, "hot": hot, "last_scan": last_scan}
