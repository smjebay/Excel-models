"""Web UI for the Europe Travel Deals Scanner."""
from flask import Flask, redirect, render_template, request, url_for

import db
from scanner import run_scan

app = Flask(__name__)
db.init_db()


@app.route("/")
def index():
    category = request.args.get("category") or None
    location = request.args.get("location") or None
    sort = request.args.get("sort", "price")
    max_price_raw = request.args.get("max_price", "").strip()
    max_price = float(max_price_raw) if max_price_raw else None

    deals = db.query_deals(
        category=category, max_price=max_price, location=location, sort=sort
    )
    return render_template(
        "index.html",
        deals=deals,
        stats=db.stats(),
        filters={
            "category": category or "",
            "location": location or "",
            "max_price": max_price_raw,
            "sort": sort,
        },
    )


@app.route("/scan", methods=["POST"])
def scan():
    result = run_scan()
    return redirect(
        url_for(
            "index",
            scanned=1,
            new=result["new_deals"],
            errors=len(result["errors"]),
        )
    )


@app.route("/api/deals")
def api_deals():
    category = request.args.get("category") or None
    location = request.args.get("location") or None
    sort = request.args.get("sort", "price")
    max_price_raw = request.args.get("max_price", "").strip()
    max_price = float(max_price_raw) if max_price_raw else None
    deals = db.query_deals(
        category=category, max_price=max_price, location=location, sort=sort
    )
    return {"count": len(deals), "deals": deals}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
