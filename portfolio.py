"""
Portfolio holdings: load positions from CSV, price them (reusing data already
fetched for the asset universe where possible), and compute market value,
P&L, weights, and an aligned daily-returns matrix for risk/optimization use.
"""
import csv
import logging
import os

import numpy as np
import pandas as pd

from fetcher import fetch_yf_batch, fetch_crypto_market, fetch_crypto_history

log = logging.getLogger(__name__)


def load_holdings(path: str) -> list[dict]:
    """Read a holdings CSV into a list of typed dicts. Returns [] if missing."""
    if not os.path.exists(path):
        log.warning("Holdings file not found: %s", path)
        return []

    holdings = []
    with open(path, newline="") as f:
        for r in csv.DictReader(f):
            ticker = (r.get("ticker") or "").strip().upper()
            if not ticker:
                continue
            try:
                quantity = float(r["quantity"])
            except (KeyError, ValueError, TypeError):
                log.warning("Skipping %s: invalid/missing quantity", ticker)
                continue

            cb_raw = (r.get("cost_basis_per_unit") or "").strip()
            holdings.append({
                "ticker":              ticker,
                "asset_type":          (r.get("asset_type") or "equity").strip().lower(),
                "quantity":            quantity,
                "cost_basis_per_unit": float(cb_raw) if cb_raw else np.nan,
                "purchase_date":       (r.get("purchase_date") or "").strip() or None,
                "coingecko_id":        (r.get("coingecko_id") or "").strip().lower() or None,
            })
    return holdings


def _normalize_index(s: pd.Series) -> pd.Series:
    """Strip timezone and truncate to date, so YF (often tz-naive) and
    CoinGecko (tz-aware UTC) histories line up on the same calendar day."""
    if s.empty:
        return s
    idx = s.index
    if getattr(idx, "tz", None) is not None:
        idx = idx.tz_localize(None)
    s = s.copy()
    s.index = idx.normalize()
    return s[~s.index.duplicated(keep="last")]


def price_holdings(holdings: list[dict], yf_cache: dict = None,
                    cg_cache: dict = None) -> list[dict]:
    """
    Attach current price, display name, and daily-close history to each
    holding. yf_cache/cg_cache are the data dicts main.py already fetched
    for the broader asset universe (ticker/coingecko_id -> data); reused
    to avoid duplicate API calls, and updated in-place with anything new
    fetched here.
    """
    yf_cache = yf_cache if yf_cache is not None else {}
    cg_cache = cg_cache if cg_cache is not None else {}

    needed_yf = sorted({
        h["ticker"] for h in holdings
        if h["asset_type"] not in ("crypto", "cash") and h["ticker"] not in yf_cache
    })
    needed_cg = sorted({
        h["coingecko_id"] for h in holdings
        if h["asset_type"] == "crypto" and h["coingecko_id"]
        and h["coingecko_id"] not in cg_cache
    })

    if needed_yf:
        log.info("Portfolio: fetching %d additional equity/ETF ticker(s)", len(needed_yf))
        yf_cache.update(fetch_yf_batch(needed_yf))

    if needed_cg:
        log.info("Portfolio: fetching %d additional crypto price(s)", len(needed_cg))
        cg_cache.update(fetch_crypto_market(needed_cg))

    enriched = []
    for h in holdings:
        h = dict(h)

        if h["asset_type"] == "cash":
            h["price"]        = 1.0
            h["name"]         = h["ticker"]
            h["daily_close"]  = pd.Series(dtype=float)
            h["quality"]      = "OK"

        elif h["asset_type"] == "crypto":
            if not h["coingecko_id"]:
                log.warning("Crypto holding %s missing coingecko_id; skipping pricing", h["ticker"])
                h["price"], h["name"], h["daily_close"], h["quality"] = np.nan, h["ticker"], pd.Series(dtype=float), "NO_DATA"
            else:
                cg = cg_cache.get(h["coingecko_id"], {})
                h["price"]   = cg.get("price_usd", np.nan)
                h["name"]    = cg.get("name") or h["ticker"]
                h["quality"] = cg.get("quality", "?")
                hist = fetch_crypto_history(h["coingecko_id"], days=3650)
                h["daily_close"] = _normalize_index(hist)

        else:
            d = yf_cache.get(h["ticker"], {})
            h["price"]   = d.get("price_usd", np.nan)
            h["name"]    = (d.get("yf_info") or {}).get("longName") or h["ticker"]
            h["quality"] = d.get("quality", "?")
            h["daily_close"] = _normalize_index(d.get("daily_close", pd.Series(dtype=float)))

        price_ok = h["price"] is not None and not (isinstance(h["price"], float) and np.isnan(h["price"]))
        h["market_value"] = h["quantity"] * h["price"] if price_ok else np.nan

        cb = h.get("cost_basis_per_unit")
        cb_ok = cb is not None and not (isinstance(cb, float) and np.isnan(cb))
        h["cost_basis_total"] = h["quantity"] * cb if cb_ok else np.nan

        if cb_ok and price_ok:
            h["unrealized_pnl"]     = h["market_value"] - h["cost_basis_total"]
            h["unrealized_pnl_pct"] = (h["unrealized_pnl"] / h["cost_basis_total"] * 100
                                        if h["cost_basis_total"] else np.nan)
        else:
            h["unrealized_pnl"]     = np.nan
            h["unrealized_pnl_pct"] = np.nan

        enriched.append(h)

    return enriched


def summarize_portfolio(enriched_holdings: list[dict]) -> tuple[list[dict], dict]:
    """Compute per-holding weights and portfolio-level totals."""
    valid_mv = [h["market_value"] for h in enriched_holdings
                if not (isinstance(h.get("market_value"), float) and np.isnan(h["market_value"]))]
    valid_cb = [h["cost_basis_total"] for h in enriched_holdings
                if not (isinstance(h.get("cost_basis_total"), float) and np.isnan(h["cost_basis_total"]))]

    total_mv = float(sum(valid_mv))
    total_cb = float(sum(valid_cb)) if valid_cb else np.nan

    for h in enriched_holdings:
        mv = h.get("market_value")
        h["weight_pct"] = (mv / total_mv * 100
                            if total_mv and not (isinstance(mv, float) and np.isnan(mv))
                            else np.nan)

    totals = {
        "total_market_value":      total_mv,
        "total_cost_basis":        total_cb,
        "total_unrealized_pnl":    (total_mv - total_cb) if not np.isnan(total_cb) else np.nan,
        "total_unrealized_pnl_pct":((total_mv - total_cb) / total_cb * 100)
                                    if not np.isnan(total_cb) and total_cb else np.nan,
        "num_holdings": len(enriched_holdings),
    }
    return enriched_holdings, totals


def build_returns_matrix(enriched_holdings: list[dict], min_history_days: int = 30) -> pd.DataFrame:
    """
    Align daily-close histories of all non-cash holdings on their common
    trading days and return a DataFrame of daily log returns (columns =
    ticker). Assets without enough history are dropped (not fabricated).
    """
    series = {}
    for h in enriched_holdings:
        if h["asset_type"] == "cash":
            continue
        dc = h.get("daily_close")
        if dc is not None and not dc.empty and len(dc) >= min_history_days:
            series[h["ticker"]] = dc

    if not series:
        return pd.DataFrame()

    prices = pd.DataFrame(series).sort_index().dropna(how="all")
    prices = prices.dropna()  # inner-join on common trading days
    if len(prices) < 2:
        return pd.DataFrame()

    returns = np.log(prices / prices.shift(1)).dropna(how="all")
    return returns
