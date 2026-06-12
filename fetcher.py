"""
Data fetcher: yfinance (primary) + CoinGecko (crypto primary) with basic
cross-validation to flag stale or suspect data.
"""
import time
import json
import logging
import warnings
from datetime import datetime, timezone
from typing import Optional

import numpy as np
import pandas as pd
import requests
import yfinance as yf

from config import (
    COINGECKO_BASE, COINGECKO_TIMEOUT, TROY_OZ_PER_TONNE,
    MAX_DATA_AGE_HOURS, STABLECOINS
)

warnings.filterwarnings("ignore")
logging.basicConfig(level=logging.INFO, format="%(levelname)s  %(message)s")
log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _utcnow() -> datetime:
    return datetime.now(timezone.utc)


def _age_hours(ts: Optional[datetime]) -> float:
    if ts is None:
        return float("inf")
    if ts.tzinfo is None:
        ts = ts.replace(tzinfo=timezone.utc)
    return (_utcnow() - ts).total_seconds() / 3600


def _cg_get(path: str, params: dict = None) -> dict:
    """CoinGecko GET with retry on rate-limit."""
    url = COINGECKO_BASE + path
    for attempt in range(4):
        try:
            r = requests.get(url, params=params, timeout=COINGECKO_TIMEOUT)
            if r.status_code == 429:
                wait = 30 * (attempt + 1)
                log.warning("CoinGecko rate-limit; sleeping %ds", wait)
                time.sleep(wait)
                continue
            r.raise_for_status()
            return r.json()
        except Exception as e:
            if attempt == 3:
                log.error("CoinGecko %s failed: %s", path, e)
                raise
            time.sleep(5 * (attempt + 1))
    return {}


# ---------------------------------------------------------------------------
# Stock / ETF / Commodity fetcher  (yfinance)
# ---------------------------------------------------------------------------

def fetch_yf_batch(tickers: list[str]) -> dict:
    """
    Download snapshot info + full price history for a list of tickers.
    Returns dict keyed by ticker with:
      price, market_cap, currency, last_ts, history (daily close DataFrame),
      weekly_history (weekly close DataFrame), source, quality_flag
    """
    results = {}
    chunk_size = 50  # yfinance handles batches well up to ~50

    for i in range(0, len(tickers), chunk_size):
        chunk = tickers[i : i + chunk_size]
        log.info("  yfinance batch %d/%d: %s…", i // chunk_size + 1,
                 (len(tickers) - 1) // chunk_size + 1, chunk[:3])

        # Download daily history (max available) for all in chunk at once
        try:
            daily = yf.download(
                chunk, period="max", interval="1d",
                auto_adjust=True, progress=False, threads=True
            )
        except Exception as e:
            log.error("yfinance daily download failed for chunk: %s", e)
            daily = pd.DataFrame()

        try:
            weekly = yf.download(
                chunk, period="max", interval="1wk",
                auto_adjust=True, progress=False, threads=True
            )
        except Exception as e:
            log.error("yfinance weekly download failed: %s", e)
            weekly = pd.DataFrame()

        for ticker in chunk:
            try:
                tkobj = yf.Ticker(ticker)
                info  = tkobj.info or {}
            except Exception:
                info = {}

            # Extract Close series -----------------------------------------
            def _extract_close(df: pd.DataFrame, t: str) -> pd.Series:
                if df.empty:
                    return pd.Series(dtype=float)
                if isinstance(df.columns, pd.MultiIndex):
                    if ("Close", t) in df.columns:
                        return df[("Close", t)].dropna()
                    # try case-insensitive
                    for col in df.columns:
                        if col[0] == "Close" and col[1].upper() == t.upper():
                            return df[col].dropna()
                    return pd.Series(dtype=float)
                else:
                    if "Close" in df.columns:
                        return df["Close"].dropna()
                    return pd.Series(dtype=float)

            daily_close  = _extract_close(daily,  ticker)
            weekly_close = _extract_close(weekly, ticker)

            # Current price (most recent daily close) ----------------------
            price = None
            last_ts = None
            if not daily_close.empty:
                price   = float(daily_close.iloc[-1])
                last_ts = pd.Timestamp(daily_close.index[-1]).to_pydatetime()
                if last_ts.tzinfo is None:
                    last_ts = last_ts.replace(tzinfo=timezone.utc)

            # Fallback to yfinance info fields
            if price is None or price == 0:
                price = (
                    info.get("currentPrice")
                    or info.get("regularMarketPrice")
                    or info.get("previousClose")
                    or info.get("bid")
                )

            # Market cap from info
            market_cap = info.get("marketCap")  # in native currency (usually USD)

            # Currency
            currency = info.get("currency", "USD")

            # Convert non-USD prices to USD if needed (best effort)
            fx_rate = 1.0
            if currency and currency.upper() not in ("USD", "USX", ""):
                try:
                    fx_ticker  = f"{currency}USD=X"
                    fx_df = yf.download(fx_ticker, period="5d", interval="1d",
                                        auto_adjust=True, progress=False)
                    if not fx_df.empty:
                        fx_rate = float(fx_df["Close"].dropna().iloc[-1])
                except Exception:
                    pass

            price_usd = (price * fx_rate) if price else None
            mcap_usd  = (market_cap * fx_rate) if market_cap else None

            # Data quality flag
            age = _age_hours(last_ts)
            if price_usd is None:
                quality = "NO_DATA"
            elif age > MAX_DATA_AGE_HOURS:
                quality = f"STALE({age:.0f}h)"
            else:
                quality = "OK"

            results[ticker] = {
                "price_usd":      price_usd,
                "market_cap_usd": mcap_usd,
                "currency":       currency,
                "fx_rate":        fx_rate,
                "last_ts":        last_ts,
                "daily_close":    daily_close,
                "weekly_close":   weekly_close,
                "source":         "Yahoo Finance",
                "quality":        quality,
                "yf_info":        {k: info.get(k) for k in [
                    "longName", "sector", "industry", "country",
                    "sharesOutstanding", "fullTimeEmployees",
                    "52WeekHigh", "52WeekLow", "trailingPE",
                    "forwardPE", "dividendYield", "beta",
                ]},
            }

        time.sleep(0.5)  # polite pause between batches

    return results


# ---------------------------------------------------------------------------
# CoinGecko crypto fetcher
# ---------------------------------------------------------------------------

def fetch_crypto_market(ids: list[str]) -> dict:
    """
    Fetch current market data from CoinGecko for a list of coin IDs.
    Returns dict keyed by coingecko_id.
    """
    log.info("  CoinGecko market data for %d coins…", len(ids))
    results = {}
    per_page = 100

    # Fetch current prices / market caps
    try:
        data = _cg_get("/coins/markets", params={
            "vs_currency":    "usd",
            "ids":            ",".join(ids),
            "order":          "market_cap_desc",
            "per_page":       per_page,
            "page":           1,
            "sparkline":      False,
            "price_change_percentage": "1h,24h,7d,30d",
        })
    except Exception as e:
        log.error("CoinGecko markets fetch failed: %s", e)
        return {}

    for coin in data:
        cid = coin.get("id")
        if not cid:
            continue

        last_updated_str = coin.get("last_updated")
        last_ts = None
        if last_updated_str:
            try:
                last_ts = datetime.fromisoformat(last_updated_str.replace("Z", "+00:00"))
            except Exception:
                pass

        age    = _age_hours(last_ts)
        is_stable = cid in STABLECOINS

        if coin.get("current_price") is None:
            quality = "NO_DATA"
        elif age > MAX_DATA_AGE_HOURS:
            quality = f"STALE({age:.0f}h)"
        else:
            quality = "STABLECOIN" if is_stable else "OK"

        results[cid] = {
            "name":              coin.get("name"),
            "symbol":            (coin.get("symbol") or "").upper(),
            "price_usd":         coin.get("current_price"),
            "market_cap_usd":    coin.get("market_cap"),
            "ath_price":         coin.get("ath"),
            "ath_date_str":      coin.get("ath_date"),
            "atl_price":         coin.get("atl"),
            "circulating_supply":coin.get("circulating_supply"),
            "total_supply":      coin.get("total_supply"),
            "volume_24h":        coin.get("total_volume"),
            "pct_chg_24h":       coin.get("price_change_percentage_24h"),
            "pct_chg_7d":        coin.get("price_change_percentage_7d_in_currency"),
            "pct_chg_30d":       coin.get("price_change_percentage_30d_in_currency"),
            "last_ts":           last_ts,
            "source":            "CoinGecko",
            "quality":           quality,
            "is_stablecoin":     is_stable,
        }
        time.sleep(0.1)

    return results


def fetch_crypto_history(coin_id: str, days: int = 1825) -> pd.Series:
    """
    Fetch daily close history from CoinGecko for one coin.
    Returns pd.Series indexed by date.
    """
    try:
        data = _cg_get(f"/coins/{coin_id}/market_chart", params={
            "vs_currency": "usd",
            "days":        days,
            "interval":    "daily",
        })
        prices = data.get("prices", [])
        if not prices:
            return pd.Series(dtype=float)
        ts_ms, vals = zip(*prices)
        idx = pd.to_datetime([t / 1000 for t in ts_ms], unit="s", utc=True)
        s   = pd.Series(list(vals), index=idx, name=coin_id, dtype=float)
        return s.resample("1D").last().dropna()
    except Exception as e:
        log.warning("CoinGecko history for %s failed: %s", coin_id, e)
        return pd.Series(dtype=float)


def fetch_crypto_weekly(coin_id: str, weeks: int = 260) -> pd.Series:
    """Weekly close from CoinGecko history (resampled from daily)."""
    daily = fetch_crypto_history(coin_id, days=weeks * 7 + 30)
    if daily.empty:
        return pd.Series(dtype=float)
    return daily.resample("1W").last().dropna()


# ---------------------------------------------------------------------------
# Commodity implied market-cap helper
# ---------------------------------------------------------------------------

def commodity_market_cap_usd(price_usd: float, ticker: str,
                              supply_tonnes: float) -> Optional[float]:
    """
    Estimate market cap for gold/silver using above-ground supply.
    price_usd: spot price per troy oz
    supply_tonnes: estimated above-ground stock in metric tonnes
    Returns USD market cap.
    """
    if supply_tonnes is None or price_usd is None:
        return None
    total_oz = supply_tonnes * TROY_OZ_PER_TONNE
    return total_oz * price_usd


# ---------------------------------------------------------------------------
# Secondary price verification (Binance for crypto, cross-check)
# ---------------------------------------------------------------------------

def verify_crypto_price(symbol: str) -> Optional[float]:
    """
    Cross-check spot price via Binance public API (USDT pair).
    Returns price or None on failure. No auth needed.
    """
    sym = symbol.upper()
    if sym in ("USDT", "USDC", "BUSD", "DAI"):
        return 1.0  # stablecoins
    pair = f"{sym}USDT"
    try:
        r = requests.get(
            "https://api.binance.com/api/v3/ticker/price",
            params={"symbol": pair},
            timeout=10,
        )
        r.raise_for_status()
        return float(r.json()["price"])
    except Exception:
        try:
            # Try USDC pair as fallback
            r = requests.get(
                "https://api.binance.com/api/v3/ticker/price",
                params={"symbol": f"{sym}USDC"},
                timeout=10,
            )
            r.raise_for_status()
            return float(r.json()["price"])
        except Exception:
            return None


def verify_stock_price_alpha(ticker: str, api_key: str = "demo") -> Optional[float]:
    """
    Alpha Vantage quote for secondary verification (demo key = limited).
    Returns close price or None.
    """
    try:
        url = (
            f"https://www.alphavantage.co/query"
            f"?function=GLOBAL_QUOTE&symbol={ticker}&apikey={api_key}"
        )
        r = requests.get(url, timeout=10)
        r.raise_for_status()
        gq = r.json().get("Global Quote", {})
        price_str = gq.get("05. price")
        return float(price_str) if price_str else None
    except Exception:
        return None
