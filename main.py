"""
Global Asset Tracker — main orchestrator.
Run once daily (after market close) to refresh the Excel workbook.
Usage:  python3 main.py
"""
import os
import sys
import time
import logging
import warnings
from datetime import datetime, timezone

import numpy as np
import pandas as pd

from config import (
    US_STOCKS, GLOBAL_STOCKS, CRYPTO_ASSETS, COMMODITIES, INDICES,
    VOL_WINDOWS, TROY_OZ_PER_TONNE, OUTPUT_PATH, STABLECOINS,
    HOLDINGS_PATH, RISK_FREE_RATE, VAR_CONFIDENCE_LEVELS,
    REBALANCE_BAND_PCT, MAX_SINGLE_WEIGHT,
)
from fetcher import (
    fetch_yf_batch, fetch_crypto_market, fetch_crypto_history,
    fetch_crypto_weekly, commodity_market_cap_usd, verify_crypto_price,
)
from metrics import calc_asset_metrics, build_vol_history_series
from excel_writer import WorkbookBuilder
import portfolio
import risk as risk_mod
import optimizer
import stress

warnings.filterwarnings("ignore")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)-7s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ============================================================
# Helpers
# ============================================================

def _nan(v):
    return v is None or (isinstance(v, float) and np.isnan(v))


def _fmt_ts(ts):
    if ts is None:
        return None
    if hasattr(ts, "tzinfo") and ts.tzinfo is None:
        ts = ts.replace(tzinfo=timezone.utc)
    return ts


# ============================================================
# Main data assembly
# ============================================================

def build_asset_rows(run_ts: datetime) -> tuple[list[dict], dict, dict, list[str], dict, dict, dict]:
    """
    Fetch all data, compute metrics, return:
      (df, worm_data, daily_close_dict, errors, asset_count, yf_data, cg_data)
    yf_data/cg_data are returned so the portfolio module can reuse already-
    fetched prices/history instead of re-fetching tickers held in both the
    universe and the user's portfolio.
    """
    rows   = []
    errors = []
    worm_data       = {}
    daily_close_dict = {}

    # ----------------------------------------------------------
    # 1. Collect all Yahoo Finance tickers
    # ----------------------------------------------------------
    log.info("=== Collecting Yahoo Finance tickers ===")

    yf_ticker_meta = {}  # ticker -> (name, category, region)

    for ticker, name in US_STOCKS:
        yf_ticker_meta[ticker] = (name, "US Equity", "United States")

    for ticker, name, region in GLOBAL_STOCKS:
        yf_ticker_meta[ticker] = (name, "Global Equity", region)

    for ticker, name, *_ in COMMODITIES:
        yf_ticker_meta[ticker] = (name, "Commodity", "Global")

    for ticker, name in INDICES:
        cat = "Volatility Index" if ticker.startswith("^VIX") else \
              "Index" if ticker.startswith("^") else "Index ETF"
        yf_ticker_meta[ticker] = (name, cat, "Global")

    all_yf_tickers = list(yf_ticker_meta.keys())
    log.info("  %d Yahoo Finance tickers", len(all_yf_tickers))

    # ----------------------------------------------------------
    # 2. Fetch Yahoo Finance data
    # ----------------------------------------------------------
    log.info("=== Fetching Yahoo Finance data ===")
    try:
        yf_data = fetch_yf_batch(all_yf_tickers)
    except Exception as e:
        log.error("Yahoo Finance batch fetch failed: %s", e)
        yf_data = {}
        errors.append(f"Yahoo Finance batch fetch error: {e}")

    # ----------------------------------------------------------
    # 3. Fetch CoinGecko crypto data
    # ----------------------------------------------------------
    log.info("=== Fetching CoinGecko crypto data ===")
    crypto_ids  = [c[0] for c in CRYPTO_ASSETS]
    crypto_meta = {c[0]: (c[1], c[2]) for c in CRYPTO_ASSETS}
    try:
        cg_data = fetch_crypto_market(crypto_ids)
    except Exception as e:
        log.error("CoinGecko fetch failed: %s", e)
        cg_data = {}
        errors.append(f"CoinGecko fetch error: {e}")

    # ----------------------------------------------------------
    # 4. Process Yahoo Finance assets
    # ----------------------------------------------------------
    log.info("=== Computing metrics for YF assets ===")
    commodity_supply = {
        ticker: (supply, src)
        for ticker, name, unit, supply, supply_unit, src in COMMODITIES
    }

    for ticker, (name, category, region) in yf_ticker_meta.items():
        d = yf_data.get(ticker)
        if d is None:
            log.warning("  No data for %s", ticker)
            errors.append(f"No YF data: {ticker}")
            continue

        price = d.get("price_usd")
        if price is None or (isinstance(price, float) and np.isnan(price)):
            log.warning("  No price for %s", ticker)
            errors.append(f"No price: {ticker}")
            continue

        daily  = d.get("daily_close",  pd.Series(dtype=float))
        weekly = d.get("weekly_close", pd.Series(dtype=float))

        # Use daily close for ATH rather than yfinance 52w high
        # (captures true all-time high if history is available)
        try:
            met = calc_asset_metrics(
                daily_close    = daily,
                weekly_close   = weekly,
                current_price  = float(price),
                vol_windows    = VOL_WINDOWS,
            )
        except Exception as e:
            log.warning("  Metrics error %s: %s", ticker, e)
            errors.append(f"Metrics error {ticker}: {e}")
            met = {}

        # Market cap
        mcap_raw = d.get("market_cap_usd")
        if category == "Commodity":
            sup = commodity_supply.get(ticker, (None, None))[0]
            if sup is not None and price is not None:
                mcap_raw = commodity_market_cap_usd(float(price), ticker, sup)

        mcap_b = (mcap_raw / 1e9) if mcap_raw else np.nan

        # Vol worm for reference assets
        label = f"{name} ({ticker})"
        if not daily.empty:
            worm_data[label]        = met.get("vol_worm", {})
            daily_close_dict[label] = daily

        row = {
            "name":      name,
            "ticker":    ticker,
            "category":  category,
            "region":    region,
            "price_usd": float(price),
            "mcap_b":    mcap_b,
            "last_ts":   _fmt_ts(d.get("last_ts")),
            "source":    d.get("source", "Yahoo Finance"),
            "quality":   d.get("quality", "?"),
            "is_stablecoin": False,
            **{k: v for k, v in met.items() if k != "vol_worm"},
        }
        rows.append(row)

    # ----------------------------------------------------------
    # 5. Process crypto assets
    # ----------------------------------------------------------
    log.info("=== Computing metrics for crypto ===")
    for cid, (disp_name, symbol) in crypto_meta.items():
        cg = cg_data.get(cid)
        if cg is None:
            log.warning("  No CoinGecko data for %s", cid)
            errors.append(f"No CoinGecko data: {cid}")
            continue

        price = cg.get("price_usd")
        if price is None:
            continue

        is_stable = cg.get("is_stablecoin", False)

        # Fetch price history from CoinGecko
        log.info("  History: %s", cid)
        daily  = pd.Series(dtype=float)
        weekly = pd.Series(dtype=float)
        if not is_stable:
            try:
                daily  = fetch_crypto_history(cid, days=3650)
                weekly = fetch_crypto_weekly(cid,  weeks=260)
                time.sleep(1.5)  # CoinGecko rate limit
            except Exception as e:
                log.warning("  Crypto history error %s: %s", cid, e)
                errors.append(f"Crypto history {cid}: {e}")

        # Use CoinGecko ATH if we don't have sufficient history
        ath_from_cg   = cg.get("ath_price")
        ath_date_from_cg = cg.get("ath_date_str")

        try:
            met = calc_asset_metrics(
                daily_close   = daily,
                weekly_close  = weekly,
                current_price = float(price),
                vol_windows   = VOL_WINDOWS,
            ) if not is_stable and not daily.empty else {}
        except Exception as e:
            met = {}
            errors.append(f"Metrics error {cid}: {e}")

        # If calculated ATH is NaN (no history), fall back to CoinGecko ATH
        if _nan(met.get("ath_price")) and ath_from_cg:
            met["ath_price"] = float(ath_from_cg)
            if ath_date_from_cg:
                try:
                    met["ath_date"] = datetime.fromisoformat(
                        ath_date_from_cg.replace("Z", "+00:00"))
                except Exception:
                    pass
            if not _nan(met.get("ath_price")):
                from metrics import calc_current_drawdown, calc_max_historical_drawdown
                met["current_drawdown_pct"] = calc_current_drawdown(
                    float(price), met["ath_price"])
                if not daily.empty:
                    met["max_drawdown_pct"] = calc_max_historical_drawdown(daily)
                from metrics import current_vs_max_drawdown
                met["dd_vs_max_dd_pct"] = current_vs_max_drawdown(
                    met.get("current_drawdown_pct", np.nan),
                    met.get("max_drawdown_pct", np.nan),
                )

        # Cross-check price via Binance
        binance_price = None
        if not is_stable:
            try:
                binance_price = verify_crypto_price(symbol)
            except Exception:
                pass

        quality = cg.get("quality", "?")
        if binance_price and price and abs(binance_price - price) / price > 0.02:
            quality = f"PRICE_MISMATCH(CG={price:.2f},BN={binance_price:.2f})"
            errors.append(f"Price mismatch {symbol}: CG={price:.4f} BN={binance_price:.4f}")

        mcap_b = (cg["market_cap_usd"] / 1e9) if cg.get("market_cap_usd") else np.nan

        label = f"{disp_name} ({symbol})"
        if not daily.empty and not is_stable:
            worm_data[label]        = met.get("vol_worm", {})
            daily_close_dict[label] = daily

        row = {
            "name":          disp_name,
            "ticker":        symbol,
            "category":      "Stablecoin" if is_stable else "Cryptocurrency",
            "region":        "Global",
            "price_usd":     float(price),
            "mcap_b":        mcap_b,
            "last_ts":       _fmt_ts(cg.get("last_ts")),
            "source":        "CoinGecko (verified Binance)" if binance_price else "CoinGecko",
            "quality":       quality,
            "is_stablecoin": is_stable,
            **{k: v for k, v in met.items() if k != "vol_worm"},
        }
        rows.append(row)

    # ----------------------------------------------------------
    # 6. Rank by market cap
    # ----------------------------------------------------------
    log.info("=== Ranking by market cap ===")
    df = pd.DataFrame(rows)
    # Put stablecoins at the bottom of the ranking
    df["_sort_mcap"] = df.apply(
        lambda r: -1 if r.get("is_stablecoin") else (r["mcap_b"] if not _nan(r["mcap_b"]) else 0),
        axis=1,
    )
    df = df.sort_values("_sort_mcap", ascending=False).reset_index(drop=True)
    df["rank"] = df.index + 1
    df.drop(columns=["_sort_mcap"], inplace=True)

    asset_count = {
        "us_stocks":    sum(1 for r in rows if r["category"] == "US Equity"),
        "global_stocks":sum(1 for r in rows if r["category"] == "Global Equity"),
        "crypto":       sum(1 for r in rows if r["category"] in ("Cryptocurrency","Stablecoin")),
        "commodities":  sum(1 for r in rows if r["category"] == "Commodity"),
        "indices":      sum(1 for r in rows if r["category"] in ("Index","Index ETF","Volatility Index")),
    }

    return df, worm_data, daily_close_dict, errors, asset_count, yf_data, cg_data


# ============================================================
# Portfolio: holdings, risk, optimization, stress test
# ============================================================

def build_portfolio_report(yf_data: dict, cg_data: dict, errors: list) -> dict:
    """
    Load holdings.csv (if present) and compute the full portfolio report:
    positions/P&L, risk analytics, mean-variance optimization, and
    historical stress tests. Returns {} if no holdings file exists so the
    daily market-data tracker keeps working with zero portfolio setup.
    """
    holdings = portfolio.load_holdings(HOLDINGS_PATH)
    if not holdings:
        log.info("=== No holdings.csv found — skipping portfolio sheets ===")
        return {}

    log.info("=== Pricing %d portfolio holding(s) ===", len(holdings))
    try:
        enriched = portfolio.price_holdings(holdings, yf_cache=yf_data, cg_cache=cg_data)
    except Exception as e:
        log.error("Portfolio pricing failed: %s", e)
        errors.append(f"Portfolio pricing error: {e}")
        return {}

    enriched, totals = portfolio.summarize_portfolio(enriched)
    holdings_by_ticker = {h["ticker"]: h for h in enriched}
    current_weights = {h["ticker"]: (h.get("weight_pct") or 0.0) / 100 for h in enriched}

    log.info("=== Building returns matrix for risk/optimization ===")
    returns = portfolio.build_returns_matrix(enriched)
    if returns.empty:
        log.warning("Insufficient overlapping price history for risk/optimization")
        errors.append("Portfolio: insufficient overlapping price history for risk analytics")

    log.info("=== Computing portfolio risk analytics ===")
    try:
        report = risk_mod.compute_portfolio_risk(enriched, returns, VAR_CONFIDENCE_LEVELS)
    except Exception as e:
        log.error("Portfolio risk calc failed: %s", e)
        errors.append(f"Portfolio risk error: {e}")
        report = {}

    opt_results, frontier, trades = {}, [], {}
    if returns.shape[1] >= 2:
        log.info("=== Running mean-variance optimization ===")
        try:
            opt_results = {
                "Min Volatility": optimizer.min_volatility(returns, max_weight=MAX_SINGLE_WEIGHT),
                "Max Sharpe":     optimizer.max_sharpe(returns, risk_free_rate=RISK_FREE_RATE,
                                                        max_weight=MAX_SINGLE_WEIGHT),
                "Risk Parity":    optimizer.risk_parity(returns),
            }
            opt_results = {k: v for k, v in opt_results.items() if v}
            frontier = optimizer.efficient_frontier(returns, max_weight=MAX_SINGLE_WEIGHT)
            for method, target_w in opt_results.items():
                trades[method] = optimizer.rebalance_trades(
                    current_weights, target_w, holdings_by_ticker,
                    totals.get("total_market_value", 0.0), band_pct=REBALANCE_BAND_PCT,
                )
        except Exception as e:
            log.error("Portfolio optimization failed: %s", e)
            errors.append(f"Portfolio optimization error: {e}")
    else:
        log.info("  Fewer than 2 priced assets with history — skipping optimization")

    log.info("=== Running historical stress scenarios ===")
    try:
        scenario_results = stress.all_historical_scenarios(enriched)
    except Exception as e:
        log.error("Stress test failed: %s", e)
        errors.append(f"Stress test error: {e}")
        scenario_results = []

    return {
        "enriched_holdings": enriched,
        "totals": totals,
        "current_weights": current_weights,
        "risk_report": report,
        "opt_results": opt_results,
        "frontier": frontier,
        "trades": trades,
        "scenario_results": scenario_results,
    }


# ============================================================
# Entry point
# ============================================================

def main():
    run_ts = datetime.now(timezone.utc)
    log.info("=================================================")
    log.info("GLOBAL ASSET TRACKER  —  %s", run_ts.strftime("%Y-%m-%d %H:%M UTC"))
    log.info("=================================================")

    df, worm_data, daily_close_dict, errors, asset_count, yf_data, cg_data = build_asset_rows(run_ts)

    log.info("=== Building Excel workbook ===")
    log.info("  Total assets: %d", len(df))
    log.info("  Breakdown: %s", asset_count)

    wb = WorkbookBuilder(OUTPUT_PATH, run_ts)
    wb.write_global_assets(df)
    log.info("  ✓ Global Assets sheet")
    wb.write_drawdown_detail(df)
    log.info("  ✓ Drawdown Detail sheet")
    wb.write_volatility_profile(df)
    log.info("  ✓ Volatility Profile sheet")
    wb.write_200wma_monitor(df)
    log.info("  ✓ 200W MA Monitor sheet")

    # Vol worm: limit to benchmark assets for chart readability
    bench_keys = [k for k in worm_data if any(b in k for b in [
        "Apple", "NVIDIA", "Microsoft", "S&P", "Bitcoin", "Ethereum",
        "Gold", "Amazon", "Alphabet", "Tesla", "SPY", "QQQ",
    ])][:10]
    bench_worm  = {k: worm_data[k] for k in bench_keys}
    bench_close = {k: daily_close_dict[k] for k in bench_keys if k in daily_close_dict}
    wb.write_vol_worm(bench_worm, bench_close)
    log.info("  ✓ Vol Worm sheet")

    port = build_portfolio_report(yf_data, cg_data, errors)

    wb.write_metadata(run_ts, asset_count, errors)
    log.info("  ✓ Metadata sheet")

    if port:
        wb.write_portfolio_holdings(port["enriched_holdings"], port["totals"])
        log.info("  ✓ Portfolio Holdings sheet")
        wb.write_portfolio_risk(port["risk_report"], port["totals"].get("total_market_value", 0.0),
                                 RISK_FREE_RATE)
        log.info("  ✓ Portfolio Risk sheet")
        wb.write_optimization(port["current_weights"], port["opt_results"],
                               port["frontier"], port["trades"])
        log.info("  ✓ Optimization sheet")
        wb.write_stress_test(port["scenario_results"])
        log.info("  ✓ Stress Test sheet")

    wb.save()
    log.info("=================================================")
    log.info("Output: %s", os.path.abspath(OUTPUT_PATH))
    log.info("Assets: %d total, %d errors", len(df), len(errors))
    if errors:
        log.warning("Errors (%d):", len(errors))
        for e in errors[:10]:
            log.warning("  %s", e)
        if len(errors) > 10:
            log.warning("  ...and %d more (see Metadata sheet)", len(errors) - 10)
    log.info("Done.")
    return len(errors)


if __name__ == "__main__":
    sys.exit(main() > 20)  # exit 1 if more than 20 errors
