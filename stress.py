"""
Stress testing: replay real historical crisis windows against each
holding's own observed price history (no fabricated shock magnitudes),
plus a custom what-if shock tool for hypothetical scenarios.

Assets without price history covering a given window (e.g. crypto during
the 2008 GFC) are excluded from that scenario and flagged as uncovered
rather than assigned an assumed return.
"""
import numpy as np
import pandas as pd

# (scenario name -> (start date, end date)), well-known drawdown windows.
HISTORICAL_SCENARIOS = {
    "2008 Global Financial Crisis": ("2007-10-09", "2009-03-09"),
    "2011 US Debt Downgrade":       ("2011-07-22", "2011-10-03"),
    "2018 Q4 Selloff":              ("2018-09-20", "2018-12-24"),
    "2020 COVID-19 Crash":          ("2020-02-19", "2020-03-23"),
    "2022 Rate-Hike Bear Market":   ("2022-01-03", "2022-10-12"),
}


def _window_return(daily_close: pd.Series, start: str, end: str) -> float:
    if daily_close is None or daily_close.empty:
        return np.nan
    start_ts, end_ts = pd.Timestamp(start), pd.Timestamp(end)
    window = daily_close[(daily_close.index >= start_ts) & (daily_close.index <= end_ts)]
    if len(window) < 2:
        return np.nan
    return float((window.iloc[-1] / window.iloc[0] - 1) * 100)


def historical_scenario_impact(enriched_holdings: list[dict], scenario_name: str) -> dict:
    """Apply one named historical window to every holding's own price history."""
    start, end = HISTORICAL_SCENARIOS[scenario_name]

    total_mv = float(sum(
        h["market_value"] for h in enriched_holdings
        if not (isinstance(h.get("market_value"), float) and np.isnan(h["market_value"]))
    ))

    per_asset, total_impact, covered_mv = {}, 0.0, 0.0
    for h in enriched_holdings:
        mv = h.get("market_value")
        if mv is None or (isinstance(mv, float) and np.isnan(mv)):
            continue

        if h["asset_type"] == "cash":
            ret, covered = 0.0, True
        else:
            ret = _window_return(h.get("daily_close"), start, end)
            covered = not np.isnan(ret)

        if not covered:
            per_asset[h["ticker"]] = {"return_pct": np.nan, "impact_usd": np.nan, "covered": False}
            continue

        impact = mv * ret / 100
        per_asset[h["ticker"]] = {"return_pct": ret, "impact_usd": impact, "covered": True}
        total_impact += impact
        covered_mv += mv

    return {
        "scenario":           scenario_name,
        "window":              (start, end),
        "per_asset":           per_asset,
        "total_impact_usd":    total_impact,
        "total_impact_pct":    (total_impact / total_mv * 100) if total_mv else np.nan,
        "coverage_pct":        (covered_mv / total_mv * 100) if total_mv else np.nan,
        "total_market_value":  total_mv,
    }


def all_historical_scenarios(enriched_holdings: list[dict]) -> list[dict]:
    return [historical_scenario_impact(enriched_holdings, name) for name in HISTORICAL_SCENARIOS]


def custom_shock(enriched_holdings: list[dict], shocks_by_key: dict, key: str = "asset_type") -> dict:
    """
    Apply a user-defined percentage shock per group, e.g.
    {"equity": -30, "crypto": -50, "etf": -25} with key="asset_type".
    Groups not present in shocks_by_key are assumed unaffected (0%).
    """
    total_mv = float(sum(
        h["market_value"] for h in enriched_holdings
        if not (isinstance(h.get("market_value"), float) and np.isnan(h["market_value"]))
    ))

    per_asset, total_impact = {}, 0.0
    for h in enriched_holdings:
        mv = h.get("market_value")
        if mv is None or (isinstance(mv, float) and np.isnan(mv)):
            continue
        shock_pct = shocks_by_key.get(h.get(key), 0.0)
        impact = mv * shock_pct / 100
        per_asset[h["ticker"]] = {"shock_pct": shock_pct, "impact_usd": impact}
        total_impact += impact

    return {
        "scenario":           "Custom Shock",
        "shocks":              shocks_by_key,
        "per_asset":           per_asset,
        "total_impact_usd":    total_impact,
        "total_impact_pct":    (total_impact / total_mv * 100) if total_mv else np.nan,
        "total_market_value":  total_mv,
    }
