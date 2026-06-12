"""
Financial metrics: drawdown analysis, volatility, moving averages.
All calculations use only observed price history - no fabricated values.
"""
import numpy as np
import pandas as pd
from typing import Optional


# ---------------------------------------------------------------------------
# Drawdown metrics
# ---------------------------------------------------------------------------

def calc_all_time_high(prices: pd.Series) -> tuple[float, pd.Timestamp]:
    """Return (ATH_price, ATH_date) from a price series."""
    if prices.empty:
        return np.nan, pd.NaT
    idx = prices.idxmax()
    return float(prices[idx]), idx


def calc_current_drawdown(current_price: float, ath: float) -> float:
    """Current drawdown from ATH as a positive percentage."""
    if ath is None or ath == 0 or np.isnan(ath):
        return np.nan
    dd = (ath - current_price) / ath * 100
    return max(0.0, float(dd))


def calc_max_historical_drawdown(prices: pd.Series) -> float:
    """
    Maximum peak-to-trough drawdown in price history (positive %).
    Uses the standard rolling-max method.
    """
    if prices.empty or len(prices) < 2:
        return np.nan
    p = prices.dropna()
    if len(p) < 2:
        return np.nan
    rolling_max  = p.cummax()
    drawdowns    = (p - rolling_max) / rolling_max * 100  # negative values
    max_dd       = float(drawdowns.min())  # most negative
    return abs(max_dd)


def calc_drawdown_series(prices: pd.Series) -> pd.Series:
    """Rolling drawdown from peak at each point (positive %)."""
    if prices.empty:
        return pd.Series(dtype=float)
    p = prices.dropna()
    rolling_max = p.cummax()
    dd = (p - rolling_max) / rolling_max * -100
    return dd.clip(lower=0)


def current_vs_max_drawdown(current_dd: float, max_dd: float) -> float:
    """
    Current drawdown as a % of the maximum historical drawdown.
    e.g. current_dd=50%, max_dd=83% -> 60.2%
    """
    if np.isnan(current_dd) or np.isnan(max_dd) or max_dd == 0:
        return np.nan
    return current_dd / max_dd * 100


# ---------------------------------------------------------------------------
# Volatility metrics
# ---------------------------------------------------------------------------

def calc_log_returns(prices: pd.Series) -> pd.Series:
    """Log returns from a price series."""
    p = prices.dropna()
    return np.log(p / p.shift(1)).dropna()


def calc_realized_vol(prices: pd.Series, window: int,
                      annualize_factor: int = 252) -> float:
    """
    Annualized realized (historical) volatility using trailing `window` days.
    Returns percentage (e.g. 25.3 means 25.3% annualized vol).
    """
    rets = calc_log_returns(prices)
    if len(rets) < window:
        return np.nan
    tail  = rets.tail(window)
    std   = float(tail.std(ddof=1))
    return std * np.sqrt(annualize_factor) * 100


def calc_vol_series(prices: pd.Series, window: int = 30,
                    annualize_factor: int = 252) -> pd.Series:
    """
    Rolling annualized realized volatility time series.
    Returns a Series of percentages (for charting the vol worm).
    """
    rets = calc_log_returns(prices)
    if rets.empty:
        return pd.Series(dtype=float)
    roll_std = rets.rolling(window=window, min_periods=max(5, window // 2)).std(ddof=1)
    return (roll_std * np.sqrt(annualize_factor) * 100).dropna()


def calc_all_vol_windows(prices: pd.Series, windows: dict) -> dict:
    """
    Calculate realized vol for all specified windows.
    windows: dict of {label: days}
    Returns dict of {label: vol_pct_float}
    """
    out = {}
    for label, days in windows.items():
        out[label] = calc_realized_vol(prices, days)
    return out


# ---------------------------------------------------------------------------
# Moving averages
# ---------------------------------------------------------------------------

def calc_200_week_ma(weekly_prices: pd.Series) -> float:
    """
    200-week simple moving average of the most recent 200 weekly closes.
    Returns the MA value or NaN if insufficient data.
    """
    w = weekly_prices.dropna()
    if len(w) < 50:  # need at least 50 weeks to be meaningful
        return np.nan
    return float(w.tail(200).mean())


def price_vs_200wma(price: float, ma200w: float) -> float:
    """
    Percentage above (+) or below (-) the 200-week MA.
    e.g. +15.3 means 15.3% above MA, -8.2 means 8.2% below.
    """
    if np.isnan(ma200w) or ma200w == 0:
        return np.nan
    return (price - ma200w) / ma200w * 100


def is_200wma_alert(price: float, ma200w: float, vol_pct: float,
                    vol_threshold: float = 40.0) -> bool:
    """
    Alert condition: price <= 200W MA AND 30-day HV <= vol_threshold.
    Signals a potentially favorable long entry.
    Returns True = BUY ALERT, False = no alert, None = insufficient data.
    """
    if any(v is None or (isinstance(v, float) and np.isnan(v))
           for v in [price, ma200w, vol_pct]):
        return None
    below_ma  = price <= ma200w
    low_vol   = vol_pct <= vol_threshold
    return below_ma and low_vol


# ---------------------------------------------------------------------------
# Volatility term structure ("worm" data)
# ---------------------------------------------------------------------------

def build_vol_term_structure(prices: pd.Series,
                             windows: list[int] = None) -> dict:
    """
    Build the volatility "worm" - HV at multiple lookback windows for
    the current moment, showing the shape of the vol term structure.
    Returns dict {days: vol_pct}.
    """
    if windows is None:
        windows = [10, 21, 42, 63, 90, 126, 180, 252, 365, 504]
    out = {}
    for w in windows:
        out[w] = calc_realized_vol(prices, w)
    return out


def build_vol_history_series(prices: pd.Series, window: int = 30,
                              lookback_years: int = 3) -> pd.Series:
    """
    Rolling `window`-day HV over the past `lookback_years` years.
    Used to draw the historical volatility worm chart.
    Returns pd.Series with DatetimeIndex.
    """
    cutoff = prices.index[-1] - pd.DateOffset(years=lookback_years) \
             if not prices.empty else None
    if cutoff is None or prices.empty:
        return pd.Series(dtype=float)
    subset = prices[prices.index >= cutoff]
    return calc_vol_series(subset, window=window)


# ---------------------------------------------------------------------------
# Summary stats
# ---------------------------------------------------------------------------

def calc_asset_metrics(
    daily_close: pd.Series,
    weekly_close: pd.Series,
    current_price: float,
    vol_windows: dict,
    alert_vol_threshold: float = 40.0,
) -> dict:
    """
    Compute all derived metrics for a single asset.
    Returns flat dict suitable for DataFrame row.
    """
    out = {}

    # ATH / drawdown
    ath_price, ath_date = calc_all_time_high(daily_close)
    out["ath_price"]   = ath_price
    out["ath_date"]    = ath_date if not pd.isnull(ath_date) else None
    cur_dd  = calc_current_drawdown(current_price, ath_price)
    max_dd  = calc_max_historical_drawdown(daily_close)
    out["current_drawdown_pct"] = cur_dd
    out["max_drawdown_pct"]     = max_dd
    out["dd_vs_max_dd_pct"]     = current_vs_max_drawdown(cur_dd, max_dd)

    # Realized volatility
    vols = calc_all_vol_windows(daily_close, vol_windows)
    out.update(vols)  # adds HV10D, HV21D, … keys

    # 200-week MA
    ma200w = calc_200_week_ma(weekly_close)
    pct_vs = price_vs_200wma(current_price, ma200w) if current_price else np.nan
    alert  = is_200wma_alert(
        current_price, ma200w, vols.get("HV21D", np.nan), alert_vol_threshold
    )
    out["ma_200w"]         = ma200w
    out["pct_vs_200wma"]   = pct_vs
    out["alert_200wma"]    = alert  # True/False/None

    # Volatility term structure (worm snapshot)
    worm = build_vol_term_structure(daily_close)
    out["vol_worm"] = worm  # stored as dict; extracted separately for charting

    return out
