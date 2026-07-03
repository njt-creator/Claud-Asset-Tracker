"""
Portfolio-level risk analytics: covariance/correlation, annualized
volatility & return, parametric + historical VaR/CVaR, concentration,
exposure breakdown, and per-asset risk contribution.

All figures are derived from observed price history only (no
forward-looking assumptions beyond the standard normal-VaR approximation,
which is clearly labeled as such).
"""
import numpy as np
import pandas as pd
from scipy import stats

TRADING_DAYS = 252


def _normalized_weights(weights: dict, allowed: list[str]) -> tuple[list[str], np.ndarray]:
    tickers = [t for t in allowed if t in weights and not np.isnan(weights[t])]
    if not tickers:
        return [], np.array([])
    w = np.array([weights[t] for t in tickers], dtype=float)
    total = w.sum()
    if total:
        w = w / total
    return tickers, w


def covariance_matrix(returns: pd.DataFrame) -> pd.DataFrame:
    """Annualized covariance matrix of daily log returns."""
    if returns.empty:
        return pd.DataFrame()
    return returns.cov() * TRADING_DAYS


def correlation_matrix(returns: pd.DataFrame) -> pd.DataFrame:
    if returns.empty:
        return pd.DataFrame()
    return returns.corr()


def portfolio_volatility(weights: dict, cov: pd.DataFrame) -> float:
    """Annualized portfolio volatility: sqrt(w' Sigma w)."""
    if cov.empty:
        return np.nan
    tickers, w = _normalized_weights(weights, list(cov.columns))
    if not tickers:
        return np.nan
    sigma = cov.loc[tickers, tickers].values
    var = float(w @ sigma @ w.T)
    return float(np.sqrt(max(var, 0.0)))


def portfolio_expected_return(weights: dict, returns: pd.DataFrame) -> float:
    """Annualized portfolio return using each asset's historical mean daily return."""
    if returns.empty:
        return np.nan
    tickers, w = _normalized_weights(weights, list(returns.columns))
    if not tickers:
        return np.nan
    mu = returns[tickers].mean().values * TRADING_DAYS
    return float(w @ mu)


def portfolio_return_series(weights: dict, returns: pd.DataFrame) -> pd.Series:
    """Weighted daily return series of the portfolio over the common history window."""
    if returns.empty:
        return pd.Series(dtype=float)
    tickers, w = _normalized_weights(weights, list(returns.columns))
    if not tickers:
        return pd.Series(dtype=float)
    return (returns[tickers] * w).sum(axis=1)


def parametric_var(port_vol_annual: float, confidence: float = 0.95,
                    horizon_days: int = 1) -> float:
    """
    Variance-covariance (parametric/Gaussian) VaR, as a positive percentage
    of portfolio value. Assumes normally distributed returns -- a
    simplification that understates tail risk for fat-tailed assets like
    crypto; see historical_var/historical_cvar for the empirical estimate.
    """
    if np.isnan(port_vol_annual):
        return np.nan
    z = stats.norm.ppf(confidence)
    daily_vol = port_vol_annual / np.sqrt(TRADING_DAYS)
    return float(z * daily_vol * np.sqrt(horizon_days) * 100)


def historical_var(port_returns: pd.Series, confidence: float = 0.95,
                    horizon_days: int = 1) -> float:
    """Empirical VaR from the realized portfolio return distribution (positive %)."""
    if port_returns.empty:
        return np.nan
    scaled = port_returns * np.sqrt(horizon_days)
    q = float(np.percentile(scaled, (1 - confidence) * 100))
    return float(-q * 100)


def historical_cvar(port_returns: pd.Series, confidence: float = 0.95,
                     horizon_days: int = 1) -> float:
    """Empirical CVaR / Expected Shortfall: mean loss beyond the VaR threshold (positive %)."""
    if port_returns.empty:
        return np.nan
    scaled = port_returns * np.sqrt(horizon_days)
    q = np.percentile(scaled, (1 - confidence) * 100)
    tail = scaled[scaled <= q]
    if tail.empty:
        return np.nan
    return float(-tail.mean() * 100)


def concentration_hhi(weights_pct: dict) -> float:
    """Herfindahl-Hirschman Index of holding weights (0-10000; >2500 = highly concentrated)."""
    w = np.array([v for v in weights_pct.values() if v is not None and not np.isnan(v)])
    if w.sum() == 0:
        return np.nan
    w = w / w.sum() * 100
    return float(np.sum(w ** 2))


def top_n_concentration(weights_pct: dict, n: int = 5) -> float:
    """Combined weight (%) of the n largest positions."""
    w = sorted((v for v in weights_pct.values() if v is not None and not np.isnan(v)), reverse=True)
    return float(sum(w[:n]))


def exposure_breakdown(holdings: list[dict], by: str) -> dict:
    """Sum weight_pct grouped by a holding attribute (e.g. asset_type)."""
    out = {}
    for h in holdings:
        key = h.get(by) or "Unknown"
        w = h.get("weight_pct")
        w = 0.0 if w is None or (isinstance(w, float) and np.isnan(w)) else w
        out[key] = out.get(key, 0.0) + w
    return out


def risk_contribution(weights: dict, cov: pd.DataFrame) -> dict:
    """
    Component risk contribution per asset, as a percentage of total
    portfolio volatility (sums to ~100%). Highlights assets that drive
    portfolio risk disproportionately to their capital weight.
    """
    if cov.empty:
        return {}
    tickers, w = _normalized_weights(weights, list(cov.columns))
    if not tickers:
        return {}
    sigma = cov.loc[tickers, tickers].values
    port_var = float(w @ sigma @ w.T)
    port_vol = np.sqrt(max(port_var, 1e-12))
    marginal = (sigma @ w) / port_vol
    component_pct = (w * marginal) / port_vol * 100
    return {t: float(component_pct[i]) for i, t in enumerate(tickers)}


def compute_portfolio_risk(enriched_holdings: list[dict], returns: pd.DataFrame,
                            confidence_levels: tuple = (0.95, 0.99)) -> dict:
    """Top-level entry point: assemble the full portfolio risk report."""
    weights = {
        h["ticker"]: (h.get("weight_pct") or 0.0) / 100
        for h in enriched_holdings if h["asset_type"] != "cash"
    }

    cov  = covariance_matrix(returns)
    corr = correlation_matrix(returns)
    port_vol         = portfolio_volatility(weights, cov)
    port_ret         = portfolio_expected_return(weights, returns)
    port_ret_series  = portfolio_return_series(weights, returns)

    var_table = {}
    for cl in confidence_levels:
        var_table[cl] = {
            "param_var_1d":  parametric_var(port_vol, cl, 1),
            "param_var_21d": parametric_var(port_vol, cl, 21),
            "hist_var_1d":   historical_var(port_ret_series, cl, 1),
            "hist_cvar_1d":  historical_cvar(port_ret_series, cl, 1),
        }

    weights_pct = {h["ticker"]: h.get("weight_pct", np.nan) for h in enriched_holdings}

    return {
        "weights":                 weights,
        "covariance":              cov,
        "correlation":             corr,
        "portfolio_vol_annual":    port_vol,
        "portfolio_return_annual": port_ret,
        "portfolio_return_series": port_ret_series,
        "var_table":               var_table,
        "hhi":                     concentration_hhi(weights_pct),
        "top5_concentration":      top_n_concentration(weights_pct),
        "exposure_by_type":        exposure_breakdown(enriched_holdings, "asset_type"),
        "risk_contribution":       risk_contribution(weights, cov),
        "returns_history_days":    len(returns),
        "returns_start":           returns.index.min() if not returns.empty else None,
        "returns_end":             returns.index.max() if not returns.empty else None,
    }
