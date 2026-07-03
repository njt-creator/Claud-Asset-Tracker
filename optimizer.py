"""
Mean-variance portfolio construction (Markowitz) and rebalancing trade
generation. Long-only by default with a per-asset weight cap to avoid
degenerate all-in-one-asset solutions.
"""
import logging

import numpy as np
import pandas as pd
from scipy.optimize import minimize

log = logging.getLogger(__name__)

TRADING_DAYS = 252


def _prep(returns: pd.DataFrame):
    tickers = list(returns.columns)
    mu  = returns.mean().values * TRADING_DAYS
    cov = returns.cov().values * TRADING_DAYS
    return tickers, mu, cov


def _bounds(n: int, allow_short: bool, max_weight: float):
    lo = -max_weight if allow_short else 0.0
    return tuple((lo, max_weight) for _ in range(n))


def _solve(objective, n: int, allow_short: bool, max_weight: float,
           extra_constraints: list = None) -> np.ndarray:
    x0 = np.full(n, 1.0 / n)
    cons = [{"type": "eq", "fun": lambda w: np.sum(w) - 1.0}]
    if extra_constraints:
        cons.extend(extra_constraints)
    res = minimize(objective, x0, method="SLSQP",
                    bounds=_bounds(n, allow_short, max_weight),
                    constraints=cons, options={"maxiter": 500, "ftol": 1e-10})
    if not res.success:
        log.warning("Optimizer did not converge: %s", res.message)
        return None
    return res.x


def min_volatility(returns: pd.DataFrame, allow_short: bool = False,
                    max_weight: float = 1.0) -> dict:
    """Global minimum-variance portfolio."""
    tickers, mu, cov = _prep(returns)
    n = len(tickers)
    if n == 0:
        return {}
    x = _solve(lambda w: w @ cov @ w, n, allow_short, max_weight)
    return dict(zip(tickers, x)) if x is not None else {}


def max_sharpe(returns: pd.DataFrame, risk_free_rate: float = 0.045,
               allow_short: bool = False, max_weight: float = 1.0) -> dict:
    """Tangency portfolio: maximize (return - rf) / volatility."""
    tickers, mu, cov = _prep(returns)
    n = len(tickers)
    if n == 0:
        return {}

    def neg_sharpe(w):
        ret = w @ mu
        vol = np.sqrt(max(w @ cov @ w, 1e-12))
        return -(ret - risk_free_rate) / vol

    x = _solve(neg_sharpe, n, allow_short, max_weight)
    return dict(zip(tickers, x)) if x is not None else {}


def target_return(returns: pd.DataFrame, target: float, allow_short: bool = False,
                   max_weight: float = 1.0) -> dict:
    """Minimum-variance portfolio subject to hitting a specific annualized return."""
    tickers, mu, cov = _prep(returns)
    n = len(tickers)
    if n == 0:
        return {}
    ret_constraint = [{"type": "eq", "fun": lambda w: w @ mu - target}]
    x = _solve(lambda w: w @ cov @ w, n, allow_short, max_weight, ret_constraint)
    return dict(zip(tickers, x)) if x is not None else {}


def risk_parity(returns: pd.DataFrame) -> dict:
    """
    Equal risk contribution portfolio: every asset contributes the same
    share of total portfolio variance. Long-only by construction.
    """
    tickers, mu, cov = _prep(returns)
    n = len(tickers)
    if n == 0:
        return {}

    def rc_objective(w):
        port_var = w @ cov @ w
        marginal = cov @ w
        rc = w * marginal
        target = port_var / n
        return float(np.sum((rc - target) ** 2))

    x0 = np.full(n, 1.0 / n)
    cons = [{"type": "eq", "fun": lambda w: np.sum(w) - 1.0}]
    bounds = tuple((1e-4, 1.0) for _ in range(n))
    res = minimize(rc_objective, x0, method="SLSQP", bounds=bounds,
                    constraints=cons, options={"maxiter": 500, "ftol": 1e-12})
    if not res.success:
        log.warning("Risk-parity optimizer did not converge: %s", res.message)
        return {}
    return dict(zip(tickers, res.x))


def efficient_frontier(returns: pd.DataFrame, n_points: int = 15,
                        allow_short: bool = False, max_weight: float = 1.0) -> list[dict]:
    """Sweep target returns between the lowest- and highest-return assets to trace the frontier."""
    tickers, mu, cov = _prep(returns)
    if not tickers:
        return []
    lo, hi = float(mu.min()), float(mu.max())
    if lo == hi:
        return []
    margin = (hi - lo) * 0.03  # avoid exact endpoints, often infeasible under max_weight
    frontier = []
    for t in np.linspace(lo + margin, hi - margin, n_points):
        w = target_return(returns, t, allow_short, max_weight)
        if not w:
            continue
        wv = np.array([w[tk] for tk in tickers])
        frontier.append({
            "target_return": float(wv @ mu),
            "volatility":    float(np.sqrt(max(wv @ cov @ wv, 0.0))),
            "weights":       w,
        })
    return frontier


def rebalance_trades(current_weights: dict, target_weights: dict,
                      holdings_by_ticker: dict, total_value: float,
                      band_pct: float = 2.0) -> list[dict]:
    """
    Compare current vs. target weights and generate BUY/SELL suggestions.
    Drift smaller than band_pct is ignored to avoid noise trades.
    current_weights/target_weights are fractional (0-1); holdings_by_ticker
    maps ticker -> enriched holding dict (needs "price").
    """
    trades = []
    for t in sorted(set(current_weights) | set(target_weights)):
        cur_w = current_weights.get(t, 0.0) * 100
        tgt_w = target_weights.get(t, 0.0) * 100
        drift = tgt_w - cur_w
        if abs(drift) < band_pct:
            continue

        dollar_amount = drift / 100 * total_value
        price = holdings_by_ticker.get(t, {}).get("price", np.nan)
        price_ok = price is not None and not (isinstance(price, float) and np.isnan(price)) and price > 0
        shares = abs(dollar_amount) / price if price_ok else np.nan

        trades.append({
            "ticker":             t,
            "current_weight_pct": cur_w,
            "target_weight_pct":  tgt_w,
            "drift_pct":          drift,
            "action":             "BUY" if drift > 0 else "SELL",
            "dollar_amount":      abs(dollar_amount),
            "shares":             shares,
        })

    trades.sort(key=lambda x: abs(x["drift_pct"]), reverse=True)
    return trades
