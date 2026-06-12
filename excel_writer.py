"""
Excel workbook builder.  Six sheets:
  1. Global Assets      - ranked by market cap, all metrics
  2. Drawdown Detail    - drawdown drill-down
  3. Volatility Profile - HV at all windows + term structure
  4. 200W MA Monitor    - alert sheet for 200W MA entries
  5. Vol Worm Charts    - embedded HV-history charts for benchmark assets
  6. Metadata           - data sources, methodology, timestamps
"""
import os
import numpy as np
import pandas as pd
import xlsxwriter
from datetime import datetime, timezone

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------
CLR_HEADER_BG  = "#1A1A2E"
CLR_HEADER_FG  = "#E8E8E8"
CLR_ALT_ROW    = "#F5F5F5"
CLR_ALERT_RED  = "#FF4444"
CLR_ALERT_BG   = "#FFF0F0"
CLR_GREEN      = "#00A86B"
CLR_GREEN_PALE = "#E8F5F0"
CLR_YELLOW     = "#FFC107"
CLR_YELLOW_PALE= "#FFFDE7"
CLR_BLUE_PALE  = "#E3F2FD"
CLR_GREY       = "#9E9E9E"
CLR_STABLECOIN = "#E0E0E0"


def _pct_color(value, reverse=False):
    """Return hex color for a percentage value (green/yellow/red)."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    v = float(value)
    if reverse:
        v = -v
    if v > 5:
        return CLR_GREEN
    if v < -5:
        return CLR_ALERT_RED
    return CLR_YELLOW


class WorkbookBuilder:
    def __init__(self, filepath: str, run_ts: datetime):
        os.makedirs(os.path.dirname(filepath), exist_ok=True)
        self.wb  = xlsxwriter.Workbook(filepath, {"nan_inf_to_errors": True})
        self.ts  = run_ts
        self._setup_formats()

    # ------------------------------------------------------------------
    # Format registry
    # ------------------------------------------------------------------
    def _setup_formats(self):
        wb = self.wb
        self.fmt = {
            "header": wb.add_format({
                "bold": True, "bg_color": CLR_HEADER_BG,
                "font_color": CLR_HEADER_FG, "border": 1,
                "text_wrap": True, "valign": "vcenter",
                "align": "center",
            }),
            "subheader": wb.add_format({
                "bold": True, "bg_color": "#2D2D44",
                "font_color": CLR_HEADER_FG, "border": 1,
                "align": "center",
            }),
            "text": wb.add_format({"border": 1}),
            "text_bold": wb.add_format({"bold": True, "border": 1}),
            "number": wb.add_format({"num_format": "#,##0.00", "border": 1}),
            "integer": wb.add_format({"num_format": "#,##0", "border": 1}),
            "pct": wb.add_format({"num_format": "0.00%", "border": 1}),
            "pct_plain": wb.add_format({"num_format": '0.00"%"', "border": 1}),
            "usd_large": wb.add_format({"num_format": '$#,##0.00', "border": 1}),
            "usd_trillions": wb.add_format({"num_format": '$#,##0.000"T"', "border": 1}),
            "usd_billions": wb.add_format({"num_format": '$#,##0.0"B"', "border": 1}),
            "date_fmt": wb.add_format({"num_format": "yyyy-mm-dd", "border": 1}),
            "datetime_fmt": wb.add_format({"num_format": "yyyy-mm-dd hh:mm UTC", "border": 1}),
            "alert_red": wb.add_format({
                "bold": True, "bg_color": CLR_ALERT_BG,
                "font_color": CLR_ALERT_RED, "border": 1,
            }),
            "alert_green": wb.add_format({
                "bold": True, "bg_color": CLR_GREEN_PALE,
                "font_color": CLR_GREEN, "border": 1,
            }),
            "alert_yellow": wb.add_format({
                "bold": True, "bg_color": CLR_YELLOW_PALE,
                "font_color": "#B8860B", "border": 1,
            }),
            "stablecoin": wb.add_format({
                "italic": True, "font_color": CLR_GREY,
                "bg_color": CLR_STABLECOIN, "border": 1,
            }),
            "grey": wb.add_format({"font_color": CLR_GREY, "border": 1}),
            "note": wb.add_format({
                "italic": True, "font_color": CLR_GREY,
                "text_wrap": True, "border": 0,
            }),
            "title": wb.add_format({
                "bold": True, "font_size": 14,
                "font_color": CLR_HEADER_BG,
            }),
        }

    def _write_headers(self, ws, row, cols, heights=None):
        for c, text in enumerate(cols):
            ws.write(row, c, text, self.fmt["header"])
        if heights:
            ws.set_row(row, heights)
        return row + 1

    # ------------------------------------------------------------------
    # Sheet 1: Global Assets
    # ------------------------------------------------------------------
    def write_global_assets(self, df: pd.DataFrame):
        ws = self.wb.add_worksheet("Global Assets")
        ws.freeze_panes(3, 3)  # freeze rank/name/ticker
        ws.set_zoom(85)

        # Title row
        ws.merge_range("A1:X1",
            f"GLOBAL ASSET TRACKER — RANKED BY MARKET CAP  |  "
            f"Updated: {self.ts.strftime('%Y-%m-%d %H:%M UTC')}",
            self.fmt["title"])
        ws.set_row(0, 22)

        # Column definitions: (header_text, col_key, width, format_key)
        COLS = [
            ("Rank",               "rank",                   5,  "integer"),
            ("Asset Name",         "name",                  22,  "text_bold"),
            ("Ticker",             "ticker",                10,  "text"),
            ("Category",           "category",              14,  "text"),
            ("Region",             "region",                12,  "text"),
            ("Price (USD)",        "price_usd",             13,  "usd_large"),
            ("Mkt Cap (USD $B)",   "mcap_b",                15,  "number"),
            ("ATH Price (USD)",    "ath_price",             13,  "usd_large"),
            ("ATH Date",           "ath_date",              11,  "date_fmt"),
            ("Current DD %",       "current_drawdown_pct",  11,  "pct_plain"),
            ("Max DD %",           "max_drawdown_pct",      10,  "pct_plain"),
            ("Curr DD / Max DD %", "dd_vs_max_dd_pct",      14,  "pct_plain"),
            ("200W MA",            "ma_200w",               11,  "usd_large"),
            ("Vs 200W MA %",       "pct_vs_200wma",         12,  "pct_plain"),
            ("200W Alert",         "alert_200wma",          10,  "text"),
            ("HV 10D %",           "HV10D",                  9,  "pct_plain"),
            ("HV 21D %",           "HV21D",                  9,  "pct_plain"),
            ("HV 63D %",           "HV63D",                  9,  "pct_plain"),
            ("HV 126D %",          "HV126D",                 9,  "pct_plain"),
            ("HV 252D %",          "HV252D",                 9,  "pct_plain"),
            ("HV 504D %",          "HV504D",                 9,  "pct_plain"),
            ("Last Price Time",    "last_ts",               18,  "datetime_fmt"),
            ("Src 1",              "source",                10,  "text"),
            ("Quality",            "quality",               14,  "text"),
        ]
        headers = [c[0] for c in COLS]
        ws.set_row(1, 36)  # header row height
        row = self._write_headers(ws, 1, headers)

        for c, (_, _, width, _) in enumerate(COLS):
            ws.set_column(c, c, width)

        # Data rows
        for ridx, asset in df.iterrows():
            is_stable = asset.get("is_stablecoin", False)
            base_fmt  = self.fmt["stablecoin"] if is_stable else self.fmt["text"]

            for c, (_, key, _, fmt_key) in enumerate(COLS):
                val = asset.get(key)

                # Special formatting
                if key == "alert_200wma":
                    if val is True:
                        ws.write(row, c, "BUY ALERT", self.fmt["alert_green"])
                    elif val is False:
                        pct = asset.get("pct_vs_200wma", np.nan)
                        if not np.isnan(pct) and pct < 10:
                            ws.write(row, c, f"WATCH ({pct:.0f}%)", self.fmt["alert_yellow"])
                        else:
                            ws.write(row, c, "", self.fmt["grey"])
                    else:
                        ws.write(row, c, "N/A", self.fmt["grey"])
                    continue

                if key == "quality":
                    qfmt = self.fmt["alert_red"] if val not in ("OK", "STABLECOIN") else base_fmt
                    ws.write(row, c, val or "", qfmt)
                    continue

                if key == "current_drawdown_pct" and val is not None and not (isinstance(val, float) and np.isnan(val)):
                    dd_fmt = self.fmt["alert_red"] if val > 50 else (
                             self.fmt["alert_yellow"] if val > 20 else base_fmt)
                    ws.write(row, c, round(float(val), 2), dd_fmt)
                    continue

                if key == "last_ts" and isinstance(val, datetime):
                    ws.write_datetime(row, c, val.replace(tzinfo=None), self.fmt["datetime_fmt"])
                    continue

                if key == "ath_date" and val is not None:
                    try:
                        d = pd.Timestamp(val)
                        ws.write_datetime(row, c, d.to_pydatetime().replace(tzinfo=None),
                                          self.fmt["date_fmt"])
                    except Exception:
                        ws.write(row, c, str(val), base_fmt)
                    continue

                if val is None or (isinstance(val, float) and np.isnan(val)):
                    ws.write(row, c, "—", self.fmt["grey"])
                    continue

                fmt = self.fmt.get(fmt_key, self.fmt["text"])
                if is_stable:
                    fmt = self.fmt["stablecoin"]

                if isinstance(val, (int, np.integer)):
                    ws.write_number(row, c, int(val), fmt)
                elif isinstance(val, (float, np.floating)):
                    ws.write_number(row, c, float(val), fmt)
                elif isinstance(val, str):
                    ws.write(row, c, val, fmt)
                else:
                    ws.write(row, c, str(val), fmt)

            # Alternate row shading (skip stablecoins which have their own color)
            if not is_stable and row % 2 == 0:
                pass  # xlsxwriter conditional formatting handles this below

            row += 1

        # Autofilter
        ws.autofilter(1, 0, row - 1, len(COLS) - 1)

        # Conditional format: red background for Quality != OK
        ws.conditional_format(2, 23, row - 1, 23, {
            "type": "text", "criteria": "not containing",
            "value": "OK",
            "format": self.wb.add_format({"bg_color": "#FFE8E8"}),
        })

        # Note row
        ws.write(row + 1, 0,
            "NOTES: DD = Drawdown from ATH. HV = Realized (Historical) Volatility, "
            "annualized. 200W MA = 200-Week Simple Moving Average. "
            "Commodity market caps for Gold/Silver estimated from above-ground supply "
            "(World Gold Council / Silver Institute). Stablecoins shaded grey.",
            self.fmt["note"])
        ws.set_row(row + 1, 30)
        ws.merge_range(row + 1, 0, row + 1, len(COLS) - 1, "", self.fmt["note"])
        ws.write(row + 1, 0,
            "NOTES: DD = Drawdown from ATH. HV = Realized (Historical) Volatility (annualized). "
            "200W MA = 200-Week SMA. Commodity market caps: Gold/Silver use above-ground supply estimates "
            "(World Gold Council / Silver Institute). "
            "Implied Volatility (IV) requires options data API; HV shown as proxy. "
            "All prices USD. Stablecoins shaded grey — drawdown metrics not meaningful.",
            self.fmt["note"])

    # ------------------------------------------------------------------
    # Sheet 2: Drawdown Detail
    # ------------------------------------------------------------------
    def write_drawdown_detail(self, df: pd.DataFrame):
        ws = self.wb.add_worksheet("Drawdown Detail")
        ws.freeze_panes(2, 2)
        ws.set_zoom(90)
        ws.merge_range("A1:J1",
            "DRAWDOWN ANALYSIS — Current vs Maximum Historical Drawdown",
            self.fmt["title"])
        ws.set_row(0, 22)

        COLS = [
            ("Rank",               "rank",               5),
            ("Asset",              "name",              22),
            ("Ticker",             "ticker",            10),
            ("Category",           "category",          14),
            ("Price (USD)",        "price_usd",         13),
            ("ATH Price",          "ath_price",         13),
            ("ATH Date",           "ath_date",          11),
            ("Current DD %",       "current_drawdown_pct", 12),
            ("Max DD %",           "max_drawdown_pct",  10),
            ("Curr/Max DD %",      "dd_vs_max_dd_pct",  14),
            ("Context",            "_dd_context",       30),
        ]
        self._write_headers(ws, 1, [c[0] for c in COLS])
        for c, (_, _, w) in enumerate(COLS):
            ws.set_column(c, c, w)

        row = 2
        for _, asset in df.iterrows():
            if asset.get("is_stablecoin"):
                continue
            cur_dd  = asset.get("current_drawdown_pct", np.nan)
            max_dd  = asset.get("max_drawdown_pct",     np.nan)
            ratio   = asset.get("dd_vs_max_dd_pct",     np.nan)

            # Auto-generate context string
            context = ""
            if not np.isnan(cur_dd) and not np.isnan(max_dd) and max_dd > 0:
                if cur_dd < 5:
                    context = "Near ATH — minimal drawdown"
                elif cur_dd < 20:
                    context = f"Moderate pullback; max DD was {max_dd:.0f}%"
                elif cur_dd < 40:
                    context = f"Significant drawdown; {ratio:.0f}% of max DD ({max_dd:.0f}%)"
                elif cur_dd < 60:
                    context = f"Deep drawdown; {ratio:.0f}% of worst case ({max_dd:.0f}%)"
                else:
                    context = f"Severe drawdown — {ratio:.0f}% of max DD ({max_dd:.0f}%)"

            row_data = dict(asset)
            row_data["_dd_context"] = context

            for c, (_, key, _) in enumerate(COLS):
                val = row_data.get(key)
                if key in ("current_drawdown_pct", "max_drawdown_pct", "dd_vs_max_dd_pct"):
                    if val is None or np.isnan(val):
                        ws.write(row, c, "—", self.fmt["grey"])
                    else:
                        dd_fmt = (self.fmt["alert_red"] if val > 50 else
                                  self.fmt["alert_yellow"] if val > 20 else
                                  self.fmt["text"])
                        ws.write_number(row, c, round(float(val), 2), dd_fmt)
                elif key == "ath_date" and val is not None:
                    try:
                        ws.write_datetime(row, c, pd.Timestamp(val).to_pydatetime().replace(tzinfo=None),
                                          self.fmt["date_fmt"])
                    except Exception:
                        ws.write(row, c, str(val), self.fmt["text"])
                elif key in ("price_usd", "ath_price") and val is not None:
                    ws.write_number(row, c, float(val), self.fmt["usd_large"])
                elif val is None or (isinstance(val, float) and np.isnan(val)):
                    ws.write(row, c, "—", self.fmt["grey"])
                elif isinstance(val, (int, float)):
                    ws.write_number(row, c, float(val), self.fmt["number"])
                else:
                    ws.write(row, c, str(val), self.fmt["text"])
            row += 1

    # ------------------------------------------------------------------
    # Sheet 3: Volatility Profile
    # ------------------------------------------------------------------
    def write_volatility_profile(self, df: pd.DataFrame):
        ws = self.wb.add_worksheet("Volatility Profile")
        ws.freeze_panes(2, 2)
        ws.set_zoom(90)
        ws.merge_range("A1:N1",
            "REALIZED VOLATILITY PROFILE — Annualized HV across time windows  "
            "(NOTE: Implied Volatility requires options API — see Metadata sheet)",
            self.fmt["title"])
        ws.set_row(0, 22)

        VOL_HEADERS = ["HV 10D", "HV 21D", "HV 63D", "HV 126D", "HV 252D", "HV 504D"]
        VOL_KEYS    = ["HV10D",  "HV21D",  "HV63D",  "HV126D",  "HV252D",  "HV504D"]
        COLS = [
            ("Rank", "rank", 5), ("Asset", "name", 22), ("Ticker", "ticker", 10),
            ("Category", "category", 14), ("Price", "price_usd", 13),
        ] + [(h, k, 10) for h, k in zip(VOL_HEADERS, VOL_KEYS)] + [
            ("Mkt Cap Rank", "rank", 6),
            ("Vol Worm Shape", "_vol_shape", 20),
        ]
        self._write_headers(ws, 1, [c[0] for c in COLS])
        for c, (_, _, w) in enumerate(COLS):
            ws.set_column(c, c, w)

        row = 2
        for _, asset in df.iterrows():
            vols = [asset.get(k, np.nan) for k in VOL_KEYS]
            valid_vols = [v for v in vols if v is not None and not np.isnan(v)]

            # Describe vol worm shape
            shape = ""
            if len(valid_vols) >= 3:
                if valid_vols[0] > valid_vols[-1] * 1.2:
                    shape = "Inverted (short-term spike)"
                elif valid_vols[-1] > valid_vols[0] * 1.2:
                    shape = "Normal (term premium)"
                else:
                    shape = "Flat"

            for c, (_, key, _) in enumerate(COLS):
                if key == "_vol_shape":
                    ws.write(row, c, shape, self.fmt["text"])
                    continue
                val = asset.get(key)
                if key in VOL_KEYS:
                    if val is None or np.isnan(val):
                        ws.write(row, c, "—", self.fmt["grey"])
                    else:
                        # Color vol: high vol = red, low vol = green
                        v = float(val)
                        if v > 80:
                            fmt = self.fmt["alert_red"]
                        elif v > 40:
                            fmt = self.fmt["alert_yellow"]
                        elif v < 15:
                            fmt = self.fmt["alert_green"]
                        else:
                            fmt = self.fmt["text"]
                        ws.write_number(row, c, v, fmt)
                elif key == "price_usd":
                    if val and not np.isnan(val):
                        ws.write_number(row, c, float(val), self.fmt["usd_large"])
                    else:
                        ws.write(row, c, "—", self.fmt["grey"])
                elif val is None or (isinstance(val, float) and np.isnan(val)):
                    ws.write(row, c, "—", self.fmt["grey"])
                else:
                    ws.write(row, c, str(val) if isinstance(val, str) else float(val),
                             self.fmt["text"] if isinstance(val, str) else self.fmt["number"])
            row += 1

        ws.write(row + 1, 0,
            "Green = HV < 15% (low vol), Yellow = 15-40%, Red = HV > 80% (extreme). "
            "Inverted term structure (short > long) signals elevated near-term uncertainty. "
            "HV = Historical/Realized Volatility. IV (Implied) from options markets is NOT shown — "
            "requires CBOE DataShop, Bloomberg, or similar for equities; Deribit API for crypto.",
            self.fmt["note"])

    # ------------------------------------------------------------------
    # Sheet 4: 200W MA Monitor
    # ------------------------------------------------------------------
    def write_200wma_monitor(self, df: pd.DataFrame):
        ws = self.wb.add_worksheet("200W MA Monitor")
        ws.freeze_panes(2, 2)
        ws.set_zoom(95)
        ws.merge_range("A1:J1",
            "200-WEEK MOVING AVERAGE MONITOR — BUY ALERT: price ≤ 200W MA AND HV21D ≤ 40%",
            self.fmt["title"])
        ws.set_row(0, 22)

        COLS = [
            ("Asset",             "name",              22),
            ("Ticker",            "ticker",            10),
            ("Category",          "category",          14),
            ("Price (USD)",       "price_usd",         13),
            ("200W MA",           "ma_200w",           12),
            ("Vs 200W MA %",      "pct_vs_200wma",     14),
            ("HV 21D %",          "HV21D",             10),
            ("Alert Status",      "alert_200wma",      16),
            ("Current DD %",      "current_drawdown_pct", 12),
            ("Last Update",       "last_ts",           18),
        ]
        self._write_headers(ws, 1, [c[0] for c in COLS])
        for c, (_, _, w) in enumerate(COLS):
            ws.set_column(c, c, w)

        # Sort: alerts first, then by pct_vs_200wma ascending
        sorted_df = df[~df.get("is_stablecoin", pd.Series(False, index=df.index))].copy()
        sorted_df = sorted_df.sort_values("pct_vs_200wma", na_position="last")

        row = 2
        for _, asset in sorted_df.iterrows():
            alert = asset.get("alert_200wma")
            pct   = asset.get("pct_vs_200wma", np.nan)

            for c, (_, key, _) in enumerate(COLS):
                val = asset.get(key)

                if key == "alert_200wma":
                    if val is True:
                        ws.write(row, c, "BUY ALERT", self.fmt["alert_green"])
                    elif val is False:
                        if not (isinstance(pct, float) and np.isnan(pct)) and pct < 0:
                            ws.write(row, c, "BELOW MA", self.fmt["alert_red"])
                        elif not (isinstance(pct, float) and np.isnan(pct)) and pct < 10:
                            ws.write(row, c, f"WATCH", self.fmt["alert_yellow"])
                        else:
                            ws.write(row, c, "Above MA", self.fmt["grey"])
                    else:
                        ws.write(row, c, "N/A", self.fmt["grey"])
                    continue

                if key == "last_ts" and isinstance(val, datetime):
                    ws.write_datetime(row, c, val.replace(tzinfo=None), self.fmt["datetime_fmt"])
                    continue

                if key == "pct_vs_200wma":
                    if val is None or (isinstance(val, float) and np.isnan(val)):
                        ws.write(row, c, "—", self.fmt["grey"])
                    else:
                        v = float(val)
                        fmt = (self.fmt["alert_red"] if v < -10 else
                               self.fmt["alert_yellow"] if v < 0 else
                               self.fmt["alert_green"] if v < 20 else
                               self.fmt["text"])
                        ws.write_number(row, c, round(v, 2), fmt)
                    continue

                if val is None or (isinstance(val, float) and np.isnan(val)):
                    ws.write(row, c, "—", self.fmt["grey"])
                elif isinstance(val, (int, float)):
                    ws.write_number(row, c, float(val), self.fmt["number"])
                else:
                    ws.write(row, c, str(val), self.fmt["text"])
            row += 1

        ws.write(row + 1, 0,
            "BUY ALERT = price ≤ 200W MA AND 21-day HV ≤ 40%. "
            "WATCH = within 10% of 200W MA. Theory: historically strong assets "
            "bought at 200W MA with low volatility often represent high-conviction entries. "
            "This is NOT financial advice — verify all data independently before trading.",
            self.fmt["note"])

    # ------------------------------------------------------------------
    # Sheet 5: Vol Worm Charts
    # ------------------------------------------------------------------
    def write_vol_worm(self, worm_data: dict, daily_close_dict: dict):
        """
        worm_data: {asset_name: {days: vol_pct, ...}}
        daily_close_dict: {asset_name: pd.Series of daily closes}
        Write the volatility term structure + rolling HV chart for key assets.
        """
        ws = self.wb.add_worksheet("Vol Worm")
        ws.set_zoom(85)
        ws.merge_range("A1:Z1",
            "VOLATILITY WORM — Term Structure (current) + Rolling 30D HV History",
            self.fmt["title"])
        ws.set_row(0, 22)

        # -------- Term structure table (current snapshot) --------
        ws.write(2, 0, "CURRENT VOLATILITY TERM STRUCTURE", self.fmt["subheader"])
        ws.merge_range(2, 0, 2, 11, "CURRENT VOLATILITY TERM STRUCTURE", self.fmt["subheader"])

        windows   = [10, 21, 42, 63, 90, 126, 180, 252, 365, 504]
        win_labels = ["10D","21D","42D","63D","90D","126D","180D","252D","365D","504D"]
        headers = ["Asset"] + win_labels
        ws.set_row(3, 24)
        for c, h in enumerate(headers):
            ws.write(3, c, h, self.fmt["header"])
            ws.set_column(c, c, 9 if c > 0 else 22)

        chart_start_row = 4
        asset_rows = []
        row = 4
        for asset_name, worm in worm_data.items():
            ws.write(row, 0, asset_name, self.fmt["text_bold"])
            for c, w in enumerate(windows, start=1):
                vol = worm.get(w, np.nan)
                if vol is None or np.isnan(vol):
                    ws.write(row, c, "—", self.fmt["grey"])
                else:
                    v = float(vol)
                    fmt = (self.fmt["alert_red"] if v > 80 else
                           self.fmt["alert_yellow"] if v > 40 else
                           self.fmt["alert_green"] if v < 15 else
                           self.fmt["text"])
                    ws.write_number(row, c, round(v, 1), fmt)
            asset_rows.append((asset_name, row))
            row += 1

        # -------- Term structure chart --------
        if asset_rows:
            chart = self.wb.add_chart({"type": "line"})
            chart.set_title({"name": "Volatility Term Structure (Realized HV %)"})
            chart.set_x_axis({"name": "Lookback Window"})
            chart.set_y_axis({"name": "Annualized HV (%)"})
            chart.set_size({"width": 720, "height": 360})
            chart.set_style(10)

            for asset_name, ar in asset_rows[:8]:  # max 8 assets on chart
                chart.add_series({
                    "name":       ["Vol Worm", ar, 0],
                    "categories": ["Vol Worm", 3, 1, 3, len(windows)],
                    "values":     ["Vol Worm", ar, 1, ar, len(windows)],
                    "line":       {"width": 2},
                })
            ws.insert_chart(row + 2, 0, chart, {"x_offset": 0, "y_offset": 0})

        # -------- Rolling HV history section --------
        history_row = row + 22
        ws.write(history_row, 0, "ROLLING 30-DAY HV HISTORY (last 3 years)", self.fmt["subheader"])
        ws.merge_range(history_row, 0, history_row, 15,
                       "ROLLING 30-DAY HV HISTORY (last 3 years)", self.fmt["subheader"])
        history_row += 1

        # Write history data for charting
        from metrics import build_vol_history_series
        history_col = 0
        bench_assets = [k for k in daily_close_dict if k in worm_data][:6]

        for asset_name in bench_assets:
            close = daily_close_dict.get(asset_name, pd.Series(dtype=float))
            hv_hist = build_vol_history_series(close, window=30, lookback_years=3)
            if hv_hist.empty:
                continue

            # Write header
            ws.write(history_row, history_col, asset_name, self.fmt["subheader"])
            ws.write(history_row, history_col + 1, "Date",   self.fmt["header"])
            ws.write(history_row, history_col + 2, "HV30D%", self.fmt["header"])
            ws.set_column(history_col + 1, history_col + 1, 12)
            ws.set_column(history_col + 2, history_col + 2, 9)

            data_start = history_row + 1
            for i, (dt, val) in enumerate(hv_hist.items()):
                r = history_row + 1 + i
                try:
                    ws.write_datetime(r, history_col + 1,
                                      pd.Timestamp(dt).to_pydatetime().replace(tzinfo=None),
                                      self.fmt["date_fmt"])
                except Exception:
                    ws.write(r, history_col + 1, str(dt), self.fmt["text"])
                ws.write_number(r, history_col + 2, round(float(val), 2), self.fmt["number"])
            data_end = history_row + len(hv_hist)

            # Embed line chart
            hchart = self.wb.add_chart({"type": "line"})
            hchart.set_title({"name": f"{asset_name} — Rolling 30D HV %"})
            hchart.set_x_axis({"name": "Date", "date_axis": True})
            hchart.set_y_axis({"name": "HV 30D (%)"})
            hchart.set_size({"width": 480, "height": 240})
            hchart.set_style(10)
            hchart.add_series({
                "name":       asset_name,
                "categories": ["Vol Worm", data_start, history_col + 1,
                               data_end,   history_col + 1],
                "values":     ["Vol Worm", data_start, history_col + 2,
                               data_end,   history_col + 2],
                "line":       {"color": "#1565C0", "width": 1.5},
            })
            ws.insert_chart(data_end + 2, history_col,
                            hchart, {"x_offset": 0, "y_offset": 0})

            history_col += 4  # next asset block 4 cols over

        ws.write(0, 13,
            "Volatility Worm: Shows shape of vol term structure. "
            "Inverted = near-term stress. Flat/rising = calm or forward uncertainty. "
            "HV is realized vol. IV from options requires separate data source.",
            self.fmt["note"])

    # ------------------------------------------------------------------
    # Sheet 6: Metadata
    # ------------------------------------------------------------------
    def write_metadata(self, run_ts: datetime, asset_count: dict, errors: list):
        ws = self.wb.add_worksheet("Metadata")
        ws.set_zoom(100)
        ws.set_column(0, 0, 28)
        ws.set_column(1, 1, 70)

        rows = [
            ("GLOBAL ASSET TRACKER", ""),
            ("Run Timestamp (UTC)", run_ts.strftime("%Y-%m-%d %H:%M:%S UTC")),
            ("Data as of", "Closing prices on or before run date"),
            ("", ""),
            ("=== ASSET COUNTS ===", ""),
            ("US Equities",      str(asset_count.get("us_stocks", 0))),
            ("Global Equities",  str(asset_count.get("global_stocks", 0))),
            ("Cryptocurrencies", str(asset_count.get("crypto", 0))),
            ("Commodities",      str(asset_count.get("commodities", 0))),
            ("Indices / ETFs",   str(asset_count.get("indices", 0))),
            ("Total",            str(sum(asset_count.values()))),
            ("", ""),
            ("=== DATA SOURCES ===", ""),
            ("Source 1 (Equities)",  "Yahoo Finance via yfinance library"),
            ("Source 1 (Crypto)",    "CoinGecko public API (no key)"),
            ("Source 1 (Indices)",   "Yahoo Finance (^VIX, ^VIX3M, ^VIX6M, ^VIX1Y)"),
            ("Source 2 (Crypto)",    "Binance REST API (public, price cross-check)"),
            ("Source 2 (Equities)",  "Alpha Vantage (demo key — limited; upgrade for production)"),
            ("", ""),
            ("=== METRICS METHODOLOGY ===", ""),
            ("Market Cap — Equities",   "Yahoo Finance marketCap field (shares * price, USD)"),
            ("Market Cap — Gold",       "Above-ground stock 216,265 tonnes (World Gold Council 2024) × spot price"),
            ("Market Cap — Silver",     "Above-ground stock 1,740,000 tonnes (Silver Institute 2024) × spot price"),
            ("Market Cap — Crypto",     "CoinGecko: circulating supply × current price"),
            ("Market Cap — Other Comm.","N/A — commodities tracked by price only"),
            ("ATH Price",               "All-time high closing price in full available yfinance / CoinGecko history"),
            ("Current Drawdown",        "(ATH − Current Price) / ATH × 100  [%]"),
            ("Max Historical Drawdown", "Rolling-peak trough-to-peak max over full available price history [%]"),
            ("Curr DD / Max DD",        "Current Drawdown ÷ Max Drawdown × 100  [%]"),
            ("HV (Realized Vol)",       "Annualized std dev of log returns over N trading days × √252 × 100 [%]"),
            ("200-Week MA",             "Simple moving average of the most recent 200 weekly closing prices"),
            ("200W MA Alert",           "ALERT when price ≤ 200W MA AND 21D HV ≤ 40%"),
            ("Vol Worm",                "HV at multiple lookback windows (10–504D); rolling 30D HV history chart"),
            ("", ""),
            ("=== LIMITATIONS ===", ""),
            ("Implied Volatility",  "NOT available — requires CBOE DataShop, Bloomberg, or options API (e.g. Tradier, TD Ameritrade, Deribit for crypto)"),
            ("Saudi Aramco (2222.SR)","Data may be sparse or stale; verify independently"),
            ("OTC ADRs (RHHBY etc)","Volume/quote data may lag by 1 day vs primary listing"),
            ("Commodity Market Cap","Estimates only — not investable market cap in strict sense"),
            ("Stablecoins",         "Drawdown/vol metrics not meaningful; excluded from DD/vol analysis"),
            ("", ""),
            ("=== DATA QUALITY FLAGS ===", ""),
            ("OK",                 "Data received; age within 26 hours of closing price"),
            ("STALE(Nh)",          "Last known price is N hours old — may not reflect latest close"),
            ("NO_DATA",            "Could not retrieve any price data from any source"),
            ("STABLECOIN",         "Price pegged — drawdown/vol metrics excluded"),
            ("", ""),
            ("=== USAGE ===", ""),
            ("Update frequency",   "Run main.py once daily after market close to refresh all data"),
            ("Scheduling",         "cron: 0 22 * * 1-5 cd /path && python3 main.py  (10pm UTC, weekdays)"),
            ("Excel file",         "data/asset_tracker.xlsx (overwritten on each run)"),
            ("NOT financial advice","This tracker is for informational purposes only. Verify all data independently."),
        ]

        ws.write(0, 0, "GLOBAL ASSET TRACKER — Data Provenance & Methodology", self.fmt["title"])
        ws.merge_range(0, 0, 0, 1, "GLOBAL ASSET TRACKER — Data Provenance & Methodology",
                       self.fmt["title"])
        ws.set_row(0, 24)

        for i, (label, value) in enumerate(rows, start=1):
            if label.startswith("==="):
                ws.write(i, 0, label, self.fmt["subheader"])
                ws.write(i, 1, value, self.fmt["subheader"])
            elif label == "":
                ws.write(i, 0, "", self.fmt["text"])
                ws.write(i, 1, "", self.fmt["text"])
            else:
                ws.write(i, 0, label, self.fmt["text_bold"])
                ws.write(i, 1, value, self.fmt["text"])

        if errors:
            err_row = len(rows) + 3
            ws.write(err_row, 0, "=== ERRORS / WARNINGS THIS RUN ===", self.fmt["alert_red"])
            ws.merge_range(err_row, 0, err_row, 1, "=== ERRORS / WARNINGS THIS RUN ===",
                           self.fmt["alert_red"])
            for j, err in enumerate(errors, start=1):
                ws.write(err_row + j, 0, str(j), self.fmt["text"])
                ws.write(err_row + j, 1, str(err), self.fmt["alert_red"])

    # ------------------------------------------------------------------
    # Close
    # ------------------------------------------------------------------
    def save(self):
        self.wb.close()
        return self.wb
