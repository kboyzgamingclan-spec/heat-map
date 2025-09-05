
# macro_heatmap.py
# -*- coding: utf-8 -*-

"""
A complete, ready-to-run script that builds a heatmap table like the provided
image. It automatically fetches live market data and macro indicators, scores
them (-2..+2), and outputs a styled HTML/Excel heatmap with "Bias" and "Score"
for many assets: SPX500, NASDAQ, commodities, crypto, and multiple FX pairs.

----------------------------------
Quick start
----------------------------------
1) Install dependencies:
   pip install -r requirements.txt

2) (Optional) Add TradingEconomics API key/secret if you have them.
   By default, the script will try the public "guest:guest" credentials,
   which work for many indicators but are rate limited.

   Set environment variables before running (recommended):
     export TE_KEY="guest"
     export TE_SECRET="guest"

3) Run:
   python macro_heatmap.py

4) Outputs (in the script folder):
   - TopSetups.html  (styled heatmap identical in structure to your screenshot)
   - TopSetups.xlsx  (Excel with same coloring)
   - TopSetups.csv   (raw numeric table)

----------------------------------
Notes
----------------------------------
- Internet is required to fetch live data.
- If some sources are temporarily unavailable, the script gracefully fills
  missing fields with 0 (neutral) and continues.
- Retail positioning is built to support Myfxbook/IG if you provide credentials.
  By default it's left neutral (0) to keep the system fully automated out-of-the-box.

----------------------------------
Scoring (default, tweak as you like)
----------------------------------
All sub-scores are in [-2, -1, 0, +1, +2] and summed into a total "Score".
Bias buckets:
   score ≥ 10  -> Very Bullish
   5 ≤ score < 10 -> Bullish
   -4 ≤ score ≤ 4 -> Neutral
   -9 ≤ score ≤ -5 -> Bearish
   score ≤ -10 -> Very Bearish

Component scores:
- COT (weekly): normalized difference between Non-Commercial Long and Short.
- Retail Pos: contrarian score from retail long% (requires provider; else 0).
- Seasonality: average monthly return (last 10y) quantized to [-2..2].
- Trend: price vs 50/200DMA and 14-day momentum.
- Macro (per country): GDP, mPMI, sPMI, Retail Sales, Inflation (YoY), 
  Employment Change (or NFP), Unemployment Rate, Interest Rate. 
  Each indicator is quantized using z-scores / directionality expectations.

FX pairs: macro_strength(base) - macro_strength(quote)

You can modify weights in CONFIG["weights"].
"""

import os
import io
import math
import time
import json
import requests
import datetime as dt
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import yfinance as yf

# -----------------------------
# Config
# -----------------------------
CONFIG = {
    "assets": [
        # Indices & others
        "SPX500", "NASDAQ", "DOW", "USOIL", "GOLD", "COPPER", "BITCOIN",
        # Major FX
        "EURUSD", "GBPUSD", "USDJPY", "USDCHF", "USDCAD", "AUDUSD", "NZDUSD",
        # Crosses
        "EURGBP", "EURNZD", "AUDNZD", "GBPJPY", "CHFJPY", "GBPCAD", "GBPAUD", "NZDCAD", "GBPCHF"
    ],
    # Mapping to tickers for Yahoo Finance / COT futures
    "tickers": {
        "SPX500": "^GSPC",
        "NASDAQ": "^IXIC",
        "DOW": "^DJI",
        "USOIL": "CL=F",
        "GOLD": "GC=F",
        "COPPER": "HG=F",
        "BITCOIN": "BTC-USD",
        # FX spot (Yahoo Finance)
        "EURUSD": "EURUSD=X",
        "GBPUSD": "GBPUSD=X",
        "USDJPY": "JPY=X",
        "USDCHF": "CHF=X",
        "USDCAD": "CAD=X",
        "AUDUSD": "AUDUSD=X",
        "NZDUSD": "NZD=X",
        "EURGBP": "EURGBP=X",
        "EURNZD": None,
        "AUDNZD": "AUDNZD=X",
        "GBPJPY": "GBPJPY=X",
        "CHFJPY": "CHFJPY=X",
        "GBPCAD": "GBPCAD=X",
        "GBPAUD": "GBPAUD=X",
        "NZDCAD": None,
        "GBPCHF": "GBPCHF=X",
    },
    # For FX, map currency to country/region (for macro)
    "currency_to_country": {
        "USD": "United States",
        "EUR": "Euro Area",
        "GBP": "United Kingdom",
        "JPY": "Japan",
        "CHF": "Switzerland",
        "CAD": "Canada",
        "AUD": "Australia",
        "NZD": "New Zealand"
    },
    # Heatmap columns
    "columns": [
        # Output
        "Bias", "Score",
        # Sentiment
        "COT", "Retail Pos",
        # Technical
        "Seasonality", "Trend",
        # Economic
        "GDP", "mPMI", "sPMI", "Retail Sales",
        "Inflation", "Employment Change", "Unemployment Rate", "Interest Rates"
    ],
    # Weight for each component
    "weights": {
        "COT": 1.0,
        "Retail Pos": 1.0,
        "Seasonality": 1.0,
        "Trend": 2.0,
        "GDP": 1.0,
        "mPMI": 1.0,
        "sPMI": 1.0,
        "Retail Sales": 1.0,
        "Inflation": 1.0,
        "Employment Change": 1.0,
        "Unemployment Rate": 1.0,
        "Interest Rates": 1.0
    },
    # Lookback for seasonality (years)
    "seasonality_years": 10,
    # TE API credentials (env or fallback to guest)
    "TE_KEY": os.getenv("TE_KEY", "guest"),
    "TE_SECRET": os.getenv("TE_SECRET", "guest"),
    # Output files
    "outfile_html": "TopSetups.html",
    "outfile_xlsx": "TopSetups.xlsx",
    "outfile_csv": "TopSetups.csv",
}

# -----------------------------
# Helpers
# -----------------------------
def safe_get(d, k, default=None):
    try:
        return d.get(k, default)
    except Exception:
        return default

def quantize(value: float, thresholds: Tuple[float, float]=(0.5, 1.0)) -> int:
    """Convert a z-like metric into -2..+2. thresholds=(t1, t2)."""
    if value is None or np.isnan(value):
        return 0
    t1, t2 = thresholds
    if value >= t2: return 2
    if value >= t1: return 1
    if value <= -t2: return -2
    if value <= -t1: return -1
    return 0

def bias_from_score(score: float) -> str:
    if score >= 10: return "Very Bullish"
    if score >= 5: return "Bullish"
    if score <= -10: return "Very Bearish"
    if score <= -5: return "Bearish"
    return "Neutral"

def month_seasonality_score(series: pd.Series, years: int=10) -> int:
    if series is None or series.dropna().empty:
        return 0
    now = pd.Timestamp.utcnow().tz_localize(None)
    month = now.month
    # compute average return this month over last N years
    monthly = series.resample("M").last().pct_change()
    if monthly.dropna().empty:
        return 0
    df = monthly.to_frame("ret").copy()
    df["month"] = df.index.month
    lastN = df.tail(years*12)
    avg = lastN[lastN["month"]==month]["ret"].mean()
    # map avg return to score bands (heuristic)
    if pd.isna(avg):
        return 0
    if avg >= 0.015: return 2
    if avg >= 0.003: return 1
    if avg <= -0.015: return -2
    if avg <= -0.003: return -1
    return 0

def trend_score(series: pd.Series) -> int:
    if series is None or len(series.dropna()) < 220:
        return 0
    close = series.dropna()
    ma50 = close.rolling(50).mean().iloc[-1]
    ma200 = close.rolling(200).mean().iloc[-1]
    last = close.iloc[-1]
    mom14 = (last / close.iloc[-15] - 1.0) if len(close) > 15 else 0.0
    score = 0
    if last > ma200: score += 1
    else: score -= 1
    if last > ma50: score += 1
    else: score -= 1
    if mom14 > 0.0: score += 1
    else: score -= 1
    # compress to -2..+2
    return max(-2, min(2, score - 1))  # favor neutrality a bit

# -----------------------------
# Data fetchers
# -----------------------------
def fetch_prices(tickers: Dict[str, Optional[str]], period="5y", interval="1d") -> Dict[str, pd.Series]:
    prices: Dict[str, pd.Series] = {}
    # First simple tickers
    for asset, yftick in tickers.items():
        if yftick:
            try:
                df = yf.download(yftick, period=period, interval=interval, progress=False, auto_adjust=True)
                if "Close" in df and not df["Close"].dropna().empty:
                    prices[asset] = df["Close"]
            except Exception:
                pass
    # Synthetic crosses if needed
    # EURNZD = EURUSD / NZDUSD
    if tickers.get("EURNZD") is None:
        if "EURUSD" in prices and "NZDUSD" in prices:
            prices["EURNZD"] = prices["EURUSD"] / prices["NZDUSD"]
    # NZDCAD = NZDUSD * USDCAD
    if tickers.get("NZDCAD") is None:
        if "NZDUSD" in prices and "USDCAD" in prices:
            prices["NZDCAD"] = prices["NZDUSD"] * prices["USDCAD"]
    return prices

def te_request(path: str) -> Optional[List[Dict]]:
    base = "https://api.tradingeconomics.com"
    key = CONFIG["TE_KEY"]
    sec = CONFIG["TE_SECRET"]
    url = f"{base}{path}?c={key}:{sec}"
    try:
        r = requests.get(url, timeout=20)
        if r.status_code == 200:
            return r.json()
        return None
    except Exception:
        return None

def te_latest_indicator(country: str, indicator: str) -> Optional[Dict]:
    # Try a couple of endpoint shapes
    try:
        url = "https://api.tradingeconomics.com/indicators"
        params = {"c": f"{CONFIG['TE_KEY']}:{CONFIG['TE_SECRET']}", "country": country, "indicator": indicator}
        r = requests.get(url, params=params, timeout=20)
        if r.status_code != 200:
            return None
        data = r.json()
        # Use first match with LatestValue
        for row in data:
            if "LatestValue" in row:
                return row
        return None
    except Exception:
        return None

def te_macro_strength(country: str) -> Dict[str, int]:
    mapping = {
        "GDP": "GDP Growth Rate",
        "mPMI": "Manufacturing PMI",
        "sPMI": "Services PMI",
        "Retail Sales": "Retail Sales MoM",
        "Inflation": "Inflation Rate",
        "Employment Change": "Non Farm Payrolls",
        "Unemployment Rate": "Unemployment Rate",
        "Interest Rates": "Interest Rate"
    }
    out = {k: 0 for k in mapping.keys()}
    for k, te_ind in mapping.items():
        row = te_latest_indicator(country, te_ind)
        if not row:
            continue
        val = row.get("LatestValue")
        prev = row.get("PreviousValue", None)
        if val is None:
            continue
        try:
            valf = float(val)
        except Exception:
            continue
        if prev is not None:
            try:
                pv = float(prev)
            except Exception:
                pv = None
        else:
            pv = None
        delta = (valf - pv) if pv is not None else 0.0
        z = 0.0
        if k in ["GDP", "mPMI", "sPMI", "Retail Sales", "Employment Change"]:
            z = np.tanh((valf + 1e-9) / 10.0) + 0.5*np.tanh(delta / (abs(pv)+1e-6) if pv else 0.0)
        elif k == "Inflation":
            z = -np.tanh((valf-2.0)/5.0)
        elif k == "Unemployment Rate":
            z = -np.tanh((valf-4.0)/3.0)
        elif k == "Interest Rates":
            z = np.tanh(valf/5.0)
        out[k] = int(np.clip(round(quantize(z, thresholds=(0.35, 0.8))), -2, 2))
    return out

# -----------------------------
# COT (Commitments of Traders)
# -----------------------------
def fetch_cot_score(asset: str) -> int:
    mapping = {
        "SPX500": "E-MINI S&P 500",
        "NASDAQ": "E-MINI NASDAQ-100",
        "DOW": "DJIA",
        "USOIL": "CRUDE OIL",
        "GOLD": "GOLD - COMMODITY EXCHANGE INC.",
        "COPPER": "COPPER - COMMODITY EXCHANGE INC.",
        "EURUSD": "EURO FX",
        "GBPUSD": "BRITISH POUND STERLING",
        "USDJPY": "JAPANESE YEN",
        "USDCHF": "SWISS FRANC",
        "USDCAD": "CANADIAN DOLLAR",
        "AUDUSD": "AUSTRALIAN DOLLAR",
        "NZDUSD": "NEW ZEALAND DOLLAR",
        "BITCOIN": "BITCOIN"
    }
    market = mapping.get(asset)
    if not market:
        return 0
    try:
        # Current-year financial futures report
        year = dt.datetime.utcnow().year
        url = f"https://www.cftc.gov/files/dea/history/fut_fin_xls_{year}.zip"
        r = requests.get(url, timeout=20)
        if r.status_code != 200:
            # fallback last year
            url = f"https://www.cftc.gov/files/dea/history/fut_fin_xls_{year-1}.zip"
            r = requests.get(url, timeout=20)
            if r.status_code != 200:
                return 0
        import zipfile
        z = zipfile.ZipFile(io.BytesIO(r.content))
        target = None
        for n in z.namelist():
            if n.lower().endswith((".xls",".xlsx",".csv")):
                target = n
                break
        if not target:
            return 0
        import pandas as pd
        with z.open(target) as f:
            df = pd.read_excel(f) if target.lower().endswith(("xls","xlsx")) else pd.read_csv(f)
        cols = [c.lower() for c in df.columns]
        df.columns = cols
        name_col = "market_and_exchange_names" if "market_and_exchange_names" in cols else cols[0]
        sub = df[df[name_col].str.contains(market, case=False, na=False)].copy()
        if sub.empty:
            return 0
        row = sub.iloc[-1]
        long_col = next((c for c in cols if "noncomm" in c and "long" in c and "all" in c), None)
        short_col = next((c for c in cols if "noncomm" in c and "short" in c and "all" in c), None)
        if not long_col or not short_col:
            return 0
        long = float(row[long_col])
        short = float(row[short_col])
        net = (long - short) / (long + short + 1e-9)
        # map to -2..2
        return int(np.clip(quantize(net*3.0, thresholds=(0.15, 0.35)), -2, 2))
    except Exception:
        return 0

# -----------------------------
# Retail positioning (optional)
# -----------------------------
def retail_position_score(symbol: str) -> int:
    # Placeholder neutral. Insert your provider’s call here if available.
    return 0

# -----------------------------
# Macro scoring per asset
# -----------------------------
def macro_scores_for_asset(asset: str) -> Dict[str, int]:
    econ_keys = ["GDP","mPMI","sPMI","Retail Sales","Inflation","Employment Change","Unemployment Rate","Interest Rates"]
    out = {k: 0 for k in econ_keys}
    if len(asset)==6 and asset.isalpha():
        base, quote = asset[:3], asset[3:]
        cc = CONFIG["currency_to_country"]
        bc = cc.get(base)
        qc = cc.get(quote)
        b = te_macro_strength(bc) if bc else {k:0 for k in econ_keys}
        q = te_macro_strength(qc) if qc else {k:0 for k in econ_keys}
        for k in econ_keys:
            out[k] = int(np.clip(b[k] - q[k], -2, 2))
        return out
    else:
        country = "United States"
        return te_macro_strength(country)

# -----------------------------
# Build table
# -----------------------------
def build_table() -> pd.DataFrame:
    assets = CONFIG["assets"]
    tickers = CONFIG["tickers"]
    prices = fetch_prices(tickers, period="5y", interval="1d")

    rows = []
    for a in assets:
        series = prices.get(a)
        season = month_seasonality_score(series, years=CONFIG["seasonality_years"])
        trend = trend_score(series)

        cot = fetch_cot_score(a)
        retail = retail_position_score(a)

        econ = macro_scores_for_asset(a)

        row = {"Asset": a, "COT": cot, "Retail Pos": retail, "Seasonality": season, "Trend": trend}
        row.update(econ)

        w = CONFIG["weights"]
        score = 0.0
        for k, v in row.items():
            if k in w:
                score += w[k] * v
        row["Score"] = int(round(score))
        row["Bias"] = bias_from_score(row["Score"])

        rows.append(row)

    df = pd.DataFrame(rows)
    cols = ["Asset", "Bias", "Score", "COT", "Retail Pos", "Seasonality", "Trend",
            "GDP","mPMI","sPMI","Retail Sales","Inflation","Employment Change","Unemployment Rate","Interest Rates"]
    df = df[cols].sort_values("Score", ascending=False).reset_index(drop=True)
    return df

# -----------------------------
# Styling (blue/red like the screenshot)
# -----------------------------
def cell_color(val):
    palette = {-2:"#ff4d4f",-1:"#ff9aa0",0:"#3a3f47",1:"#6aa6ff",2:"#1e78ff"}
    try:
        ival = int(val)
    except Exception:
        return ""
    color = palette.get(ival, "#3a3f47")
    return f"background-color: {color}; color: white; font-weight: 600; text-align:center"

def header_style():
    return [
        dict(selector="th", props=[("background-color","#1f2937"),("color","white"),("padding","6px"),("text-align","center")]),
        dict(selector="td", props=[("padding","6px"),("text-align","center")]),
        dict(selector="tr:nth-child(even)", props=[("background-color","#111827")]),
        dict(selector="table", props=[("border-collapse","collapse"),("width","100%"),("font-family","Inter, ui-sans-serif"),("font-size","13px")])
    ]

def style_table(df: pd.DataFrame) -> pd.io.formats.style.Styler:
    numeric_cols = [c for c in df.columns if c not in ["Asset","Bias"]]
    sty = (df.style
        .hide(axis="index")
        .set_table_styles(header_style())
        .applymap(cell_color, subset=[c for c in numeric_cols if c != "Score"])
        .applymap(lambda v: "background-color:#111827;color:white;font-weight:700" if isinstance(v,str) else "", subset=["Asset","Bias"])
        .applymap(lambda v: "background-color:#0b1020;color:white;font-weight:700" if isinstance(v,(int,float)) else "", subset=["Score"])
    )
    return sty

def save_outputs(df: pd.DataFrame):
    sty = style_table(df)
    html = sty.to_html()
    with open(CONFIG["outfile_html"], "w", encoding="utf-8") as f:
        f.write("""<!DOCTYPE html><html><head><meta charset='utf-8'><title>Top Setups</title></head><body style="background:#0b1020;margin:0;padding:10px;">""")
        f.write(f"<h2 style='color:white;font-family:Inter,ui-sans-serif'>Top Setups</h2>")
        f.write(html)
        f.write("</body></html>")
    try:
        import xlsxwriter
        wb = pd.ExcelWriter(CONFIG["outfile_xlsx"], engine="xlsxwriter")
        df2 = df.copy()
        df2.to_excel(wb, index=False, sheet_name="TopSetups")
        ws = wb.book.get_worksheet_by_name("TopSetups")
        palette = {-2:"#ff4d4f",-1:"#ff9aa0",0:"#3a3f47",1:"#6aa6ff",2:"#1e78ff"}
        num_cols = [i for i,c in enumerate(df.columns) if c not in ["Asset","Bias"]]
        for r in range(1, len(df2)+1):
            for c_idx in num_cols:
                val = df2.iloc[r-1, c_idx]
                if isinstance(val, (int,float)):
                    color = palette.get(int(val), "#3a3f47")
                    ws.write(r, c_idx, val, wb.book.add_format({"bg_color": color, "font_color":"white", "bold": True, "align":"center"}))
        asset_col = 0
        bias_col = 1
        for r in range(1, len(df2)+1):
            ws.write(r, asset_col, df2.iloc[r-1, asset_col], wb.book.add_format({"bg_color":"#111827","font_color":"white","bold":True}))
            ws.write(r, bias_col, df2.iloc[r-1, bias_col], wb.book.add_format({"bg_color":"#111827","font_color":"white","bold":True}))
        wb.close()
    except Exception:
        pass
    df.to_csv(CONFIG["outfile_csv"], index=False)

def main():
    df = build_table()
    save_outputs(df)
    print("Saved:", CONFIG["outfile_html"], CONFIG["outfile_xlsx"], CONFIG["outfile_csv"])

if __name__ == "__main__":
    main()
