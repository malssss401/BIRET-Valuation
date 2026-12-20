"""Fetch live market data for the BIRET model and update data/market_data.json.

Sources, in order of preference:
  REIT prices + 52-week range : Yahoo Finance via yfinance (NSE ".NS", then BSE ".BO")
                                -> Google Finance quote page (price only)
  India 10Y G-sec yield       : FRED / OECD monthly series INDIRLTLT01STM (CSV, no API key)

Safety rules (a bad feed must never silently corrupt the model):
  * A failed fetch keeps the last good value and marks it "kept".
  * A price more than MAX_JUMP away from the last good value is rejected ("kept").
  * A source date older than the tolerance is accepted but marked "stale".
  * Every run appends to data/price_history.csv for an audit trail.

Usage:
  python scripts/data_refresh.py              # live fetch
  python scripts/data_refresh.py --offline    # no network; re-stamps run time only (local testing)
  GSEC_10Y_OVERRIDE=0.0715 python scripts/data_refresh.py   # force a G-sec yield (decimal)
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import os
import re
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "market_data.json"
HIST = ROOT / "data" / "price_history.csv"

# key -> (NSE symbol, BSE scrip code)
TICKERS = {
    "BIRET": ("BIRET", "543261"),
    "EMBASSY": ("EMBASSY", "542602"),
    "MINDSPACE": ("MINDSPACE", "543217"),
    "KRT": ("KRT", "544481"),
    "NXST": ("NXST", "543913"),
}
YAHOO_NSE = {"KRT": "KRT-RR"}  # Yahoo lists REIT units under a different code for some trusts

NAMES = {  # used for Yahoo symbol search when the fixed codes return nothing
    "BIRET": "Brookfield India Real Estate Trust",
    "EMBASSY": "Embassy Office Parks REIT",
    "MINDSPACE": "Mindspace Business Parks REIT",
    "KRT": "Knowledge Realty Trust",
    "NXST": "Nexus Select Trust",
}
MAX_JUMP = 0.25          # reject a price moving >25% vs last good value
PRICE_STALE_DAYS = 6     # covers weekends + one holiday
GSEC_STALE_DAYS = 120    # FRED/OECD series is monthly and lags ~1-2 months
GSEC_BOUNDS = (0.04, 0.10)
UA = {"User-Agent": "Mozilla/5.0 (BIRET-valuation-refresh; +https://github.com)"}
TODAY = dt.date.today()


def log(msg: str) -> None:
    print(f"[refresh] {msg}", flush=True)


# --------------------------------------------------------------------------- fetchers
def yahoo_history(symbol: str):
    """Return (last_close, last_date, high_52w, low_52w) or None."""
    import yfinance as yf  # imported lazily so --offline needs no network libs

    for attempt in range(3):
        try:
            h = yf.Ticker(symbol).history(period="1y", interval="1d", auto_adjust=False)
            h = h.dropna(subset=["Close"])
            if len(h) == 0:
                return None
            last = h.iloc[-1]
            return (float(last["Close"]), h.index[-1].date(), float(h["High"].max()), float(h["Low"].min()))
        except Exception as e:  # rate limits / transient network errors
            log(f"  yahoo {symbol} attempt {attempt + 1} failed: {e}")
            time.sleep(3 * (attempt + 1))
    return None


def yahoo_search(name: str, tried: set) -> list:
    """Ask Yahoo which symbols it uses for this name (Indian listings only)."""
    try:
        import yfinance as yf
        quotes = yf.Search(name, max_results=8).quotes
        syms = [q.get("symbol") for q in quotes if q.get("symbol", "").endswith((".NS", ".BO"))]
        syms = [x for x in syms if x not in tried]
        if syms:
            log(f"  yahoo search '{name}' -> {syms}")
        return syms
    except Exception as e:
        log(f"  yahoo search '{name}' failed: {e}")
        return []


def bse_price(scrip: str):
    """Fallback: BSE's public quote API (used by bseindia.com). Returns (price, date) or None."""
    import requests

    url = f"https://api.bseindia.com/BseIndiaAPI/api/getScripHeaderData/w?Debtflag=&scripcode={scrip}&seriesid="
    hdr = {**UA, "Referer": "https://www.bseindia.com/", "Origin": "https://www.bseindia.com", "Accept": "application/json"}
    try:
        r = requests.get(url, headers=hdr, timeout=20)
        m = re.search(r'"(?:LTP|CurrRate|PrevClose)"\s*:\s*"?([\d,]+\.?\d*)"?', r.text)
        if r.ok and m:
            return float(m.group(1).replace(",", "")), TODAY
        log(f"  bse {scrip}: no price in response (HTTP {r.status_code})")
    except Exception as e:
        log(f"  bse {scrip} failed: {e}")
    return None


def google_price(gsym: str):
    """Fallback: last price from the Google Finance quote page, e.g. "KRT:NSE" or "544481:BOM".
    Returns (price, date) or None."""
    import requests

    try:
        r = requests.get(f"https://www.google.com/finance/quote/{gsym}", headers=UA, timeout=20)
        m = re.search(r'data-last-price="([\d.]+)"', r.text)
        if r.ok and m:
            return float(m.group(1)), TODAY
        log(f"  google {gsym}: no price on page (HTTP {r.status_code})")
    except Exception as e:
        log(f"  google {gsym} failed: {e}")
    return None


def fred_gsec():
    """Return (yield_decimal, observation_date) from FRED/OECD monthly 10Y series, or None.
    Uses the official API when the FRED_API_KEY secret is set (reliable from GitHub), else the CSV."""
    import requests

    key = os.getenv("FRED_API_KEY")
    if key:
        try:
            r = requests.get("https://api.stlouisfed.org/fred/series/observations",
                             params={"series_id": "INDIRLTLT01STM", "api_key": key, "file_type": "json",
                                     "sort_order": "desc", "limit": 6}, timeout=30)
            r.raise_for_status()
            obs = [o for o in r.json()["observations"] if o["value"] not in ("", ".")]
            return float(obs[0]["value"]) / 100.0, dt.date.fromisoformat(obs[0]["date"])
        except Exception as e:
            log(f"  FRED API failed: {e}")
    try:
        r = requests.get("https://fred.stlouisfed.org/graph/fredgraph.csv?id=INDIRLTLT01STM", headers=UA, timeout=30)
        r.raise_for_status()
        rows = [row for row in csv.reader(io.StringIO(r.text))][1:]
        rows = [(d, v) for d, v in rows if v not in ("", ".")]
        d, v = rows[-1]
        return float(v) / 100.0, dt.date.fromisoformat(d)
    except Exception as e:
        log(f"  FRED 10Y failed: {e}")
        return None


# --------------------------------------------------------------------------- validation
def accept(prev: dict, value: float, when: dt.date, source: str, stale_days: int, label: str) -> dict:
    """Apply the safety rules and return the new record."""
    prev_v = prev.get("value")
    if prev_v and abs(value / prev_v - 1) > MAX_JUMP:
        log(f"  {label}: REJECTED {value:.2f} (>{MAX_JUMP:.0%} vs last good {prev_v:.2f}); keeping last good")
        return {**prev, "status": "kept"}
    status = "ok" if (TODAY - when).days <= stale_days else "stale"
    return {"value": round(value, 4), "date": when.isoformat(), "source": source, "status": status}


def refresh(md: dict) -> dict:
    for key, (nse, bse) in TICKERS.items():
        prev = md["prices"][key]
        got, src = None, None
        ysym = YAHOO_NSE.get(key, nse)
        tried = {f"{ysym}.NS", f"{bse}.BO"}
        for sym in [f"{ysym}.NS", f"{bse}.BO"] + [None]:
            if sym is None:  # fixed codes failed: let Yahoo tell us its symbol
                for alt in yahoo_search(NAMES[key], tried):
                    res = yahoo_history(alt)
                    if res:
                        got, src = res, f"Yahoo Finance ({alt}, via search)"
                        log(f"  {key}: found on Yahoo as {alt} — consider adding it to TICKERS")
                        break
                break
            res = yahoo_history(sym)
            if res:
                got, src = res, f"Yahoo Finance ({sym})"
                break
        if got:
            price, when, hi, lo = got
            md["prices"][key] = accept(prev, price, when, src, PRICE_STALE_DAYS, key)
            if key == "BIRET" and md["prices"][key]["status"] != "kept":
                for k, v in (("biret_52w_high", hi), ("biret_52w_low", lo)):
                    md[k] = accept(md[k], v, when, src + ", 1y daily range", PRICE_STALE_DAYS, k)
        else:
            g, gsrc = bse_price(bse), f"BSE quote API ({bse})"
            if not g:
                for gsym in (f"{nse}:NSE", f"{bse}:BOM"):
                    g, gsrc = google_price(gsym), f"Google Finance ({gsym})"
                    if g:
                        break
            if g:
                md["prices"][key] = accept(prev, g[0], g[1], gsrc, PRICE_STALE_DAYS, key)
            else:
                log(f"  {key}: all sources failed; keeping last good value")
                md["prices"][key] = {**prev, "status": "kept"}
                if key == "BIRET":
                    md["biret_52w_high"]["status"] = md["biret_52w_low"]["status"] = "kept"
        log(f"{key}: {md['prices'][key]['value']} ({md['prices'][key]['date']}, {md['prices'][key]['status']})")

    override = os.getenv("GSEC_10Y_OVERRIDE")
    if override:
        md["gsec_10y"] = {"value": float(override), "date": TODAY.isoformat(), "source": "Manual override (GSEC_10Y_OVERRIDE)", "status": "ok"}
    else:
        g = fred_gsec()
        if g and GSEC_BOUNDS[0] <= g[0] <= GSEC_BOUNDS[1]:
            md["gsec_10y"] = accept(md["gsec_10y"], g[0], g[1], "FRED / OECD INDIRLTLT01STM (monthly avg.)", GSEC_STALE_DAYS, "GSEC10Y")
        else:
            md["gsec_10y"] = {**md["gsec_10y"], "status": "kept"}
    log(f"GSEC10Y: {md['gsec_10y']['value']} ({md['gsec_10y']['date']}, {md['gsec_10y']['status']})")
    return md


def append_history(md: dict) -> None:
    new = not HIST.exists()
    with HIST.open("a", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["run_utc", "key", "value", "as_of", "status", "source"])
        for k, rec in md["prices"].items():
            w.writerow([md["run_utc"], k, rec["value"], rec["date"], rec["status"], rec["source"]])
        for k in ("biret_52w_high", "biret_52w_low", "gsec_10y"):
            rec = md[k]
            w.writerow([md["run_utc"], k, rec["value"], rec["date"], rec["status"], rec["source"]])


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--offline", action="store_true", help="skip network calls (local testing)")
    args = ap.parse_args()

    md = json.loads(DATA.read_text())
    md["run_utc"] = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    if not args.offline:
        md = refresh(md)
    DATA.write_text(json.dumps(md, indent=2) + "\n")
    append_history(md)

    # Hard failure only if the subject REIT's price is unusable.
    if md["prices"]["BIRET"]["status"] == "kept" and not args.offline:
        age = (TODAY - dt.date.fromisoformat(md["prices"]["BIRET"]["date"])).days
        if age > 10:
            log(f"BIRET price is {age} days old and could not be refreshed — failing the run.")
            return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
