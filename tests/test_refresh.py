"""Offline tests for the refresh safety rules (no network). Run: python tests/test_refresh.py"""
import copy
import datetime as dt
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import data_refresh as dr  # noqa: E402

BASE = json.loads((Path(__file__).resolve().parents[1] / "data" / "market_data.json").read_text())
T = dr.TODAY


def run(yahoo, google, fred, bse=lambda s: None):
    dr.yahoo_history, dr.google_price, dr.fred_gsec, dr.bse_price = yahoo, google, fred, bse
    dr.yahoo_search = lambda name, tried: []
    return dr.refresh(copy.deepcopy(BASE))


# 1. Normal day: Yahoo works for everything
md = run(lambda s: (BASE["prices"][s.split(".")[0].split("-")[0] if s.endswith(".NS") else "BIRET"]["value"] * 1.01, T, 380.0, 300.0),
         lambda s: None, lambda: (0.0725, T - dt.timedelta(days=40)))
assert all(v["status"] == "ok" for v in md["prices"].values()), md["prices"]
assert md["biret_52w_high"]["value"] == 380.0 and md["gsec_10y"]["status"] == "ok"

# 2. Bad tick: a 60% jump is rejected and the last good value kept
md = run(lambda s: (BASE["prices"]["BIRET"]["value"] * 1.6, T, 999.0, 1.0) if "BIRET" in s or "543261" in s
         else (BASE["prices"][s.split(".")[0].split("-")[0]]["value"], T, 1, 1) if s.endswith(".NS") else None,
         lambda s: None, lambda: None)
assert md["prices"]["BIRET"]["status"] == "kept" and md["prices"]["BIRET"]["value"] == BASE["prices"]["BIRET"]["value"]
assert md["biret_52w_high"]["value"] == BASE["biret_52w_high"]["value"]
assert md["gsec_10y"]["status"] == "kept"

# 3. Yahoo down: Google fallback used
md = run(lambda s: None, lambda s: (BASE["prices"][s.split(":")[0]]["value"] * 0.99, T), lambda: None)
assert all(v["status"] == "ok" and v["source"].startswith("Google") for v in md["prices"].values())

# 4. Everything down: all values kept, nothing changes
md = run(lambda s: None, lambda s: None, lambda: None)
assert all(md["prices"][k]["value"] == BASE["prices"][k]["value"] and md["prices"][k]["status"] == "kept" for k in md["prices"])

# 5. Stale source date flagged; out-of-bounds G-sec ignored
md = run(lambda s: (BASE["prices"]["BIRET"]["value"], T - dt.timedelta(days=20), 380.0, 300.0) if "BIRET" in s
         else None, lambda s: None, lambda: (0.25, T))
assert md["prices"]["BIRET"]["status"] == "stale" and md["gsec_10y"]["status"] == "kept"
# 6. Yahoo down, BSE API works and is preferred over Google
codes = {"543261": "BIRET", "542602": "EMBASSY", "543217": "MINDSPACE", "544481": "KRT", "543913": "NXST"}
md = run(lambda s: None, lambda s: None, lambda: None, bse=lambda c: (BASE["prices"][codes[c]]["value"] * 1.02, T))
assert all(v["status"] == "ok" and v["source"].startswith("BSE") for v in md["prices"].values())

# 7. Yahoo symbol search finds an unexpected code
dr_calls = []
def yh(s):
    dr_calls.append(s)
    return (113.5, T, 130.0, 105.0) if s == "KRTX.NS" else None
dr.yahoo_history = yh
md2 = copy.deepcopy(BASE)
dr.google_price = dr.bse_price = lambda s: None
dr.fred_gsec = lambda: None
dr.yahoo_search = lambda name, tried: ["KRTX.NS"] if "Knowledge" in name else []
md2 = dr.refresh(md2)
assert md2["prices"]["KRT"]["value"] == 113.5 and "via search" in md2["prices"]["KRT"]["source"]
print("All 7 refresh tests passed.")
