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


def run(yahoo, google, fred):
    dr.yahoo_history, dr.google_price, dr.fred_gsec = yahoo, google, fred
    return dr.refresh(copy.deepcopy(BASE))


# 1. Normal day: Yahoo works for everything
md = run(lambda s: (BASE["prices"][s.split(".")[0] if s.endswith(".NS") else "BIRET"]["value"] * 1.01, T, 380.0, 300.0),
         lambda s: None, lambda: (0.0725, T - dt.timedelta(days=40)))
assert all(v["status"] == "ok" for v in md["prices"].values()), md["prices"]
assert md["biret_52w_high"]["value"] == 380.0 and md["gsec_10y"]["status"] == "ok"

# 2. Bad tick: a 60% jump is rejected and the last good value kept
md = run(lambda s: (BASE["prices"]["BIRET"]["value"] * 1.6, T, 999.0, 1.0) if "BIRET" in s or "543261" in s
         else (BASE["prices"][s.split(".")[0]]["value"], T, 1, 1) if s.endswith(".NS") else None,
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
print("All 5 refresh tests passed.")
