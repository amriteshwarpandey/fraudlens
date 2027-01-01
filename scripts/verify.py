"""Recompute the main results from the raw CSV files with pandas and compare them with the saved workbook.

It shares no code with the workbook, so a wrong formula or cleaning step shows up as a difference.
"""
import os
import re
import sys
import warnings

import numpy as np
import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
RAW = os.path.join(ROOT, "data", "raw")
failed = 0


def raw(name):
    return pd.read_csv(os.path.join(RAW, name + ".csv"), dtype=str, keep_default_na=False)


def dates(s):
    """Both source formats: 2025-03-04 and 04/03/2025 (day first)."""
    s = s.str.strip()
    return pd.to_datetime(s.where(~s.str.contains("/")), errors="coerce").fillna(pd.to_datetime(s.where(s.str.contains("/")), dayfirst=True, errors="coerce"))


def num(s):
    return pd.to_numeric(s.str.replace(r"[^0-9.\-]", "", regex=True), errors="coerce")


def check(label, expected, got, tol=1e-6):
    global failed
    same = expected == got if isinstance(expected, str) else got is not None and abs(expected - got) <= tol * max(1, abs(expected))
    failed += not same
    show = (lambda v: v if isinstance(v, str) or v is None else f"{v:,.4f}")
    print(f"{'ok  ' if same else 'FAIL'} {label:<48} raw data: {show(expected):>18}   workbook: {show(got):>18}")


def table(ws, ref):
    rows = [[c.value for c in r] for r in ws[ref]]
    return pd.DataFrame(rows[1:], columns=rows[0])


def finish(wb):
    errors = [f"{ws.title}!{c.coordinate}" for ws in wb for r in ws.iter_rows() for c in r if c.data_type == "e"]
    check("cells with an Excel error", 0, len(errors))
    print("\nAll checks passed." if not failed else f"\n{failed} checks failed. {errors[:5]}")
    sys.exit(bool(failed))


wb = openpyxl.load_workbook(os.path.join(ROOT, "FraudLens.xlsx"), data_only=True)
T = raw("transactions").drop_duplicates("Txn_ID").reset_index(drop=True)
T["cust"] = T.Customer_ID.str.strip().str.upper().str.replace("-", "")
T["time"] = dates(T.Timestamp)
T["amt"] = num(T.Amount.str.replace("Rs", ""))
T["city"] = T.City.str.strip().str.title().replace({"Bangalore": "Bengaluru", "Bombay": "Mumbai", "Calcutta": "Kolkata", "Madras": "Chennai"})
T["ok"] = T.Status.str.upper().str.startswith("S")
home = raw("customers").set_index("Customer_ID").Home_City
T["home"] = T.cust.map(home)
C = raw("cities").set_index("City").astype(float)
T = T.sort_values(["cust", "time", "Txn_ID"]).reset_index(drop=True)


def km(a, b):
    if a == b:
        return 0
    (p1, l1), (p2, l2) = np.radians(C.loc[a]), np.radians(C.loc[b])
    return round(2 * 6371 * np.arcsin(np.sqrt(np.sin((p2 - p1) / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin((l2 - l1) / 2) ** 2)))


ramp = lambda x, lo, hi: min(1, max(0, (x - lo) / (hi - lo)))
step = lambda x, lo, hi: 0 if x < lo else min(1, (x - lo + 1) / (hi - lo + 1))
score = {}
for cust, g in T.groupby("cust"):
    good = g[g.ok].amt
    limit = good.quantile(.75) + 3 * (good.quantile(.75) - good.quantile(.25))
    night_share, visits = (g.time.dt.hour < 5).mean(), g.city.value_counts()
    prev = None
    for r in g.itertuples():
        others = good.drop(r.Index) if r.ok else good
        z = (r.amt - others.mean()) / others.std()
        hour = g[(g.time >= r.time - pd.Timedelta(hours=1)) & (g.time <= r.time)]
        day = g[(g.time >= r.time - pd.Timedelta(days=1)) & (g.time <= r.time)]
        speed = 0 if prev is None else km(prev.city, r.city) / max((r.time - prev.time).total_seconds() / 3600, 1 / 60)
        pts = (50 * ramp(z, 3, 8) * (r.amt > limit) + 30 * step(len(hour), 3, 5) + 30 * step((~day.ok).sum(), 2, 4) + 45 * ramp(speed, 500, 900)
               + 10 * (r.time.hour < 5 and night_share < .1) + 10 * (r.city != r.home and visits[r.city] <= 2))
        score[r.Txn_ID] = min(100, int(pts + .5))
        prev = r
score = pd.Series(score)

ws = wb["Data_Transactions"]
head = [c.value for c in ws[1]]
i, j = head.index("Txn_ID"), head.index("Score")
W = pd.Series({r[i]: r[j] for r in ws.iter_rows(min_row=2, values_only=True) if r[i]})
K = raw("known_fraud").set_index("Txn_ID").Scenario
flag = score >= 40
check("transactions after removing duplicates", len(T), len(W))
check("transactions whose score differs by more than 1", 0, int(((score - W).abs() > 1).sum()))
check("flagged for review", int(flag.sum()), wb["Dashboard"]["F5"].value)
m = wb["Model_Test"]
check("precision", score[flag].index.isin(K.index).mean(), m["G5"].value)
check("recall, by transaction", flag[K.index].mean(), m["G6"].value)
inc = pd.DataFrame({"s": K, "c": T.set_index("Txn_ID").cust[K.index], "f": flag[K.index]}).groupby(["s", "c"]).f.any()
check("recall, by incident", inc.mean(), m["I31"].value)
finish(wb)
