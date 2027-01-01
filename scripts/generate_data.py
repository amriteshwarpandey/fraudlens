"""Generate six months of synthetic transactions with planted fraud and planted false alarms.

known_fraud.csv holds the answers. The workbook uses it only to measure how well the rules work.
One fraud pattern ("Quiet misuse") looks almost normal on purpose: no rule set catches everything.
"""
import os
from datetime import datetime, timedelta

import numpy as np
import pandas as pd

rng = np.random.default_rng(404)
OUT = os.path.join(os.path.dirname(__file__), "..", "data", "raw")
CITIES = {"Mumbai": (19.08, 72.88), "Delhi": (28.61, 77.21), "Bengaluru": (12.97, 77.59), "Chennai": (13.08, 80.27), "Kolkata": (22.57, 88.36),
          "Hyderabad": (17.39, 78.49), "Pune": (18.52, 73.86), "Jaipur": (26.91, 75.79), "Lucknow": (26.85, 80.95), "Kochi": (9.93, 76.27)}
NAMES = list(CITIES)
MERCHANTS = ["Grocery", "Fuel", "Dining", "Electronics", "Travel", "Utilities", "Fashion", "Health", "Transfer"]
START = datetime(2026, 7, 1)
customers, rows, truth = [], [], []


def add(c, t, amount, city=None, channel=None, merchant=None, status="Success", label=None):
    rows.append([c["id"], t, round(float(amount), 2), city or c["city"], channel or rng.choice(["UPI", "Card", "Net banking", "ATM"], p=[.5, .3, .13, .07]),
                 merchant or rng.choice(MERCHANTS[:8]), status, label])


def when(c, d=None):
    d = int(rng.integers(0, 184)) if d is None else d
    hour = int(rng.choice([22, 23, 0, 1, 2, 3])) if c["owl"] and rng.random() < .5 else int(np.clip(rng.normal(15, 4), 7, 23))
    return START + timedelta(days=d, hours=hour, minutes=int(rng.integers(60)), seconds=int(rng.integers(60)))


for i in range(150):
    seg = rng.choice(["Salaried", "Student", "Business"], p=[.55, .2, .25])
    c = dict(id=f"C{i + 1:04d}", city=rng.choice(NAMES, p=[.18, .16, .15, .1, .09, .1, .08, .05, .05, .04]), seg=seg, owl=i % 30 == 7,
             mean={"Salaried": 2000, "Student": 700, "Business": 6500}[seg] * rng.lognormal(0, .35))
    customers.append(c)
    for _ in range(int(np.clip(rng.normal(39, 9), 18, 70))):
        add(c, when(c), c["mean"] * rng.lognormal(-.12, .5), status="Failed" if rng.random() < .025 else "Success")
    if rng.random() < .45:                                   # an honest trip, with travel time to match
        d, city = int(rng.integers(5, 170)), rng.choice([x for x in NAMES if x != c["city"]])
        for j in range(int(rng.integers(3, 7))):
            add(c, when(c, d + j // 2), c["mean"] * rng.lognormal(.1, .5), city=city, merchant=rng.choice(["Travel", "Dining", "Fashion"]))
    if rng.random() < .22:                                   # an honest large purchase
        add(c, when(c), c["mean"] * rng.uniform(4, 8), merchant=rng.choice(["Electronics", "Travel", "Fashion"]))

pick = lambda n: [customers[j] for j in rng.choice(len(customers), n, replace=False)]
for c in pick(26):
    t = when(c)
    if rng.random() < .5:
        t = t.replace(hour=int(rng.integers(0, 5)))
    add(c, t, c["mean"] * rng.uniform(14, 40), merchant=rng.choice(["Electronics", "Transfer"]), label="Amount spike")
for c in pick(9):
    t = when(c)
    for j in range(int(rng.integers(5, 9))):
        add(c, t + timedelta(minutes=j * 2, seconds=int(rng.integers(50))), rng.uniform(20, 300), channel="Card", merchant="Electronics",
            status="Failed" if rng.random() < .6 else "Success", label="Card testing")
for c in pick(18):
    t = when(c).replace(hour=int(rng.integers(10, 20)))
    far = max(NAMES, key=lambda x: abs(CITIES[x][0] - CITIES[c["city"]][0]) + abs(CITIES[x][1] - CITIES[c["city"]][1]))
    add(c, t, c["mean"] * rng.lognormal(-.1, .4), channel="Card")
    add(c, t + timedelta(minutes=int(rng.integers(20, 75))), c["mean"] * rng.uniform(2, 6), city=far, channel="Card", label="Impossible travel")
for c in pick(11):
    t = when(c).replace(hour=int(rng.integers(1, 5)))
    for j in range(int(rng.integers(3, 5))):
        add(c, t + timedelta(minutes=j), c["mean"] * rng.uniform(8, 14), channel="Net banking", merchant="Transfer", status="Failed", label="Account takeover")
    add(c, t + timedelta(minutes=9), c["mean"] * rng.uniform(8, 14), channel="Net banking", merchant="Transfer", label="Account takeover")
for c in pick(14):
    add(c, when(c), c["mean"] * rng.uniform(1.5, 2.6), merchant="Transfer", label="Quiet misuse")

rows.sort(key=lambda r: r[1])
ids = [f"TX{100001 + i}" for i in range(len(rows))]
truth = pd.DataFrame([[i, r[7]] for i, r in zip(ids, rows) if r[7]], columns=["Txn_ID", "Scenario"])
OLD = {"Bengaluru": "Bangalore", "Mumbai": "Bombay", "Kolkata": "Calcutta", "Chennai": "Madras"}


def cid(x):
    r = rng.random()
    return x.lower() if r < .04 else x[0] + "-" + x[1:] if r < .08 else x


def cash(v):
    r = rng.random()
    return f"Rs {v:,.2f}" if r < .08 else f"{v:,.2f}" if r < .25 else f"{v:.2f}"


T = pd.DataFrame([[i, cid(r[0]), r[1].strftime("%d/%m/%Y %H:%M:%S" if rng.random() < .3 else "%Y-%m-%d %H:%M:%S"), cash(r[2]),
                   OLD.get(r[3], r[3].upper()) if rng.random() < .07 else r[3], r[4], r[5],
                   rng.choice(["SUCCESS", "S"]) if r[6] == "Success" and rng.random() < .1 else r[6]] for i, r in zip(ids, rows)],
                 columns=["Txn_ID", "Customer_ID", "Timestamp", "Amount", "City", "Channel", "Merchant", "Status"])
T = pd.concat([T, T.sample(frac=.012, random_state=1)]).sample(frac=1, random_state=2)
C = pd.DataFrame([[c["id"], c["city"], c["seg"]] for c in customers], columns=["Customer_ID", "Home_City", "Segment"])
G = pd.DataFrame([[n, a, b] for n, (a, b) in CITIES.items()], columns=["City", "Lat", "Lon"])
os.makedirs(OUT, exist_ok=True)
for name, d in dict(transactions=T, customers=C, cities=G, known_fraud=truth).items():
    d.to_csv(os.path.join(OUT, name + ".csv"), index=False)
    print(f"{name}: {len(d)} rows")
print(truth["Scenario"].value_counts().to_string())
