# FraudLens

An Excel workbook that checks 6,299 transactions, flags the unusual ones, explains why, and tracks the investigation. It also measures how good its own rules are.

A high score means "look at this". It does not mean fraud.

![Dashboard](docs/dashboard.png)

## How well it works

The sample data contains 78 planted fraud incidents, and the score never sees which ones they are.

| | Result |
|---|---|
| Transactions flagged | 132 of 6,299 (2.1%) |
| Flags that were right | 73% |
| Incidents caught | 64 of 78 (82%) |
| "Quiet misuse" incidents caught | 0 of 14 |

Quiet misuse means slightly larger payments at normal times and places. These rules cannot see it, and the workbook says so instead of hiding it.

Counted by transaction, recall is 60%. The first payments of a burst attack look normal, because the burst has not happened yet.

## Use it

Open `FraudLens.xlsx` in Excel 2021 or Microsoft 365.

| Sheet | What you do there |
|---|---|
| Dashboard | See the top of the queue, filter by channel and customer segment |
| Investigation | Work through the queue and record decisions in the yellow log |
| Case_File | Type a transaction ID, see the points per rule and the payments around it |
| Model_Test | See precision and recall at every threshold |
| Settings | Change points, limits and thresholds |

![Case file](docs/case_file.png)

To use new data, replace the files in `data/raw` and press **Data > Refresh All**. Download the whole repository, because the workbook looks for `data/raw` next to itself. If Excel asks about privacy levels on the first refresh, choose to ignore them for this file. `Model_Test` needs labelled cases in `known_fraud.csv`. The other sheets work without them.

## The rules

| Rule | Most points | Detail |
|---|---|---|
| Unusual amount | 50 | Z-score from 3 to 8, and above the customer's IQR limit |
| Impossible travel | 45 | Over 500 km/h between two transactions |
| Many transactions in an hour | 30 | From 3 |
| Failed attempts in 24 hours | 30 | From 2 |
| Night-time | 10 | Only for customers who are rarely active at night |
| City the customer hardly uses | 10 | At most 2 visits, not the home city |

The Z-score leaves out the transaction it is judging. Otherwise one huge payment would raise the customer's average and spread, and partly hide itself.

**Excel features used:** Power Query, `XLOOKUP`, `LET`, `FILTER`, `SORT`, `UNIQUE`, `COUNTIFS`, `SUMIFS`, `STDEV.S`, `QUARTILE.INC`, `TEXTJOIN`, PivotTables, slicers, conditional formatting, data validation.

## Limits

- All data is synthetic, and the planted patterns resemble the rules. Expect weaker results on real transactions.
- Points were set by judgement. The high-priority cut-off of 60 was chosen from the results table.
- Averages use the whole period, including later payments. A live system would use only the past.

## Rebuild and check

`scripts/build_workbook.py` builds the workbook through Excel, so it needs Windows with Excel. `scripts/verify.py` recomputes every score from the raw files with pandas and compares them with the workbook. It runs anywhere.

```
pip install -r requirements.txt
python scripts/verify.py
```
