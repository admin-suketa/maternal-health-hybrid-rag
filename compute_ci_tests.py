"""Fill CI_Bootstrap and Stats_Tests in the evaluation workbook from its PerQuery sheet.

Usage:  python compute_ci_tests.py WORKBOOK.xlsx
The workbook must have been recalculated (cached values present) so PerQuery metrics are readable.
Method: queries with |R| = 0 are excluded. 95% percentile bootstrap over queries (10,000 resamples, seed 42).
Paired comparisons: Wilcoxon signed-rank (two-sided) on per-query differences, bootstrap CI of the mean difference,
Holm correction across all rows of the Stats_Tests sheet.
"""
import sys
import numpy as np
from openpyxl import load_workbook
from scipy import stats

B, SEED = 10000, 42
path = sys.argv[1]
CONFIGS = ["Vector DB", "BM25", "Hybrid", "Vector DB + ReRank", "Hybrid + ReRank"]
CI_METRICS = ["P@5", "R@5", "F1@5", "NDCG@5", "MRR@10"]

wv = load_workbook(path, data_only=True)
pq = wv["PerQuery"]
hdr = [c.value for c in pq[2]]
col = {n: i for i, n in enumerate(hdr)}
data = {}  # (config, metric) -> {query_id: value}
for row in pq.iter_rows(min_row=4, values_only=True):
    q, cfg = row[0], row[1]
    if not q or cfg not in CONFIGS:
        continue
    R = row[col["|R| (auto)"]]
    if not isinstance(R, (int, float)) or R <= 0:
        continue
    for m in set(CI_METRICS + ["R@5", "NDCG@5", "MRR@10"]):
        v = row[col[m]]
        if isinstance(v, (int, float)):
            data.setdefault((cfg, m), {})[q] = float(v)
wv.close()

def boot_ci(x, seed=SEED):
    x = np.asarray(x, float)
    rng = np.random.default_rng(seed)
    means = x[rng.integers(0, len(x), (B, len(x)))].mean(axis=1)
    return np.percentile(means, [2.5, 97.5])

wb = load_workbook(path)
# ---- CI_Bootstrap
ws = wb["CI_Bootstrap"]
for i, cfg in enumerate(CONFIGS):
    r = 3 + i
    assert ws.cell(r, 1).value == cfg
    for j, m in enumerate(CI_METRICS):
        lo, hi = boot_ci(list(data[(cfg, m)].values()))
        ws.cell(r, 2 + 2 * j, round(float(lo), 4))
        ws.cell(r, 3 + 2 * j, round(float(hi), 4))
# ---- Stats_Tests
ws = wb["Stats_Tests"]
rows, results = [], []
for r in range(3, ws.max_row + 1):
    comp, metric = ws.cell(r, 1).value, ws.cell(r, 2).value
    if not comp or " vs " not in str(comp) or metric not in ("R@5", "NDCG@5", "MRR@10"):
        continue
    a, b = [s.strip() for s in comp.split(" vs ")]
    qs = sorted(set(data[(a, metric)]) & set(data[(b, metric)]))
    d = np.array([data[(a, metric)][q] - data[(b, metric)][q] for q in qs])
    lo, hi = boot_ci(d)
    p = stats.wilcoxon(d).pvalue if np.any(d != 0) else 1.0
    rows.append(r)
    results.append([float(d.mean()), float(lo), float(hi), float(p), len(qs)])
order = np.argsort([x[3] for x in results])
m = len(results)
holm = np.empty(m)
run = 0.0
for rank, i in enumerate(order):
    run = max(run, (m - rank) * results[i][3])
    holm[i] = min(1.0, run)
for r, res, ph in zip(rows, results, holm):
    ws.cell(r, 3, round(res[0], 4)); ws.cell(r, 4, round(res[1], 4)); ws.cell(r, 5, round(res[2], 4))
    ws.cell(r, 6, round(res[3], 4)); ws.cell(r, 7, round(float(ph), 4))
    ws.cell(r, 8, f"Wilcoxon signed-rank, n={res[4]} queries; bootstrap CI ({B} resamples); Holm over {m} rows")
wb.save(path)
print(f"CI_Bootstrap and Stats_Tests filled ({m} comparisons, {len(data[('Hybrid','R@5')])} scored queries).")
