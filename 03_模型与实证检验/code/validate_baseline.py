# -*- coding: utf-8 -*-
"""基准结果有效性检验：双向聚类、置换检验、影响点、领先滞后、共线性与变异分解。"""
import json
import os
import sys

import numpy as np
import pandas as pd
from linearmodels.panel import PanelOLS

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from twfe_core import demean_multi, twfe

D = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文\data"
OUT = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文\results_validation.json"

f = pd.read_csv(os.path.join(D, "panel_final.csv"), dtype={"code": str})
f["code"] = f["code"].str.zfill(6)
CORE = ["size", "lev", "roa", "growth", "inv_a", "ar_a", "ap_a"]
XS = ["breadth", "depth"] + CORE
Y = "cash_a"

# 城市层面领先/滞后指数
idx = pd.read_csv(os.path.join(D, "dfi_city.csv"))
lead = idx[["city", "year", "depth"]].copy()
lead["year"] -= 1                     # 城市t年的值，在t+1年观测里作为“领先项”
lead = lead.rename(columns={"depth": "depth_lead"})
lead["depth_lead"] /= 100
f = f.merge(lead, on=["city", "year"], how="left")
lag = idx[["city", "year", "depth"]].copy()
lag["year"] += 1
lag = lag.rename(columns={"depth": "depth_lag"})
lag["depth_lag"] /= 100
f = f.merge(lag, on=["city", "year"], how="left")


def cluster_ols(y, X, d, groups, dof_absorb=None):
    """多组聚类（CGM 相加相减）CR1 标准误。groups 为数组列表。"""
    cols = [y] + list(X)
    dd = d[cols].dropna()
    Z = np.hstack([dd[[y]].values, dd[list(X)].values.astype(float)])
    zd = demean_multi(Z, [d.loc[dd.index, "code"].values, d.loc[dd.index, "year"].values])
    yd, xd = zd[:, 0], zd[:, 1:]
    XtXinv = np.linalg.inv(xd.T @ xd)
    b = XtXinv @ (xd.T @ yd)
    e = yd - xd @ b
    K = xd.shape[1]
    n = len(yd)

    def meat(g):
        M = np.zeros((K, K))
        s = pd.Series(g)
        for _, pos in s.groupby(s).indices.items():
            v = xd[pos].T @ e[pos]
            M += np.outer(v, v)
        return M, s.nunique()

    Vs = []
    for g in groups:
        M, G = meat(g)
        Vs.append(XtXinv @ M @ XtXinv * (G / (G - 1)))
    V = Vs[0] + Vs[1] - Vs[2]
    dof = dof_absorb or (n - K)
    V *= ((n - 1) / max(dof, 1))
    se = np.sqrt(np.diag(V))
    return b, se, n, V


f["city_firm"] = f["city"] + "_" + f["code"]
dof0 = len(f[XS + [Y]].dropna()) - len(XS) - (f["code"].nunique() - 1) - (f["year"].nunique() - 1) - 1

res = {}
# ---- 1. 三种聚类口径 ----
sub = f.dropna(subset=[Y] + XS)
for tag, groups in [("city", [sub["city"].values, sub["city"].values, sub["city"].values]),
                    ("firm", [sub["code"].values, sub["code"].values, sub["code"].values]),
                    ("two-way", [sub["city"].values, sub["code"].values, sub["city_firm"].values])]:
    b, se, n, V = cluster_ols(Y, XS, f, groups, dof0)
    i = XS.index("depth")
    j = XS.index("breadth")
    res["cluster_" + tag] = {"b_depth": float(b[i]), "se_depth": float(se[i]), "t_depth": float(b[i] / se[i]),
                             "b_breadth": float(b[j]), "se_breadth": float(se[j]), "t_breadth": float(b[j] / se[j]),
                             "N": int(n), "G": int(sub["city"].nunique() if tag != "firm" else sub["code"].nunique())}

# ---- 2. 置换检验：年份内打乱城市指数 ----
d2 = sub.set_index(["code", "year"])
true_b = res["cluster_city"]["b_depth"]
rng = np.random.default_rng(20261204)
city_year = sub[["city", "year", "depth", "breadth"]].drop_duplicates(["city", "year"]).copy()
perm_b = []
for k in range(300):
    perm = city_year.copy()
    perm["depth_p"] = perm.groupby("year")["depth"].transform(lambda s: s.sample(frac=1, random_state=rng.integers(1e9)).values)
    perm["breadth_p"] = perm.groupby("year")["breadth"].transform(lambda s: s.sample(frac=1, random_state=rng.integers(1e9)).values)
    m = d2.drop(columns=["depth", "breadth"], errors="ignore").join(
        perm.set_index(["city", "year"])[["depth_p", "breadth_p"]], on=["city", "year"], how="left")
    m = m.dropna(subset=[Y] + CORE + ["depth_p", "breadth_p"])
    try:
        r = PanelOLS(m[Y], m[["breadth_p", "depth_p"] + CORE], entity_effects=True,
                     time_effects=True, drop_absorbed=True).fit(cov_type="unadjusted")
        perm_b.append(float(r.params["depth_p"]))
    except Exception:
        continue
perm_b = np.array(perm_b)
res["perm"] = {"reps": int(len(perm_b)), "true_b": float(true_b), "mean": float(perm_b.mean()),
               "sd": float(perm_b.std()),
               "p_two_sided": float((np.abs(perm_b) >= abs(true_b)).mean()),
               "p_5pct": float(np.percentile(perm_b, 5)), "p_95pct": float(np.percentile(perm_b, 95))}

# ---- 3. 影响点：留一省、留一年 ----
loo_prov, loo_year = [], []
for prov in sorted(sub["PROVINCE"].unique()):
    s2 = sub[sub["PROVINCE"] != prov]
    try:
        r = twfe(Y, ["breadth", "depth"] + CORE, s2, clus="city")
        loo_prov.append((prov, r["b"]["depth"], r["t"]["depth"], r["N"]))
    except Exception:
        continue
for yv in sorted(sub["year"].unique()):
    s2 = sub[sub["year"] != yv]
    r = twfe(Y, ["breadth", "depth"] + CORE, s2, clus="city")
    loo_year.append((int(yv), r["b"]["depth"], r["t"]["depth"], r["N"]))
lp = pd.DataFrame(loo_prov, columns=["prov", "b", "t", "N"])
ly = pd.DataFrame(loo_year, columns=["year", "b", "t", "N"])
res["loo_prov"] = {"min_b": float(lp["b"].min()), "max_b": float(lp["b"].max()), "max_t": float(lp["t"].max()),
                   "min_t": float(lp["t"].min()), "n_neg": int((lp["b"] < 0).sum()), "n": int(len(lp)),
                   "worst_prov": lp.loc[lp["t"].idxmax(), "prov"]}
res["loo_year"] = {"min_b": float(ly["b"].min()), "max_b": float(ly["b"].max()),
                   "min_t": float(ly["t"].min()), "max_t": float(ly["t"].max()), "n_neg": int((ly["b"] < 0).sum())}

# ---- 4. 领先滞后（前置趋势） ----
r_lag = twfe(Y, ["breadth", "depth_lag"] + CORE, f, clus="city")
r_lead = twfe(Y, ["breadth", "depth_lead"] + CORE, f, clus="city")
r_both = twfe(Y, ["breadth", "depth", "depth_lead"] + CORE, f, clus="city")
res["leadlag"] = {
    "lag": {"b": r_lag["b"]["depth_lag"], "t": r_lag["t"]["depth_lag"], "N": r_lag["N"]},
    "lead": {"b": r_lead["b"]["depth_lead"], "t": r_lead["t"]["depth_lead"], "N": r_lead["N"]},
    "both": {"b": r_both["b"]["depth"], "t": r_both["t"]["depth"],
             "lead_b": r_both["b"]["depth_lead"], "lead_t": r_both["t"]["depth_lead"], "N": r_both["N"]},
}
for k in res["leadlag"]:
    for kk in res["leadlag"][k]:
        res["leadlag"][k][kk] = float(res["leadlag"][k][kk])

# ---- 5. 共线性与变异分解 ----
dd = sub[[Y] + XS + ["code", "year"]].dropna()
Z = demean_multi(dd[XS].values.astype(float), [dd["code"].values, dd["year"].values])
X = pd.DataFrame(Z, columns=XS)
r2_depth = 1 - ((X["depth"] - X["depth"].mean()) @ (X["depth"] - X["depth"].mean())) / (
    (X["depth"] - X["depth"].mean()) @ (X["depth"] - X["depth"].mean()))
# 用其余变量回归 depth 求 R²
others = [c for c in XS if c != "depth"]
Xd = np.column_stack([np.ones(len(X)), X[others].values])
bb = np.linalg.lstsq(Xd, X["depth"].values, rcond=None)[0]
resid = X["depth"].values - Xd @ bb
r2 = 1 - (resid @ resid) / ((X["depth"] - X["depth"].mean()) @ (X["depth"] - X["depth"].mean()))
res["vif"] = {"vif_depth": float(1 / max(1 - r2, 1e-6)), "r2_depth_on_others": float(r2)}
sy = demean_multi(dd[[Y]].values.astype(float), [dd["code"].values, dd["year"].values])[:, 0]
sx = X["depth"].values
res["var"] = {"sd_within_depth": float(sx.std()), "sd_total_depth": float(f["depth"].std()),
              "sd_within_cash": float(sy.std()), "sd_total_cash": float(f[Y].std()),
              "share_within_depth": float(sx.var() / f["depth"].var())}

json.dump(res, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(json.dumps(res, ensure_ascii=False, indent=1))
