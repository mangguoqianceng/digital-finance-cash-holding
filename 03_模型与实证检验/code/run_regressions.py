# -*- coding: utf-8 -*-
"""论文第四部分：全部实证结果（输出 results.json 供 Word 表格直接引用）。"""
import json
import os
import sys

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from twfe_core import iv_absorbed, twfe, wald

D = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文\data"
OUT = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文\results.json"

f = pd.read_csv(os.path.join(D, "panel.csv"), dtype={"code": str})
f["code"] = f["code"].str.zfill(6)

# 应付账款、现金/营业收入
ap = []
for y in range(2011, 2024):
    b = pd.read_csv(os.path.join(D, "fin", f"bs_{y}.csv"), dtype={"股票代码": str})
    b["code"] = b["股票代码"].str.zfill(6)
    b["year"] = y
    ap.append(b[["code", "year", "负债-应付账款"]].rename(columns={"负债-应付账款": "ap"}))
f = f.merge(pd.concat(ap, ignore_index=True), on=["code", "year"], how="left")
f["ap_a"] = f["ap"] / f["ta"]
f["cash_rev"] = f["cash"] / f["rev"]
f["prov_year"] = f["PROVINCE"].astype(str) + "_" + f["year"].astype(str)
for v in ["ap_a", "cash_rev"]:
    lo, hi = f[v].quantile(0.01), f[v].quantile(0.99)
    f[v] = f[v].clip(lo, hi)

# 省级指数
pv = pd.read_csv(os.path.join(D, "dfi_prov.csv")).rename(
    columns={"dfi": "dfi_p", "breadth": "breadth_p", "depth": "depth_p"})
pv["PROVINCE"] = pv["prov"].str.replace("省", "").str.replace("市", "").str.replace("自治区", "").str.replace("壮族", "").str.replace("回族", "").str.replace("维吾尔", "")
f = f.merge(pv[["year", "PROVINCE", "dfi_p", "breadth_p", "depth_p"]], on=["year", "PROVINCE"], how="left", suffixes=("", "_p"))
for v in ["dfi_p", "breadth_p", "depth_p"]:
    if v in f:
        f[v] = f[v] / 100

# 城市层面滞后一期 + 同省其他城市均值（工具变量）
idx = pd.read_csv(os.path.join(D, "dfi_city.csv"))
idx["PROVINCE"] = idx["city_code"].astype(str).str[:2]
lag = idx[["city", "year", "dfi", "depth", "breadth"]].copy()
lag["year"] += 1
lag = lag.rename(columns={"dfi": "dfi_l1", "depth": "depth_l1", "breadth": "breadth_l1"})
for v in ["dfi_l1", "depth_l1", "breadth_l1"]:
    lag[v] = lag[v] / 100
f = f.merge(lag, on=["city", "year"], how="left")

idx["grp"] = idx["PROVINCE"]
agg = idx.groupby(["PROVINCE", "year"]).agg(s=("depth", "sum"), n=("depth", "size")).reset_index()
idx = idx.merge(agg, on=["PROVINCE", "year"], how="left")
idx["depth_loo"] = (idx["s"] - idx["depth"]) / (idx["n"] - 1)
idx["depth_loo"] = idx["depth_loo"] / 100
f = f.merge(idx[["city", "year", "depth_loo"]], on=["city", "year"], how="left")

# 融资约束分组（SA 指数按年份中位数）
f["fc_hi"] = f.groupby("year")["fc"].transform(lambda s: s > s.median())
f["big"] = f.groupby("year")["ta"].transform(lambda s: s > s.median())

CORE = ["size", "lev", "roa", "growth", "inv_a", "ar_a", "ap_a"]
EAST = ["北京", "天津", "河北", "辽宁", "上海", "江苏", "浙江", "福建", "山东", "广东", "海南"]


def star(p):
    return "***" if p < 0.01 else "**" if p < 0.05 else "*" if p < 0.1 else ""


def cell(res, v):
    return {"coef": round(res["b"][v], 4), "se": round(res["se"][v], 4),
            "t": round(res["t"][v], 2), "p": round(res["p"][v], 3), "star": star(res["p"][v])}


R = {"sample": {"N": int(len(f)), "firms": int(f["code"].nunique()),
                "cities": int(f["city"].nunique()), "years": [int(f["year"].min()), int(f["year"].max())]}}

# ---------- 表1 描述统计 ----------
desc = {}
for v in ["cash_a", "dfi", "breadth", "depth", "lev", "roa", "size", "growth", "inv_a", "ar_a", "ap_a", "fc"]:
    s = f[v].dropna()
    desc[v] = {"N": int(s.count()), "mean": round(s.mean(), 4), "sd": round(s.std(), 4),
               "min": round(s.min(), 4), "p50": round(s.median(), 4), "max": round(s.max(), 4),
               "p25": round(s.quantile(0.25), 4), "p75": round(s.quantile(0.75), 4)}
R["desc"] = desc

# ---------- 表2 基准 ----------
base = {}
r1 = twfe("cash_a", ["dfi"] + CORE, f, clus="city")
r2 = twfe("cash_a", ["breadth"] + CORE, f, clus="city")
r3 = twfe("cash_a", ["depth"] + CORE, f, clus="city")
r4 = twfe("cash_a", ["breadth", "depth"] + CORE, f, clus="city")
base["m1"] = {"key": ["dfi"], "c": {v: cell(r1, v) for v in ["dfi"]}, "N": r1["N"], "r2w": round(r1["r2w"], 3), "G": r1["G"]}
base["m2"] = {"key": ["breadth"], "c": {v: cell(r2, v) for v in ["breadth"]}, "N": r2["N"], "r2w": round(r2["r2w"], 3), "G": r2["G"]}
base["m3"] = {"key": ["depth"], "c": {v: cell(r3, v) for v in ["depth"]}, "N": r3["N"], "r2w": round(r3["r2w"], 3), "G": r3["G"]}
base["m4"] = {"key": ["breadth", "depth"], "c": {v: cell(r4, v) for v in ["breadth", "depth"]},
              "N": r4["N"], "r2w": round(r4["r2w"], 3), "G": r4["G"]}
w = wald(r4, "breadth", "depth")
base["wald"] = {"diff": round(w["diff"], 4), "chi2": round(w["chi2"], 2), "p": round(w["p"], 3)}
R["base"] = base

# ---------- 表3 异质性 ----------
het = {}
for nm, sub in [("民企", f[~f["soe"]]), ("国企", f[f["soe"]]),
                ("高约束", f[f["fc_hi"]]), ("低约束", f[~f["fc_hi"]]),
                ("小规模", f[~f["big"]]), ("大规模", f[f["big"]]),
                ("东部", f[f["PROVINCE"].isin(EAST)]), ("中西部", f[~f["PROVINCE"].isin(EAST)])]:
    try:
        r = twfe("cash_a", ["breadth", "depth"] + CORE, sub, clus="city")
        het[nm] = {"breadth": cell(r, "breadth"), "depth": cell(r, "depth"), "N": r["N"], "G": r["G"]}
    except Exception as e:
        het[nm] = {"err": str(e)}
R["het"] = het

# ---------- 表4 稳健性 ----------
rob = {}
sub_no_muni = f[~f["PROVINCE"].isin(["北京", "上海", "天津", "重庆"])]
r = twfe("cash_a", ["breadth", "depth"] + CORE, sub_no_muni, clus="city")
rob["r1_剔除直辖市"] = {"breadth": cell(r, "breadth"), "depth": cell(r, "depth"), "N": r["N"]}
sub_post = f[f["year"] <= 2019]
r = twfe("cash_a", ["breadth", "depth"] + CORE, sub_post, clus="city")
rob["r2_截止2019"] = {"breadth": cell(r, "breadth"), "depth": cell(r, "depth"), "N": r["N"]}
f["depth_lead"] = np.nan
r = twfe("cash_a", ["breadth_l1", "depth_l1"] + CORE, f, clus="city")
rob["r3_滞后一期"] = {"breadth": cell(r, "breadth_l1"), "depth": cell(r, "depth_l1"), "N": r["N"]}
r = twfe("cash_a", ["breadth_p", "depth_p"] + CORE, f, clus="city")
rob["r4_省级指数"] = {"breadth": cell(r, "breadth_p"), "depth": cell(r, "depth_p"), "N": r["N"]}
r = twfe("cash_a", ["breadth", "depth"] + CORE, f, clus="city", extra_fe="prov_year")
rob["r5_省份年份FE"] = {"breadth": cell(r, "breadth"), "depth": cell(r, "depth"), "N": r["N"]}
r = twfe("cash_rev", ["breadth", "depth"] + ["size", "lev", "roa", "growth"] + ["inv_a", "ar_a", "ap_a"], f, clus="city")
rob["r6_现金营业收入比"] = {"breadth": cell(r, "breadth"), "depth": cell(r, "depth"), "N": r["N"]}
R["rob"] = rob

# ---------- 表5 工具变量 ----------
iv = iv_absorbed("cash_a", "depth", "depth_loo", ["breadth"] + CORE, f, clus="city")
R["iv"] = {"coef": round(iv["b"], 4), "se": round(iv["se"], 4), "t": round(iv["t"], 2),
           "p": round(iv["p"], 3), "F": round(iv["F_first"], 1), "N": iv["N"], "G": iv["G"]}

# ---------- 表3 交互项（可检验的组间差异） ----------
f["soe_i"] = f["soe"].astype(int)
f["big_i"] = f["big"].astype(int)
f["d_x_soe"] = f["depth"] * f["soe_i"]
f["d_x_big"] = f["depth"] * f["big_i"]
i1 = twfe("cash_a", ["depth", "d_x_soe"] + CORE, f, clus="city")
i2 = twfe("cash_a", ["depth", "d_x_big", "big_i"] + CORE, f, clus="city")
R["inter"] = {
    "soe": {"depth": cell(i1, "depth"), "inter": cell(i1, "d_x_soe"), "N": i1["N"], "r2w": round(i1["r2w"], 3)},
    "big": {"depth": cell(i2, "depth"), "inter": cell(i2, "d_x_big"), "N": i2["N"], "r2w": round(i2["r2w"], 3)},
}
R["extra"] = {"cash_mean": round(f["cash_a"].mean(), 4), "cash_p50": round(f["cash_a"].median(), 4),
              "soe_share": round(f["soe"].mean(), 3), "depth_sd": round(f["depth"].std(), 4)}


with open(OUT, "w", encoding="utf-8") as fh:
    json.dump(R, fh, ensure_ascii=False, indent=1)

print("样本", R["sample"])
print("\n基准:")
for k in ["m1", "m2", "m3", "m4"]:
    print(" ", k, json.dumps(base[k], ensure_ascii=False))
print("  Wald:", base["wald"])
print("\n异质性:")
for k, v in het.items():
    print(" ", k, json.dumps(v, ensure_ascii=False))
print("\n稳健性:")
for k, v in rob.items():
    print(" ", k, json.dumps(v, ensure_ascii=False))
print("\nIV:", json.dumps(R["iv"], ensure_ascii=False))
print("\n描述统计:")
print(pd.DataFrame(desc).T.to_string())
