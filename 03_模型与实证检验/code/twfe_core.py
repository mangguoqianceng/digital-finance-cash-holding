# -*- coding: utf-8 -*-
"""双向固定效应工具：多向交替投影去均值、城市聚类CR1、Wald约束检验、吸收固定效应2SLS。"""
import numpy as np
import pandas as pd
from scipy import stats


def demean_multi(mat, groups, tol=1e-11, maxit=300):
    """对矩阵各列按多组固定效应交替去均值（groups 为若干等长整数编码数组）。"""
    m = np.asarray(mat, dtype=float).copy()
    for _ in range(maxit):
        prev = m.copy()
        for g in groups:
            gm = pd.DataFrame(m).groupby(g).transform("mean").values
            m -= gm
        if np.max(np.abs(m - prev)) < tol:
            break
    return m


def _ols_cluster(yd, xd, clus, df_dof):
    XtX = xd.T @ xd
    XtXinv = np.linalg.inv(XtX)
    b = XtXinv @ (xd.T @ yd)
    e = yd - xd @ b
    K = xd.shape[1]
    meat = np.zeros((K, K))
    s = pd.Series(clus)
    for _, g in s.groupby(s).indices.items():
        xg, eg = xd[g], e[g]
        v = xg.T @ eg
        meat += np.outer(v, v)
    V = XtXinv @ meat @ XtXinv
    G = s.nunique()
    V *= (G / (G - 1)) * ((len(yd) - 1) / max(df_dof, 1))
    return b, V, e


def twfe(y, X, df, ent="code", yr="year", clus="city", extra_fe=None):
    """企业+年份双向固定效应；extra_fe 为额外固定效应列名（如省份×年份）。"""
    cols = [y] + list(X) + [ent, yr, clus] + ([extra_fe] if extra_fe else [])
    d = df[cols].dropna().reset_index(drop=True)
    Y = d[[y]].values
    Xm = d[list(X)].values
    Z = np.hstack([Y, Xm])
    groups = [d[ent].values, d[yr].values]
    if extra_fe:
        groups.append(d[extra_fe].values)
    zd = demean_multi(Z, groups)
    yd, xd = zd[:, 0], zd[:, 1:]
    N, K = xd.shape
    dof = N - K - (d[ent].nunique() - 1) - (d[yr].nunique() - 1) - 1
    if extra_fe:
        dof -= d[extra_fe].nunique() - 1
    b, V, e = _ols_cluster(yd, xd, d[clus].values, dof)
    se = np.sqrt(np.diag(V))
    t = b / se
    p = 2 * stats.t.sf(np.abs(t), max(dof, 1))
    r2w = 1 - (e @ e) / (yd @ yd)
    return {
        "N": N, "G": d[clus].nunique(), "firms": d[ent].nunique(),
        "names": list(X), "b": dict(zip(X, b)), "se": dict(zip(X, se)),
        "t": dict(zip(X, t)), "p": dict(zip(X, p)), "V": V, "dof": dof, "r2w": r2w,
    }


def wald(res, name1, name2):
    """H0: b1 = b2 (同一方程内的线性约束, 卡方检验)。"""
    i, j = res["names"].index(name1), res["names"].index(name2)
    d = res["b"][name1] - res["b"][name2]
    v = res["V"][i, i] + res["V"][j, j] - 2 * res["V"][i, j]
    chi2 = d ** 2 / v
    return {"diff": d, "chi2": chi2, "p": stats.chi2.sf(chi2, 1)}


def iv_absorbed(y, endog, instr, controls, df, ent="code", yr="year", clus="city"):
    """吸收企业与年份固定效应的2SLS，城市聚类标准误。"""
    cols = [y, endog, instr] + list(controls) + [ent, yr, clus]
    d = df[cols].dropna().reset_index(drop=True)
    W = np.hstack([d[[y]].values, d[[endog, instr] + list(controls)].values])
    zd = demean_multi(W, [d[ent].values, d[yr].values])
    yv, endv, instv = zd[:, 0], zd[:, 1], zd[:, 2]
    cv = zd[:, 3:]
    n = len(yv)
    # 第一阶段
    X1 = np.column_stack([instv, cv])
    XtX1 = X1.T @ X1
    pi = np.linalg.solve(XtX1, X1.T @ endv)
    res1 = endv - X1 @ pi
    # 第一阶段F值(仅工具变量)
    X0 = cv
    b0 = np.linalg.solve(X0.T @ X0, X0.T @ endv)
    rss0 = ((endv - X0 @ b0) ** 2).sum()
    rss1 = (res1 ** 2).sum()
    F = ((rss0 - rss1) / 1) / (rss1 / max(n - X1.shape[1], 1))
    # 第二阶段
    fit = X1 @ pi
    X2 = np.column_stack([fit, cv])
    XtX2 = X2.T @ X2
    b = np.linalg.solve(XtX2, X2.T @ yv)
    e = yv - X2 @ b
    K = X2.shape[1]
    meat = np.zeros((K, K))
    s = pd.Series(d["city"].values)
    for _, g in s.groupby(s).indices.items():
        xg, eg = X2[g], e[g]
        v = xg.T @ eg
        meat += np.outer(v, v)
    V = np.linalg.inv(XtX2) @ meat @ np.linalg.inv(XtX2)
    G = s.nunique()
    dof = n - K - (d[ent].nunique() - 1) - (d[yr].nunique() - 1) - 1
    V *= (G / (G - 1)) * ((n - 1) / max(dof, 1))
    se = np.sqrt(np.diag(V))
    t = b / se
    p = 2 * stats.t.sf(np.abs(t), max(dof, 1))
    return {"N": n, "b": b[0], "se": se[0], "t": t[0], "p": p[0], "F_first": F, "G": G,
            "ctrl_b": b[1:], "ctrl_se": se[1:]}
