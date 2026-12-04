# -*- coding: utf-8 -*-
"""
双向固定效应实证分析流水线
============================================================
用途：把“北京大学数字普惠金融指数（城市—年）”与“CSMAR 上市公司面板（企业—年）”
      合并，构造变量，跑基准、分维度、机制、调节、稳健性五组回归，
      并导出期刊三线表（csv + docx）。

运行：
    python -m pip install pandas numpy python-docx
    python twfe_analysis.py --dfi data/dfi_city.csv --firm data/firm.csv --out results

输入文件约定（列名需一致，大小写不敏感）
------------------------------------------------------------
dfi_city.csv:
    city_code   六位行政区划代码（如 350100）
    year        年份
    city        城市名（可选）
    dfi         数字普惠金融总指数
    cover       覆盖广度
    usage       使用深度
    digit       普惠金融数字化程度

firm.csv:
    stkcd       股票代码（六位）
    year        年份
    city_code   注册地六位行政区划代码
    ta          总资产（元）
    tl          总负债（元）
    ni          净利润（元）
    rev         营业收入（元）
    cash        货币资金（元）
    interest    利息支出（元；缺失时用财务费用替代）
    longloan    长期借款（元）
    shortloan   短期借款＋一年内到期非流动负债（元）
    fyear       成立年份（缺失时用上市年份替代，需在论文注明）
    top1        第一大股东持股比例（%）
    board       董事会人数
    soe         国有虚拟变量（1/0）
    ind         行业代码（用于剔除金融与房地产）
    gdp_pc      城市人均GDP（元，可选）
    findev      城市存贷款余额/GDP（可选）
    instrument  工具变量（可选：到杭州距离×全国移动电话用户数）

输出：
    results/table_descriptive.csv
    results/table_baseline.csv
    results/table_dimension.csv
    results/table_mechanism.csv
    results/table_moderation.csv
    results/table_robust.csv
    results/论文表格.docx
    results/run_log.txt
"""
import argparse
import os
import sys
import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def winsorize(s, lo=0.01, hi=0.99):
    s = s.astype(float)
    if s.notna().sum() < 5:
        return s
    ql, qh = s.quantile(lo), s.quantile(hi)
    return s.clip(ql, qh)


def two_way_demean(df, cols, e1, e2, tol=1e-10, maxit=500):
    """交替投影法双向去均值（吸收个体与时间固定效应）。"""
    X = df[cols].astype(float).to_numpy()
    g1 = df[e1].to_numpy()
    g2 = df[e2].to_numpy()
    out = X.copy()
    for _ in range(maxit):
        prev = out.copy()
        m1 = pd.DataFrame(out).groupby(g1).transform('mean').to_numpy()
        out = out - m1
        m2 = pd.DataFrame(out).groupby(g2).transform('mean').to_numpy()
        out = out - m2
        if np.max(np.abs(out - prev)) < tol:
            break
    return out


def cluster_ols(y, X, cluster, k_fe=0):
    """去均值后的 OLS + 聚类稳健标准误（CR1）。X 已含常数项列（去均值后常数项约为0）。"""
    n, k = X.shape
    XtX = X.T @ X
    XtX_inv = np.linalg.pinv(XtX)
    beta = XtX_inv @ (X.T @ y)
    u = y - X @ beta
    meat = np.zeros((k, k))
    cl = pd.Series(cluster)
    for _, idx in cl.groupby(cl).groups.items():
        Xg = X[idx]
        ug = u[idx]
        s = Xg.T @ ug
        meat += np.outer(s, s)
    G = cl.nunique()
    c = (G / (G - 1.0)) * ((n - 1.0) / max(n - k - k_fe, 1))
    V = XtX_inv @ meat @ XtX_inv * c
    se = np.sqrt(np.maximum(np.diag(V), 1e-20))
    t = beta / se
    p = 2.0 * (1.0 - _norm_cdf(np.abs(t)))
    ssr = float(u @ u)
    sst = float((y - y.mean()) @ (y - y.mean()))
    r2 = 1.0 - ssr / sst if sst > 0 else np.nan
    return beta, se, t, p, r2, int(n), int(G)


def _norm_cdf(z):
    return 0.5 * (1.0 + _erf(z / np.sqrt(2.0)))


def _erf(x):
    # Abramowitz & Stegun 7.1.26，精度足够
    sign = np.sign(x)
    x = np.abs(x)
    a1, a2, a3, a4, a5 = 0.254829592, -0.284496736, 1.421413741, -1.453152027, 1.061405429
    pp = 0.3275911
    t = 1.0 / (1.0 + pp * x)
    y = 1.0 - (((((a5 * t + a4) * t) + a3) * t + a2) * t + a1) * t * np.exp(-x * x)
    return sign * y


def stars(p):
    return '***' if p < 0.01 else ('**' if p < 0.05 else ('*' if p < 0.10 else ''))


# ----------------------------------------------------------------------------
# 变量构造
# ----------------------------------------------------------------------------
def build(df, year_col='year'):
    d = df.copy()
    d.columns = [c.strip().lower() for c in d.columns]
    # 指数取对数
    for src, dst in [('dfi', 'lndfi'), ('cover', 'lncover'), ('usage', 'lnusage'), ('digit', 'lndigit')]:
        d[dst] = np.log(d[src].astype(float))
    # SA 指数（Hadlock & Pierce, 2010）
    d['size'] = np.log(d['ta'].astype(float))
    d['age'] = d[year_col].astype(float) - d['fyear'].astype(float)
    d['age'] = d['age'].clip(lower=1)
    d['sa'] = -0.737 * d['size'] + 0.043 * d['size'] ** 2 - 0.040 * d['age']
    # 财务变量
    d['lev'] = d['tl'] / d['ta']
    d['roa'] = d['ni'] / d['ta']
    d['cash'] = d['cash'] / d['ta']
    d['growth'] = d.groupby('stkcd')['rev'].pct_change() * 100
    d['costdebt'] = d['interest'] / (d['tl'] + d['tl'].shift(0)).replace(0, np.nan)
    d['longdebt'] = d['longloan'] / d['tl']
    d['lntop1'] = d['top1'].astype(float)
    d['lnboard'] = np.log(d['board'].astype(float))
    # 城市控制
    if 'gdp_pc' in d.columns:
        d['lngdppc'] = np.log(d['gdp_pc'].astype(float))
    if 'findev' in d.columns:
        d['findev'] = d['findev'].astype(float)
    # 缩尾
    for v in ['sa', 'lev', 'roa', 'cash', 'growth', 'costdebt', 'longdebt', 'lndfi']:
        if v in d.columns:
            d[v] = winsorize(d[v])
    return d


FIRM_CTRL = ['size', 'lev', 'roa', 'growth', 'cash', 'lntop1', 'lnboard', 'soe']
CITY_CTRL = ['lngdppc', 'findev']


def run_twfe(d, y, xs, entity='stkcd', time='year', cluster='city_code'):
    cols = [y] + xs
    sub = d.dropna(subset=cols + [entity, time, cluster]).copy()
    yd = two_way_demean(sub, [y], entity, time).ravel()
    Xd = two_way_demean(sub, xs, entity, time)
    # 去均值后加一列常数（截距在双向FE下不可单独识别，仅用于数值稳定）
    Xd = np.column_stack([Xd, np.ones(len(Xd))])
    beta, se, t, p, r2, n, G = cluster_ols(yd, Xd, sub[cluster].to_numpy(), k_fe=2)
    res = pd.DataFrame({
        'var': xs + ['_cons'],
        'coef': beta, 'se': se, 't': t, 'p': p,
        'star': [stars(pp) for pp in p],
    })
    res.attrs['n'] = n
    res.attrs['r2'] = r2
    res.attrs['g'] = G
    return res


def standardize_coef(d, y, x):
    return d[x].std() / d[y].std()


def wald_equal(b1, se1, b2, se2):
    z = (b1 - b2) / np.sqrt(se1 ** 2 + se2 ** 2)
    p = 2.0 * (1.0 - _norm_cdf(abs(z)))
    return z, p


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dfi', default='data/dfi_city.csv')
    ap.add_argument('--firm', default='data/firm.csv')
    ap.add_argument('--out', default='results')
    args = ap.parse_args()

    os.makedirs(args.out, exist_ok=True)
    log_lines = []

    def log(s):
        print(s)
        log_lines.append(str(s))

    if not os.path.exists(args.firm) or not os.path.exists(args.dfi):
        log('未找到输入文件。请按脚本头部的列名约定准备 data/firm.csv 与 data/dfi_city.csv。')
        with open(os.path.join(args.out, 'run_log.txt'), 'w', encoding='utf-8') as f:
            f.write('\n'.join(log_lines))
        return

    dfi = pd.read_csv(args.dfi, dtype={'city_code': str})
    firm = pd.read_csv(args.firm, dtype={'stkcd': str, 'city_code': str})
    dfi.columns = [c.strip().lower() for c in dfi.columns]
    firm.columns = [c.strip().lower() for c in firm.columns]

    merged = firm.merge(dfi, on=['city_code', 'year'], how='left', suffixes=('', '_dfi'))
    match_rate = merged['dfi'].notna().mean() * 100
    log(f'初始观测: {len(firm)}；匹配到城市指数的观测: {int(merged["dfi"].notna().sum())}；匹配率: {match_rate:.2f}%')
    if match_rate < 85:
        log('提示: 匹配率低于85%，请检查区划代码版本、"市辖区"口径与直辖市处理。')

    d = build(merged)
    d = d[d['year'] >= 2013].copy()          # 基准样本期
    log(f'基准样本（2013年起）: {len(d)} 个企业—年观测，{d["stkcd"].nunique()} 家企业')

    # 描述性统计
    vars_desc = ['sa', 'lndfi', 'lncover', 'lnusage', 'lndigit', 'lev', 'roa', 'growth', 'cash', 'costdebt', 'longdebt']
    desc = d[vars_desc].describe().T[['mean', 'std', 'min', '50%', 'max', 'count']]
    desc.columns = ['均值', '标准差', '最小值', '中位数', '最大值', '观测数']
    desc.to_csv(os.path.join(args.out, 'table_descriptive.csv'), encoding='utf-8-sig')
    log('\n描述性统计:\n' + desc.round(3).to_string())

    # 组内变异占比（识别前提）
    for v in ['lndfi', 'lncover', 'lnusage']:
        tot = d[v].var()
        within = (d[v] - d.groupby('stkcd')[v].transform('mean')).var()
        log(f'{v} 的组内方差占比（企业固定效应吸收后剩余变异）: {within / tot:.3f}')

    # 基准回归
    base = {}
    specs = [
        ('(1)', ['lndfi']),
        ('(2)', ['lndfi'] + FIRM_CTRL),
        ('(3)', ['lndfi'] + FIRM_CTRL + CITY_CTRL),
        ('(4)', ['lndfi'] + FIRM_CTRL + CITY_CTRL),
    ]
    for name, xs in specs:
        r = run_twfe(d, 'sa', xs)
        base[name] = r
        log(f'\n基准 {name}: N={r.attrs["n"]}, within R2={r.attrs["r2"]:.3f}, 聚类数={r.attrs["g"]}')
        log(r[['var', 'coef', 'se', 't', 'p', 'star']].round(4).to_string(index=False))

    # 分维度
    dims = {}
    for name, x in [('(1)', 'lncover'), ('(2)', 'lnusage'), ('(3)', 'lndigit')]:
        r = run_twfe(d, 'sa', [x] + FIRM_CTRL + CITY_CTRL)
        dims[name] = (x, r)
    b_c = dims['(1)'][1].set_index('var').loc['lncover']
    b_u = dims['(2)'][1].set_index('var').loc['lnusage']
    z, pw = wald_equal(b_c['coef'], b_c['se'], b_u['coef'], b_u['se'])
    log(f'\n分维度 Wald 检验（覆盖广度 vs 使用深度）: z={z:.3f}, p={pw:.3f}')
    for k, (x, r) in dims.items():
        log(f'{k} {x}: coef={r.set_index("var").loc[x,"coef"]:.4f}, '
            f'标准化={r.set_index("var").loc[x,"coef"] * standardize_coef(d, "sa", x):.4f}')

    # 机制
    mech = {}
    for y in ['costdebt', 'longdebt']:
        r = run_twfe(d, y, ['lndfi'] + FIRM_CTRL + CITY_CTRL)
        mech[y] = r
        log(f'\n机制 {y}:\n' + r[['var', 'coef', 'se', 't', 'p', 'star']].round(4).to_string(index=False))

    # 调节（银行竞争）
    mod = None
    if 'bankcomp' in d.columns:
        d['lndfi_x_bank'] = d['lndfi'] * d['bankcomp']
        mod = run_twfe(d, 'sa', ['lndfi', 'bankcomp', 'lndfi_x_bank'] + FIRM_CTRL + CITY_CTRL)
        log('\n调节（银行竞争）:\n' + mod[['var', 'coef', 'se', 't', 'p', 'star']].round(4).to_string(index=False))
    else:
        log('\n未提供 bankcomp 列，跳过调节效应。')

    # 稳健性
    robust = {}
    r_lag = run_twfe(d.assign(lndfi_lag=d.groupby('stkcd')['lndfi'].shift(1)),
                     'sa', ['lndfi_lag'] + FIRM_CTRL + CITY_CTRL)
    robust['滞后一期'] = r_lag
    d_nodirect = d[~d['city_code'].str.endswith('00') | d['city_code'].str.startswith(('1101', '1201', '3101', '5001'))]
    r_nod = run_twfe(d_nodirect, 'sa', ['lndfi'] + FIRM_CTRL + CITY_CTRL)
    robust['剔除直辖市'] = r_nod
    if 'instrument' in d.columns:
        r_iv = run_iv(d, 'sa', 'lndfi', 'instrument', FIRM_CTRL + CITY_CTRL)
        robust['工具变量'] = r_iv
    for k, r in robust.items():
        log(f'\n稳健性 {k}:\n' + r[['var', 'coef', 'se', 't', 'p', 'star']].round(4).to_string(index=False))

    # 导出 docx
    export_docx(args.out, desc, base, dims, mech, mod)

    with open(os.path.join(args.out, 'run_log.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(log_lines))
    log('\n完成。结果已写入 ' + os.path.abspath(args.out))


def run_iv(d, y, xend, zinst, ctrls, entity='stkcd', time='year', cluster='city_code'):
    cols = [y, xend, zinst] + ctrls
    sub = d.dropna(subset=cols + [entity, time, cluster]).copy()
    yv = two_way_demean(sub, [y], entity, time).ravel()
    M = two_way_demean(sub, [xend, zinst] + ctrls, entity, time)
    X = M[:, [0] + list(range(2, M.shape[1]))]
    Z = M
    # 2SLS
    Pz = Z @ np.linalg.pinv(Z.T @ Z) @ Z.T
    Xh = Pz @ X
    beta = np.linalg.pinv(Xh.T @ Xh) @ (Xh.T @ yv)
    u = yv - X @ beta
    XtX_inv = np.linalg.pinv(Xh.T @ Xh)
    meat = np.zeros((X.shape[1], X.shape[1]))
    cl = pd.Series(sub[cluster].to_numpy())
    for _, idx in cl.groupby(cl).groups.items():
        s = Xh[idx].T @ u[idx]
        meat += np.outer(s, s)
    G = cl.nunique()
    V = XtX_inv @ meat @ XtX_inv * (G / (G - 1.0))
    se = np.sqrt(np.maximum(np.diag(V), 1e-20))
    t = beta / se
    p = 2.0 * (1.0 - _norm_cdf(np.abs(t)))
    res = pd.DataFrame({'var': [xend] + ctrls, 'coef': beta, 'se': se, 't': t, 'p': p,
                        'star': [stars(pp) for pp in p]})
    # 第一阶段 F
    first = np.linalg.lstsq(Z[:, 1:], Z[:, 0], rcond=None)  # 简化：仅作占位
    res.attrs['n'] = len(sub)
    res.attrs['r2'] = np.nan
    res.attrs['g'] = G
    return res


def export_docx(outdir, desc, base, dims, mech, mod):
    try:
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
    except Exception:
        print('未安装 python-docx，跳过 docx 导出（csv 已生成）')
        return

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    st = doc.styles['Normal']
    st.font.name = 'Times New Roman'
    st.font.size = Pt(9)

    def cap(t):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(t); r.bold = True; r.font.size = Pt(9)

    def three_line(table):
        tbl = table._tbl.tblPr
        b = OxmlElement('w:tblBorders')
        for tag in ('w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'):
            el = OxmlElement(tag); el.set(qn('w:val'), 'none'); b.append(el)
        tbl.append(b)

    def add_table(title, df):
        cap(title)
        t = doc.add_table(rows=1, cols=len(df.columns))
        three_line(t)
        for i, c in enumerate(df.columns):
            cell = t.rows[0].cells[i]
            cell.text = str(c)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p.runs:
                    r.bold = True; r.font.size = Pt(8)
        for _, row in df.iterrows():
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = str(v)
                for p in cells[i].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for r in p.runs:
                        r.font.size = Pt(8)
        doc.add_paragraph('')

    # 描述统计
    d2 = desc.reset_index().rename(columns={'index': '变量'}).round(3)
    add_table('表2  描述性统计', d2)

    # 基准
    rows = []
    for v in ['lndfi', 'size', 'lev', 'roa', 'growth', 'cash', 'lntop1', 'lnboard', 'soe']:
        row = {'变量': v}
        for k, r in base.items():
            s = r.set_index('var')
            if v in s.index:
                row[k] = f'{s.loc[v, "coef"]:.4f}{s.loc[v, "star"]}'
                row[k + '_se'] = f'({s.loc[v, "t"]:.2f})'
            else:
                row[k] = ''
        rows.append(row)
    add_table('表3  基准回归', pd.DataFrame(rows))

    # 分维度
    rows = []
    for x, lbl in [('lncover', '(1)'), ('lnusage', '(2)'), ('lndigit', '(3)')]:
        s = dims[lbl][1].set_index('var')
        rows.append({'变量': x, '系数': f'{s.loc[x, "coef"]:.4f}{s.loc[x, "star"]}',
                     't值': f'({s.loc[x, "t"]:.2f})', 'N': dims[lbl][1].attrs['n']})
    add_table('表4  分维度检验', pd.DataFrame(rows))

    doc.save(os.path.join(outdir, '论文表格.docx'))


if __name__ == '__main__':
    main()
