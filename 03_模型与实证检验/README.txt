第3步　模型与实证检验
========================

本文件夹内容
------------
论文_数字普惠金融与企业现金持有.docx      最终论文（含六张正文表＋附录两张表）
基准结果有效性检验报告.docx              第3步的检验报告（六类检验，七张表）
旧版初稿\论文初稿_数字普惠金融与企业融资约束.docx   早期占位稿（数值为空），备查
code\   复现全部数字的脚本
results\ 脚本输出的三份结果 JSON

code 里每个文件做什么
---------------------
twfe_core.py           底层估计器：多向交替去均值（企业、年份、省份×年份）、
                       城市聚类 CR1 标准误、Wald 相等检验、吸收固定效应的
                       2SLS。其余脚本都调用它，不依赖 linearmodels 的面板接口。
run_regressions.py     主回归：描述统计、基准四列、分维度同方程、交互（国企、
                       大规模）、稳健六组、工具变量，输出 results.json。
validate_baseline.py  有效性检验：三种聚类口径、300 次置换、留一省、留一年、
                       领先滞后、VIF 与组内变异分解，输出 results_validation.json。
twfe_analysis.py       早期探索脚本（SA 指数、财务费用等被解释变量的试算），
                       保留用于说明“为什么换因变量”。
build_paper.py         生成最终论文 docx（三线表、表注、GB/T 7714 参考文献）。
build_validation_doc.py 生成检验报告 docx。

运行顺序与依赖
--------------
    python run_regressions.py        # → results.json
    python validate_baseline.py      # → results_validation.json
    python build_paper.py            # → 论文 docx
    python build_validation_doc.py   # → 检验报告 docx

依赖：pandas 3.1.2、numpy、linearmodels 7.1（仅工具变量一节对照用）、
statsmodels、scipy、python-docx。输入为 ..\02_数据获取与样本构建\data\
panel_final.csv；脚本内路径按本机绝对路径写死，换机器需改 BASE。

results 里每份文件对应哪些表
----------------------------
results.json
  desc   → 表2 描述统计
  base   → 表3 基准回归（m1 总指数、m2 广度、m3 深度、m4 广度与深度同方程）
  wald   → 表3 底部“两系数相等”检验
  het    → 表4 交互（国企、大规模）
  rob    → 表5 稳健六列
  iv     → 表6 工具变量
  inter/extra → 表4 补充与描述统计均值
results_validation.json
  cluster_firm / cluster_city / cluster_two-way → 检验报告表1
  perm        → 表2 置换检验
  loo_prov / loo_year → 表3 影响点
  leadlag     → 表4 领先与滞后
  vif / var   → 表5 共线性与组内变异
results_explain.json
  lev / ap_a / ncwc → 检验报告表6 竞争性解释

关键数字（便于核对）
--------------------
样本 53,067 观测 / 4,814 家 / 276 城 / 2011—2023；回归用 49,123（滞后变量损失）
基准：DFI −0.0388（t=−2.01）；Breadth −0.0004（t=−0.03）；
      Depth −0.0531（t=−3.13）；同方程 Breadth 0.0059（0.41）、Depth −0.0535（−3.11）；
      Wald χ²=5.74、p=0.017
稳健：剔除直辖市 −0.0667（−7.29）；截止 2019 −0.0295（−2.02）；滞后一期 −0.0525（−3.15）；
      省级指数 −0.0257（−1.84）；省份×年份 FE −0.0459（−3.87）
IV：−0.0748（−3.17），第一阶段 F=21,679
检验：企业聚类 t=−5.79；城市聚类 t=−3.11；置换 300 次 p<0.003；
      留一省 31/31 为负（最弱 t=−2.19）；留一年 13/13 为负

两个必须知道的口径事实
----------------------
① 双向聚类与城市聚类数值相同，因为企业嵌套于城市，两组聚类退化为同一组；
   论文因此以城市聚类为准，属最保守口径。
② 使用深度的组内方差仅占总方差约 1%，这是“城市—年份”型变量的常态；
   覆盖广度因组内变异更小、更接近共同趋势，被年份固定效应吸收而不显著。
