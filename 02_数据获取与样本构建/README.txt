第2步　数据获取与样本构建
============================

本文件夹内容
------------
1. 数据来源与样本构建说明.docx
   —— 第2步的交付文档：数据源清单、指数时间形态、企业字段、四家企业匹配
      示例、样本漏斗、年度分布、变量口径、与CSMAR口径的对照、复现清单。
2. 数据说明_数字普惠金融指数与上市公司面板.docx
   —— 早先按 CSMAR 口径写的说明，已被上一份取代，保留备查。
3. code\build_data_doc.py
   —— 生成上述新版说明文档的脚本。
4. data\　—— 全部原始数据与三张可用的成品表（详见下）。

数据源（全部免费公开，不需账号）
--------------------------------
(1) 北京大学数字普惠金融指数
    页面：https://idf.pku.edu.cn/zsbz/bjdxszphjrzs/index.htm
    直链：https://idf.pku.edu.cn/docs/2026-03/ce4f653335c84e0daa4f266ea6f13234.xlsx
    工作表：数据说明 / Note / Regionalism_Code / Provinces /
            Prefecture_Level_Cities / Counties
    城市表关键列：pref_name_year18、pref_code_year18、index_aggregate、
            coverage_breadth、usage_depth、payment、insurance、
            monetary_fund、investment、credit、credit_investigation、
            digitization_level
    取用范围：2011—2023 年，338 个城市；总指数＋覆盖广度＋使用深度＋五个
            分项＋数字化程度。

(2) 上市公司基本信息与企业—城市匹配
    接口：https://datacenter-web.eastmoney.com/api/data/v1/get
          ?reportName=RPT_F10_BASIC_ORGINFO
          &columns=ALL&pageNumber=1&pageSize=1000&source=HSF10&client=PC
    请求头需带 User-Agent 与 Referer: https://emweb.securities.eastmoney.com/
    返回 24,870 条证券记录，字段含注册地址、所属省份、成立日期、上市日期、
    证监会行业、实际控股人。用于把企业落到地级市，并识别国有属性。

(3) 财务报表摘要
    akshare 封装：stock_zcfz_em（资产负债表）、stock_lrb_em（利润表）
    参数：date="YYYY1231"，逐年调用，2011—2023 共 26 次。
    落地文件：data\fin\bs_YYYY.csv 与 data\fin\is_YYYY.csv。

处理链（企业→城市共五轮迭代）
-----------------------------
① 注册地址清洗：去括号内容、去“省/市/区/县”冗余、统一“自治区”写法；
② 按省/自治区切分，取其后第一个“市/地区/盟/自治州”作为候选；
③ 县级市上溯：借助 Counties 表把海安→南通、昆山→苏州、福清→福州；
④ 不规范地址用城市名前缀最长匹配；
⑤ 人工核对四家典型企业（格力—珠海、宁德时代—宁德、福耀—福州、
   比亚迪—深圳、三安光电—厦门）。
结果：A股 7,660 家 → 成功匹配 7,476 家，匹配率 97.6%；回归样本 276 个城市。

样本漏斗
--------
沪深A股 7,660 家
→ 城市匹配成功 7,476 家（97.6%）
→ 2011—2023 有年报 5,127 家 / 57,081 观测
→ 剔除金融业 120 家 / 55,530 观测
→ 剔除 ST 194 家 / 53,073 观测
→ 剔除关键变量缺失 53,067 观测 / 4,814 家 / 276 城
年度观测数：2011 年 2,704 … 2023 年 4,807；国企占比 22.6%；
现金／总资产均值 0.192、中位数 0.154。

data 文件夹清单
---------------
dfi_raw.xlsx            北大指数原始工作簿（四张表全保留）
dfi_city.csv            城市—年指数：总指数、广度、深度、分项、数字化程度
dfi_prov.csv            省级—年指数（稳健性检验“省级指数”一列用）
a_share_geo.csv         企业注册地址、省份、城市（匹配结果底表）
company_master.csv      企业主档：成立日、上市日、行业、控股人
company_master_geo.csv  企业主档并入城市后的版本
holder.csv              实际控股人与国有属性标识
panel.csv               企业—年面板（未做最终清洗）
panel_final.csv         最终回归面板，39 个变量，53,067 行（论文与全部结果
                        均由它生成；这是最关键的一张表）
fin\bs_YYYY.csv         逐年资产负债表摘要（2011—2023）
fin\is_YYYY.csv         逐年利润表摘要（2011—2023）

变量口径（与说明文档一致）
--------------------------
Cash = 货币资金／总资产
DFI = 城市总指数／100；Breadth = 覆盖广度／100；Depth = 使用深度／100
Size = ln(总资产)；Lev = 总负债／总资产；ROA = 净利润／总资产
Growth = 营业收入同比增速；SOE = 实际控股人为国有取 1
Inv = 存货／总资产；AR = 应收账款／总资产；AP = 应付账款／总资产

复现顺序
--------
① 下载 dfi_raw.xlsx → 抽 Prefecture_Level_Cities → dfi_city.csv；
② 调 RPT_F10_BASIC_ORGINFO 得到企业主档 → 地址匹配 → a_share_geo.csv；
③ 逐年调 stock_zcfz_em / stock_lrb_em → fin\bs_*.csv、fin\is_*.csv；
④ 三表按 code—year 合并 → panel.csv → 清洗 → panel_final.csv；
⑤ 进入第3步跑回归。

如实说明
--------
① 上述 ①—④ 的抓取与匹配脚本在本机执行时以临时脚本形式运行，未单独留存
   .py 文件；本 README 记录了直链、接口参数、分页方式与匹配规则，据此可
   完整重建，且原始数据已全部打包在 data\ 内，不必重新下载也能复现结果。
② 公开财报摘要不含固定资产明细、股利分配、利息支出与债务期限结构，这决定
   了第3步不能检验价格通道与期限通道，也留下了“现金去向不可观测”的限制。
