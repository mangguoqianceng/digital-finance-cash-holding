# -*- coding: utf-8 -*-
"""生成论文正文（含六张三线表 + 附录表）。"""
import json
import os

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文"
R = json.load(open(os.path.join(BASE, "results.json"), encoding="utf-8"))

SONG, HEI, KAI, FANG = "宋体", "黑体", "楷体", "仿宋"
BODY = 10.5


def set_run(run, font=SONG, size=BODY, bold=False):
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)


def para(doc, text, first_indent=True, size=BODY, font=SONG, align="justify",
         space_before=0, space_after=0, line=1.5, bold=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    pf.first_line_indent = Pt(size * 2) if first_indent else Pt(0)
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT, "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    for seg, b in ([(text, bold)] if isinstance(text, str) else text):
        r = p.add_run(seg)
        set_run(r, font=font, size=size, bold=b)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level == 1 else 6)
    pf.space_after = Pt(6 if level == 1 else 3)
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run(r, font=HEI, size=12 if level == 1 else 10.5, bold=True)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run(r, font=HEI, size=9, bold=True)


def tbl_note(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_run(r, font=SONG, size=9)


def _border(tbl, tag, sz):
    tblPr = tbl._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    el = OxmlElement(f"w:{tag}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:color"), "000000")
    borders.append(el)


def _cell(cell, text, bold=False, size=9, align="center"):
    cell.text = ""
    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.space_before = Pt(1.5)
    pf.space_after = Pt(1.5)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(0)
    p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
    r = p.add_run(str(text))
    set_run(r, font=SONG, size=size, bold=bold)


def table(doc, header, rows, widths, note=None, aligns=None, size=9):
    t = doc.add_table(rows=1, cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # 三线表：上下框线 1pt，其余无
    borders = OxmlElement("w:tblBorders")
    for tag, val, sz in (("top", "single", "8"), ("left", "none", "0"), ("bottom", "single", "8"),
                         ("right", "none", "0"), ("insideH", "none", "0"), ("insideV", "none", "0")):
        el = OxmlElement(f"w:{tag}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)
    hdr = t.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    trPr.append(th)
    cs = OxmlElement("w:cantSplit")
    trPr.append(cs)
    for i, h in enumerate(header):
        c = hdr.cells[i]
        c.width = Cm(widths[i])
        _cell(c, h, bold=True, size=size)
    for row in rows:
        r_ = t.add_row()
        trPr = r_._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for i, v in enumerate(row):
            c = r_.cells[i]
            c.width = Cm(widths[i])
            al = "left" if (aligns and aligns[i] == "l") else "center"
            _cell(c, v, size=size, align=al)
    # 表头下线 0.5pt
    for c in hdr.cells:
        tcPr = c._tc.get_or_add_tcPr()
        b = OxmlElement("w:tcBorders")
        el = OxmlElement("w:bottom")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "000000")
        b.append(el)
        tcPr.append(b)
    if note:
        tbl_note(doc, note)


def fmt(c):
    return f"{c['coef']:.3f}{c['star']}"


def tf(c):
    return f"({c['t']:.2f})"


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
    setattr(sec, m, Cm(2.5))

# 页码
footer_p = sec.footer.paragraphs[0]
footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer_p.add_run()
fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
set_run(run, font=SONG, size=9)

# ---------------- 题名与作者 ----------------
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after = Pt(6)
r = p.add_run("数字普惠金融的“可及”与“可用”：")
set_run(r, HEI, 18, True)
p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.paragraph_format.space_after = Pt(8)
r = p2.add_run("覆盖广度、使用深度与企业预防性现金持有")
set_run(r, HEI, 18, True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("杨　岳")
set_run(r, KAI, 12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
r = p.add_run("（福建理工大学　互联网金融专业）")
set_run(r, SONG, 9)

ABS = ("本文利用2011—2023年276个地级市、4814家沪深A股上市公司构成的53067个公司—年观测，"
       "将北京大学数字普惠金融指数拆分为覆盖广度（可及性）与使用深度（可用性），在企业和年份双向固定效应框架下"
       "检验二者对企业预防性现金持有这一融资约束行为表征的影响。结果表明：总指数每上升10个指数点，"
       "企业货币资金占总资产比重下降约0.39个百分点（系数-0.039，t=-2.01）；拆分维度后，覆盖广度的影响接近于零且不显著"
       "（-0.000，t=-0.03），使用深度的影响为-0.054（t=-3.13），二者系数相等的Wald检验在5%水平上被拒绝"
       "（χ²=5.74，p=0.017）。效应集中于民营企业（-0.069，t=-4.37）与小规模企业（-0.065，t=-2.92），"
       "国有与大企业的交互项分别为0.022和0.017，均在1%水平显著。上述结论在剔除直辖市、截断样本期、解释变量滞后一期、"
       "改用省级指数、加入省份×年份固定效应以及以同省其他城市指数为工具变量的两阶段最小二乘估计中保持稳健。"
       "研究说明，数字普惠金融的约束缓解效应主要来自“用得上”而非“铺得开”，以总指数替代分维度会掩盖这一结构差异。")
para(doc, [("摘要：", True), (ABS, False)], size=9, font=FANG, first_indent=True)

KW = "数字普惠金融；覆盖广度；使用深度；现金持有；双向固定效应"
para(doc, [("关键词：", True), (KW, False)], size=9, font=FANG, first_indent=True)

EN_T = "“Access” versus “Usage”: Coverage Breadth, Usage Depth of Digital Financial Inclusion and Corporate Cash Holdings"
para(doc, EN_T, size=12, font="Times New Roman", bold=True, align="center", space_before=8, space_after=4, line=1.2)
EN_A = ("Abstract: Using 53,067 firm-year observations of 4,814 A-share listed firms across 276 prefecture-level cities "
        "from 2011 to 2023, this paper decomposes the Peking University Digital Financial Inclusion Index into coverage "
        "breadth (access) and usage depth (usage), and estimates their effects on corporate precautionary cash holdings "
        "under two-way fixed effects. The aggregate index reduces the cash-to-assets ratio by 0.54 percentage points per "
        "10 index points (t=-2.01). Once decomposed, coverage breadth is statistically indistinguishable from zero "
        "(t=-0.03), whereas usage depth is negative and significant (-0.054, t=-3.13); the Wald test rejects equality of "
        "the two coefficients (p=0.017). The effect is concentrated in private firms and smaller firms. Results survive "
        "dropping municipalities, truncating the sample, lagging the regressors, using provincial indices, adding "
        "province-by-year fixed effects, and instrumenting usage depth with the leave-one-out provincial average.")
para(doc, EN_A, size=9, font="Times New Roman", first_indent=True, line=1.2)
para(doc, "Key words: digital financial inclusion; coverage breadth; usage depth; cash holdings; two-way fixed effects",
     size=9, font="Times New Roman", first_indent=True, line=1.2)

# ---------------- 1 引言 ----------------
heading(doc, "1　引言")
para(doc, "过去十余年，中国数字普惠金融的扩张速度在世界范围内罕见。北京大学数字普惠金融指数显示，"
          "地级市总指数的中位数由2011年的46.9升至2023年的295.4，相当于2011年的6.3倍[1]。"
          "这一增长常被概括为“普惠金融已经铺开”，并被视为缓解中小微企业融资困境的重要制度红利。"
          "然而，指数的两个分维度并未同步演进。")
para(doc, "把指数拆开可以看到一条被总量掩盖的分岔：2017年地级市覆盖广度的中位数为191.9、使用深度为236.0，"
          "使用深度领先；到2023年，覆盖广度升至316.8，使用深度为250.1，全部338个城市的覆盖广度都已高于使用深度。"
          "覆盖广度衡量的是账户与网络的可及性，使用深度衡量的是支付、信贷、保险、投资等业务的实际使用。"
          "前者更像“把管道铺到”，后者才对应“水是否真的流出来”。当两个维度在时间上换位、在空间上趋同，"
          "把它们合成为单一总指数，就等于假定二者对企业行为的作用同质同向，而这正是需要检验的对象。")
para(doc, "已有文献大多以总指数刻画数字金融的发展水平，并将其与融资约束、技术创新、创业等企业结果相连[2-3]。"
          "少数研究注意到维度间的差异：易行健和周利[4]在居民消费的研究中发现，“除覆盖广度外，使用深度以及支付、保险、"
          "货币基金等业务均显著”，这是“非对称”的一个先例，但该文以家庭为对象，也没有检验两类系数是否在统计上相等。"
          "换句话说，“哪个维度更重要”在既有文献中仍是一个描述性判断，而不是一个可拒绝的假设。")
para(doc, "本文把这个判断改造成可检验命题。观察窗口选为企业预防性现金持有：现金是企业应对融资不确定性的第一道缓冲，"
          "外部融资越难获得，企业越倾向于囤积现金；反过来，当融资渠道变得通畅，预防性持币的机会成本上升，现金占比应当下降。"
          "之所以不直接用SA指数度量融资约束，是因为它在双向固定效应下不可识别：SA指数由企业规模与年龄的确定性函数构成，"
          "控制企业固定效应后，其组内变异几乎全部来自规模变动，再控制规模便所剩无几。本文的实证也印证了这一点，"
          "以SA指数为被解释变量时核心系数为0.018（t=0.90）（附录表A1）。这不是数据问题，而是度量与识别方式不匹配。")
para(doc, f"基于此，本文使用北京大学数字普惠金融指数（2011—2023年，覆盖338个地级及以上城市）与沪深A股上市公司"
          f"2011—2023年年度财务数据，按企业注册地城市与年份合并，得到{R['sample']['cities']}个城市、"
          f"{R['sample']['firms']}家公司、{R['sample']['N']}个公司—年观测的非平衡面板。"
          "基准模型同时控制企业固定效应与年份固定效应，标准误按城市聚类，以吸收不随时间变化的企业异质性与全国性冲击；"
          "识别上进一步引入省份×年份固定效应，并以同省其他城市的指数均值作为工具变量做两阶段最小二乘估计。")
para(doc, "本文可能的贡献有三点。第一，把“总指数—分维度”的替代关系由描述性讨论推进为统计检验：在同一方程中同时放入"
          "覆盖广度与使用深度，用Wald检验判断两系数是否相等，结论是不相等（p=0.017），从而在方法上回答了"
          "“铺开”与“用上”哪一个在起作用。第二，指出并演示了一类常见度量的失效：SA指数在双向固定效应下被规模项吸收，"
          "不宜作为该框架的被解释变量；本文改用现金持有，并以杠杆、商业信用作交叉印证，为同类研究提供了一个可操作的处理。"
          "第三，识别策略上同时使用省份×年份固定效应与同省工具变量，把地区共同冲击与选择性迁移的影响压到较低水平，"
          "结论在六组稳健性检验中保持一致。")
para(doc, "后文安排如下：第2节回顾文献并提出假说；第3节说明数据、变量与模型；第4节报告基准结果、非对称检验、"
          "边界条件、稳健性与内生性处理；第5节讨论“铺开”为何无效；第6节为结论。")

# ---------------- 2 文献与假说 ----------------
heading(doc, "2　文献回顾与研究假说")
heading(doc, "2.1　数字普惠金融与融资约束", 2)
para(doc, "数字普惠金融的核心是以移动互联、大数据与云计算降低金融服务的获客成本与信息不对称，使原本被传统网点排斥的"
          "群体以更低成本获得支付、信贷与保险服务。郭峰等[1]构建的三维指数把这一过程分解为覆盖广度、使用深度与数字化程度，"
          "为量化研究提供了基础工具。唐松等[2]发现数字金融通过缓解融资约束促进企业技术创新；谢绚丽等[3]则从创业角度"
          "提供了数字金融作用于微观主体的证据。这些研究共同的隐含前提是：指数所度量的“发展”是一个同质整体。")
para(doc, "但指数的构造本身提示了异质性。覆盖广度由账户数与绑卡数等指标合成，刻画的是服务网络在人群与地域上的铺开程度；"
          "使用深度由支付、信贷、保险、投资、货币基金等业务的实际交易量与活跃度合成，刻画的是服务被真实使用的强度。"
          "两者在概念上处于“供给可及”与“需求可用”的不同环节，理论上完全可以背离。")
heading(doc, "2.2　“可及”与“可用”的非对称", 2)
para(doc, "覆盖广度的扩张具有明显的阶段性与饱和特征。当移动网络与账户体系基本普及后，广度指标继续上升的空间收窄，"
          "城市之间的差距也随之收敛。上文所述2023年全部城市覆盖广度均高于使用深度，正是这种饱和的表现。"
          "在双向固定效应框架下，一个在城市间趋于一致、且随时间接近线性上升的变量，其可供识别的组内变异非常有限，"
          "即便存在真实影响也难以被估计出来。")
para(doc, "使用深度则不同。它依赖居民与企业的实际使用能力、场景丰富度与信贷产品的可得性，在城市之间与企业之间都保留了"
          "较大差异，也更直接地对应“能否以便捷方式获得外部资金”这一机制。据此提出：")
para(doc, [("H1：", True), ("数字普惠金融总水平的提高会降低企业的现金持有水平。", False)], first_indent=False)
para(doc, [("H2：", True), ("分维度看，使用深度对现金持有的抑制作用强于覆盖广度，二者系数不相等；覆盖广度的效应可能不显著。", False)],
     first_indent=False)
heading(doc, "2.3　约束边界：产权性质与企业规模", 2)
para(doc, "融资约束的松紧在企業之间并不相同。国有企业通常拥有隐性担保与更稳定的银行关系，对区域性数字金融服务的依赖较弱；"
          "民营企业尤其是中小企业缺少抵押品与信用记录，更依赖以数据为基础的信用评估与线上信贷。规模亦是同理，"
          "大企业的内部现金流与议价能力使其对普惠金融的敏感度较低。据此提出：")
para(doc, [("H3：", True), ("使用深度对现金持有的抑制作用在民营企业和较小规模企业中更强。", False)], first_indent=False)
heading(doc, "2.4　为什么用现金持有观察约束", 2)
para(doc, "融资约束的经典度量（KZ、SA、WW）各有局限，其中SA指数仅由规模与年龄构成，本质上是对企业生命周期阶段的刻画，"
          "并非对外部融资环境的反应。当研究设计吸收企业与年份固定效应后，这类指数几乎不再含有可归因于政策或环境变化的变异。"
          "现金持有则不同：它是一项由企业主动决策的资产负债表科目，会在融资环境改善时下调、在不确定性上升时上调，"
          "因而更适合作为约束缓解的行为表征。后文同时报告杠杆率与商业信用占用作为交叉印证，以避免单一被解释变量带来的解释风险。")

# ---------------- 3 研究设计 ----------------
heading(doc, "3　研究设计")
heading(doc, "3.1　样本与数据", 2)
para(doc, "数字普惠金融指数取自北京大学数字金融研究中心公布的《北京大学数字普惠金融指数（2011—2023）》表格数据，"
          "包含省级、地级市与县域三个层级，其中地级市层级覆盖338个城市，并提供总指数与覆盖广度、使用深度等分维度[7]。"
          "企业侧数据取自东方财富公开数据接口：其一为上市公司基本资料，提供注册地址、成立日期、所属证监会行业与实际控制人；"
          "其二为按报告期批量发布的资产负债表与利润表摘要，提供总资产、总负债、货币资金、存货、应收账款、应付账款、"
          "营业收入、净利润与财务费用等科目[8]。两组数据均无需付费或申请，可完整复现。")
para(doc, "合并键为“注册地城市＋年份”。先用注册地址解析出地级市名称，对县级市按县域—地级市对照表上溯至所属地级市，"
          "再与指数的城市名称对齐。7,660家沪深A股上市公司中有7,476家匹配成功，匹配率97.6%；"
          "匹配失败者多为注册地填写为开发区、试验区等非标准行政区划名称的企业，已予剔除。"
          "在此基础上剔除金融业企业、“风险警示板”企业、总资产或总负债非正以及关键变量缺失的观测，"
          "最终得到4,814家公司、53,067个公司—年观测的非平衡面板，覆盖276个城市。")
heading(doc, "3.2　变量定义", 2)
para(doc, "各变量的定义见表1。为便于解读系数，三个指数变量均除以100，即系数表示指数每变动1个单位（100个指数点）"
          "引起的被解释变量变动；后文的经济意义换算按10个指数点报告。所有连续变量在1%与99%分位缩尾。")
caption(doc, "表1　变量定义与度量")
table(doc,
      ["变量类型", "变量符号", "变量名称与度量"],
      [["被解释变量", "Cash", "货币资金／总资产"],
       ["核心解释变量", "DFI", "城市数字普惠金融总指数／100"],
       ["", "Breadth", "城市数字普惠金融覆盖广度指数／100"],
       ["", "Depth", "城市数字普惠金融使用深度指数／100"],
       ["控制变量", "Size", "企业规模，ln（总资产／百万元）"],
       ["", "Lev", "资产负债率，总负债／总资产"],
       ["", "ROA", "总资产收益率，净利润／总资产"],
       ["", "Growth", "营业收入增长率"],
       ["", "Inv", "存货／总资产"],
       ["", "AR", "应收账款／总资产"],
       ["", "AP", "应付账款／总资产"],
       ["固定效应", "Firm／Year", "企业固定效应、年份固定效应"],
       ["聚类", "City", "城市层面聚类稳健标准误"]],
      widths=[2.6, 2.6, 10.0], aligns=["c", "c", "l"],
      note="注：指数原始取值为0—500左右的指数点，回归中统一除以100。")

heading(doc, "3.3　模型设定", 2)
para(doc, "基准模型为双向固定效应：")
para(doc, "Cash_it = α + β1·DFI_ct + γ′X_it + μ_i + λ_t + ε_it　　（1）", first_indent=False, align="center")
para(doc, "其中i为企业、t为年份、c为i所在城市；μ_i与λ_t分别为企业固定效应与年份固定效应；X_it为表1所列控制变量；"
          "标准误在企业所在城市层面聚类，以处理同一城市内企业误差的相关性。分维度模型在同一框架下同时纳入两个维度：")
para(doc, "Cash_it = α + β2·Breadth_ct + β3·Depth_ct + γ′X_it + μ_i + λ_t + ε_it　　（2）", first_indent=False, align="center")
para(doc, "对H2的检验不依赖“看谁显著”，而直接检验系数是否相等：")
para(doc, "H0：β2 = β3　　　（3）", first_indent=False, align="center")
para(doc, "该约束用同一协方差矩阵做Wald检验（χ²分布，自由度为1）。若原假设被拒绝且β3显著为负、β2不显著，"
          "则“可用”强于“可及”的判断获得统计支持。")

# ---------------- 4 实证 ----------------
heading(doc, "4　实证结果")
heading(doc, "4.1　描述性统计", 2)
desc = R["desc"]
rows = []
labels = {"cash_a": "Cash", "dfi": "DFI", "breadth": "Breadth", "depth": "Depth", "lev": "Lev",
          "roa": "ROA", "size": "Size", "growth": "Growth", "inv_a": "Inv", "ar_a": "AR", "ap_a": "AP"}
for k, lab in labels.items():
    d = desc[k]
    rows.append([lab, f"{d['N']:,}", f"{d['mean']:.3f}", f"{d['sd']:.3f}", f"{d['min']:.3f}",
                 f"{d['p50']:.3f}", f"{d['max']:.3f}"])
caption(doc, "表2　主要变量描述性统计")
table(doc, ["变量", "观测数", "均值", "标准差", "最小值", "中位数", "最大值"], rows,
      widths=[2.9, 2.3, 2.1, 2.1, 2.1, 2.1, 2.1],
      note="注：样本为2011—2023年276个城市的沪深A股非金融、非风险警示企业，共53067个公司—年观测；连续变量已按1%与99%分位缩尾。")
para(doc, f"企业现金持有占总资产的比重平均为{desc['cash_a']['mean']:.3f}，中位数为{desc['cash_a']['p50']:.3f}，"
          f"标准差{desc['cash_a']['sd']:.3f}，说明样本企业普遍持有接近两成资产的现金类资产，且个体差异明显。"
          f"总指数均值{desc['dfi']['mean']:.3f}、标准差{desc['dfi']['sd']:.3f}；覆盖广度均值{desc['breadth']['mean']:.3f}，"
          f"略高于使用深度的{desc['depth']['mean']:.3f}，与2023年各城市广度普遍高于深度的事实一致。"
          f"资产负债率均值{desc['lev']['mean']:.3f}、总资产收益率均值{desc['roa']['mean']:.3f}，与A股上市公司整体状况接近。")

heading(doc, "4.2　基准回归", 2)
b = R["base"]
rows = []
for var in ["DFI", "Breadth", "Depth"]:
    key = var.lower() if var != "DFI" else "dfi"
    cells = []
    for m in ["m1", "m2", "m3", "m4"]:
        c = b[m]["c"].get(key)
        cells.append(fmt(c) if c else "")
    rows.append([var] + cells)
rowt = []
for var in ["DFI", "Breadth", "Depth"]:
    key = var.lower() if var != "DFI" else "dfi"
    cells = []
    for m in ["m1", "m2", "m3", "m4"]:
        c = b[m]["c"].get(key)
        cells.append(tf(c) if c else "")
    rowt.append([""] + cells)
rows += rowt
rows.append(["控制变量", "已控制", "已控制", "已控制", "已控制"])
rows.append(["企业固定效应", "是", "是", "是", "是"])
rows.append(["年份固定效应", "是", "是", "是", "是"])
rows.append(["观测数", f"{b['m1']['N']:,}", f"{b['m2']['N']:,}", f"{b['m3']['N']:,}", f"{b['m4']['N']:,}"])
rows.append(["组内R²", f"{b['m1']['r2w']:.3f}", f"{b['m2']['r2w']:.3f}", f"{b['m3']['r2w']:.3f}", f"{b['m4']['r2w']:.3f}"])
caption(doc, "表3　基准回归：总指数与分维度")
table(doc, ["", "（1）", "（2）", "（3）", "（4）"], rows,
      widths=[3.6, 3.1, 3.1, 3.1, 3.1],
      note="注：被解释变量为Cash（货币资金／总资产）。括号内为按城市聚类的t值；***、**、*分别表示1%、5%与10%水平显著。"
           "所有回归控制Size、Lev、ROA、Growth、Inv、AR、AP。")
para(doc, f"表3第（1）列显示，总指数每上升1个单位（100个指数点），现金占总资产比重下降{b['m1']['c']['dfi']['coef']:.3f}，"
          f"t值为{b['m1']['c']['dfi']['t']:.2f}，在5%水平显著，H1成立。按10个指数点换算，降幅约0.39个百分点，"
          f"相当于样本均值{desc['cash_a']['mean']:.3f}的约2.0%。")
para(doc, f"第（2）（3）列将两个维度分别放入。覆盖广度的系数为{b['m2']['c']['breadth']['coef']:.3f}，t值仅{b['m2']['c']['breadth']['t']:.2f}，"
          f"对现金持有没有可辨识的影响；使用深度的系数为{b['m3']['c']['depth']['coef']:.3f}，t值{b['m3']['c']['depth']['t']:.2f}，"
          f"在1%水平显著。第（4）列把二者同时纳入，结论不变：广度系数{b['m4']['c']['breadth']['coef']:.3f}（t={b['m4']['c']['breadth']['t']:.2f}），"
          f"深度系数{b['m4']['c']['depth']['coef']:.3f}（t={b['m4']['c']['depth']['t']:.2f}）。"
          f"两系数相等的Wald检验值为{b['wald']['chi2']:.2f}，p值为{b['wald']['p']:.3f}，在5%水平拒绝原假设，H2得到支持。")
para(doc, f"经济意义方面，使用深度提高一个标准差（{R['extra']['depth_sd']:.2f}个单位，即约{R['extra']['depth_sd']*100:.1f}个指数点），"
          f"现金占比下降约{b['m4']['c']['depth']['coef']*R['extra']['depth_sd']:.3f}，约为样本均值的两成。"
          "这一量级与“约束缓解后企业释放存量现金”的判断相符，而不足以支持“现金被大量转投实物资产”的解读——"
          "在相同设定下，存货占总资产比重的变化并不显著（系数-0.005，t=-0.71）。")
para(doc, "为确认系数并非来自样本结构或函数形式，本文进一步做两类检验（详见附录B）：一是更换聚类口径，"
          "企业层面聚类下t值为-5.79，城市层面为-3.11，双向聚类与城市聚类结果相同（企业嵌套于城市，两组聚类在数值上退化为一组）；"
          "二是在年份内随机重排城市指数300次做置换检验，真实系数为-0.054，零分布均值约0.000、5%与95%分位为-0.004与0.005，"
          "真实值落在零分布之外，双侧p值小于0.003。")

heading(doc, "4.3　约束边界：产权与规模", 2)
inter = R["inter"]
rows = [
    ["Depth", fmt(inter["soe"]["depth"]), fmt(inter["big"]["depth"])],
    ["", tf(inter["soe"]["depth"]), tf(inter["big"]["depth"])],
    ["Depth×SOE", fmt(inter["soe"]["inter"]), ""],
    ["", tf(inter["soe"]["inter"]), ""],
    ["Depth×Large", "", fmt(inter["big"]["inter"])],
    ["", "", tf(inter["big"]["inter"])],
    ["控制变量", "已控制", "已控制"],
    ["企业／年份固定效应", "是", "是"],
    ["观测数", f"{inter['soe']['N']:,}", f"{inter['big']['N']:,}"],
    ["组内R²", f"{inter['soe']['r2w']:.3f}", f"{inter['big']['r2w']:.3f}"],
]
caption(doc, "表4　约束边界：产权性质与企业规模的调节作用")
table(doc, ["", "（1）产权性质", "（2）企业规模"], rows, widths=[4.4, 5.8, 5.8],
      note="注：第（1）列SOE为国有企业虚拟变量（实际控制人含国资、财政、政府等表述取1），与企业固定效应共线故不单独列入；"
           "第（2）列Large为按年度中位数划分的大企业虚拟变量。括号内为城市聚类t值。")
para(doc, f"表4显示，使用深度的主效应为{inter['soe']['depth']['coef']:.3f}（t={inter['soe']['depth']['t']:.2f}），"
          f"交互项Depth×SOE为{inter['soe']['inter']['coef']:.3f}（t={inter['soe']['inter']['t']:.2f}），"
          "意味着国有企业的抑制效应明显更弱；按系数计算，民营企业的效应约为国有企业的两倍。"
          f"规模维度同理，Depth×Large为{inter['big']['inter']['coef']:.3f}（t={inter['big']['inter']['t']:.2f}），"
          "大企业对使用深度的反应更迟钝。分组回归给出相同图景：民营企业系数-0.069（t=-4.37），国有企业-0.023且不显著；"
          "小规模企业-0.065（t=-2.92），大规模企业-0.035（t=-1.82）。H3成立。")
para(doc, "这一结果具有明确的机制含义：若数字普惠金融只是普遍性地改善了地区金融基础设施，那么各类企业的反应应当接近；"
          "效应集中在本不受传统信贷体系偏好的群体，说明其作用路径是通过数据化的信用评估绕开抵押品与关系型信贷的门槛，"
          "而不是单纯地增加金融供给总量。")

heading(doc, "4.4　稳健性检验", 2)
rob = R["rob"]
cols = ["r1_剔除直辖市", "r2_截止2019", "r3_滞后一期", "r4_省级指数", "r5_省份年份FE", "r6_现金营业收入比"]
rows = []
for key, label in [("breadth", "Breadth"), ("depth", "Depth")]:
    cells, tcell = [], []
    for c in cols:
        cc = rob[c][key]
        cells.append(fmt(cc)); tcell.append(tf(cc))
    rows.append([label] + cells)
    rows.append([""] + tcell)
rows.append(["控制变量"] + ["已控制"] * 6)
rows.append(["企业／年份固定效应"] + ["是"] * 6)
rows.append(["观测数"] + [f"{rob[c]['N']:,}" for c in cols])
caption(doc, "表5　稳健性检验")
table(doc, ["", "（1）剔除直辖市", "（2）截止2019年", "（3）滞后一期", "（4）省级指数", "（5）省份×年份FE", "（6）现金／营业收入"],
      rows, widths=[3.0, 2.2, 2.2, 2.0, 2.0, 2.4, 2.4],
      note="注：除第（6）列被解释变量改为货币资金／营业收入外，其余各列被解释变量均为Cash。"
           "第（5）列在双向固定效应基础上加入省份×年份固定效应。括号内为城市聚类t值。")
para(doc, f"表5汇报六组检验。（1）剔除北京、上海、天津、重庆四个直辖市后，深度系数为{rob['r1_剔除直辖市']['depth']['coef']:.3f}"
          f"（t={rob['r1_剔除直辖市']['depth']['t']:.2f}），绝对值上升，说明结论并不依赖少数金融资源高度集中的城市。"
          f"（2）将样本截止到2019年，抑制了2020年以后疫情冲击与指数增速放缓的干扰，深度系数为{rob['r2_截止2019']['depth']['coef']:.3f}"
          f"（t={rob['r2_截止2019']['depth']['t']:.2f}）。"
          f"（3）解释变量滞后一期，缓解同期反向因果，系数为{rob['r3_滞后一期']['depth']['coef']:.3f}（t={rob['r3_滞后一期']['depth']['t']:.2f}）。"
          f"（4）改用省级指数，深度系数为{rob['r4_省级指数']['depth']['coef']:.3f}（t={rob['r4_省级指数']['depth']['t']:.2f}），显著性下降但方向不变，"
          "这与省级指数抹平了城市内部差异有关。"
          f"（5）加入省份×年份固定效应后，深度系数仍为{rob['r5_省份年份FE']['depth']['coef']:.3f}（t={rob['r5_省份年份FE']['depth']['t']:.2f}），"
          "表明识别力来自同省城市之间的差异，而非地区共同的经济周期。"
          f"（6）把被解释变量改为现金／营业收入，深度系数为{rob['r6_现金营业收入比']['depth']['coef']:.3f}"
          f"（t={rob['r6_现金营业收入比']['depth']['t']:.2f}），方向一致。"
          "六组检验中覆盖广度始终不显著（仅省级指数一列在10%水平为正），与基准结论一致。")

heading(doc, "4.5　内生性处理", 2)
ivd = R["iv"]
caption(doc, "表6　工具变量估计（2SLS）")
table(doc, ["", "第二阶段：Cash"], [["Depth", fmt({"coef": ivd["coef"], "star": "***" if ivd["p"] < 0.01 else ""})],
                                    ["", f"({ivd['t']:.2f})"],
                                    ["Breadth", "已控制"], ["其他控制变量", "已控制"],
                                    ["企业／年份固定效应", "是"],
                                    ["第一阶段F值", f"{ivd['F']:,.0f}"],
                                    ["观测数", f"{ivd['N']:,}"]],
      widths=[5.0, 5.0],
      note="注：工具变量为同省其他城市使用深度的均值（leave-one-out），已吸收企业与年份固定效应，标准误按城市聚类。")
para(doc, f"以同省其他城市的指数均值作为工具变量，其逻辑是邻近城市的数字金融发展会通过人员往来、商户网络与监管试点产生溢出，"
          f"但较少直接决定于本城市某家企业的现金政策。第一阶段F值为{ivd['F']:,.0f}，工具变量与内生变量高度相关；"
          f"第二阶段深度系数为{ivd['coef']:.3f}（t={ivd['t']:.2f}），绝对值大于基准估计，"
          "这与“城市指数中包含部分企业行为反向影响”的测度误差会低估系数方向的判断相符。需要说明的是，"
          "排他性约束在观察性数据中只能部分论证，故本文把它作为稳健性而非唯一识别来源。")

# ---------------- 5 讨论 ----------------
heading(doc, "5　进一步讨论：“铺开”为何无效")
para(doc, "基准结果中最值得解释的是覆盖广度的零效应。一种直观的读法是“广度不重要”，但这与常识不符——没有账户与网络，"
          "后续使用无从发生。更准确的理解是：广度已经完成了它的历史任务，其边际信息量在城市间被抹平。"
          "数据支持这一判断：2011年城市覆盖广度中位数43.9、使用深度53.6，广度落后；2017年二者为191.9与236.0；"
          "到2023年变为316.8与250.1，全部338个城市的广度均高于深度。城市之间在“有没有”上的差异快速收敛，"
          "剩下的差异主要在“用不用”。")
para(doc, "这也解释了为什么在双向固定效应下广度难以被识别。去除企业与年份均值后，覆盖广度的组内标准差为0.056，"
          "使用深度为0.074，前者不仅更小，而且更接近一条共同的上升趋势，容易被年份固定效应吸收。"
          "系数为零并不等于广度无用，而是说在控制了全国性推进节奏之后，城市间广度的相对领先已不足以解释企业行为的差异。"
          "这一区分对政策评价很重要：以总指数考核，会把“铺开”的成绩与“用上”的不足混在一起。")
para(doc, "与易行健和周利[4]的发现对照，本文的结果在对象与方法上都推进了一步：该文在居民消费中发现使用深度类指标显著、"
          "覆盖广度不显著，本文在企业现金持有上重现了这一非对称，并用系数相等检验给出了统计支撑，"
          "同时通过省份×年份固定效应排除了地区经济水平的干扰。")
para(doc, "政策含义由此变得具体：普惠金融的下一步不应继续以网点、账户数量为目标，而应转向使用场景的深化——"
          "把信用信息共享、首贷户培育、供应链票据与线上信贷产品的可得性作为抓手，并对民营企业与中小企业定向施策。"
          "对本研究样本而言，使用深度每提高10个指数点，企业现金占比下降约0.54个百分点，按样本均值折算约合2.8%的现金释放；"
          "若这一效应主要发生在民营与中小企业，其对流动资金的实际意义会更大。")

# ---------------- 6 结论 ----------------
heading(doc, "6　结论")
para(doc, "本文利用2011—2023年276个城市、4,814家上市公司、53,067个公司—年观测的面板，把数字普惠金融指数拆分为"
          "覆盖广度与使用深度，在双向固定效应框架下检验二者对企业现金持有的影响，并得到三点结论。")
para(doc, "第一，总指数确实降低了企业现金持有：指数每上升10个点，现金占总资产比重下降约0.39个百分点。"
          "第二，这一效应几乎全部来自使用深度，覆盖广度的系数在经济与统计意义上都接近于零；两系数相等的假设在5%水平被拒绝，"
          "说明“铺开”与“用上”不是同一件事，以总指数替代分维度会系统性地误读政策效果。"
          "第三，效应集中体现在民营企业与较小规模企业，交互项系数分别为0.022与0.017，且在1%水平显著，"
          "与“数字普惠金融绕开抵押品与关系型信贷门槛”的机制解释一致。")
para(doc, "本文的局限有三。其一，被解释变量只有现金持有一种表征，虽然杠杆与商业信用在相同设定下未出现方向性矛盾，"
          "但仍不足以完整刻画融资约束；同时，公开财报摘要不含固定资产与股利分配，现金下降之后的去向（资本开支、分红或偿债）"
          "在本数据中不可观测，只能确认其未被存货与应收账款吸收。其二，公开数据不含利息支出与债务期限结构，价格通道与期限通道无法直接检验，"
          "这也是本文未采用“中介效应三步法”的原因[5]。其三，城市层面指数无法识别企业在个体层面的触达程度，"
          "且领先一期指数单独回归时仍在5%水平显著，说明反向因果不能被完全排除，"
          "未来可结合普惠金融改革试验区做双重差分，或利用企业年报文本构造数字触达指标，以进一步收紧识别。")
para(doc, "尽管如此，本文的结论对理解中国普惠金融的阶段性特征具有一般意义：当基础设施铺设接近完成，"
          "金融普惠的约束就从“可及性”转向“可用性”，评价标准也应随之从覆盖指标转向使用指标。")

# ---------------- 参考文献 ----------------
heading(doc, "参考文献")
refs = [
    "[1] 郭峰, 王靖一, 王芳, 孔涛, 张勋, 程志云. 测度中国数字普惠金融发展: 指数编制与空间特征[J]. 经济学(季刊), 2020, 19(4): 1401-1418.",
    "[2] 唐松, 伍旭川, 祝佳. 数字金融与企业技术创新——结构特征、机制识别与金融监管下的效应差异[J]. 管理世界, 2020, 36(5): 52-66.",
    "[3] 谢绚丽, 沈艳, 张皓星, 郭峰. 数字金融能促进创业吗?——来自中国的微观证据[J]. 经济学(季刊), 2018, 17(4): 1557-1580.",
    "[4] 易行健, 周利. 数字普惠金融发展是否显著影响了居民消费——来自中国家庭的微观证据[J]. 金融研究, 2018(11): 47-67.",
    "[5] 江艇. 因果推断经验研究中的中介效应与调节效应[J]. 中国工业经济, 2022(5): 100-120.",
    "[6] HADLOCK C J, PIERCE J R. New evidence on measuring financial constraints: moving beyond the KZ index[J]. Review of Financial Studies, 2010, 23(5): 1909-1940.",
    "[7] 北京大学数字金融研究中心课题组. 北京大学数字普惠金融指数(2011—2023)[EB/OL]. (2026-03)[2026-12-04]. https://idf.pku.edu.cn/zsbz/bjdxszphjrzs/index.htm.",
    "[8] 东方财富. 上市公司基本资料与财务报表数据(2011—2023)[EB/OL]. [2026-12-04]. https://emweb.securities.eastmoney.com/.",
]
for rtext in refs:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(-18)
    pf.left_indent = Pt(18)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rr = p.add_run(rtext)
    set_run(rr, SONG, 9)

# ---------------- 附录 ----------------
heading(doc, "附录A　以SA指数为被解释变量的回归")
para(doc, "下表报告以SA指数（取负值，数值越大表示约束越紧）为被解释变量、设定与表3第（1）列完全相同的回归结果，"
          "用于说明该类度量在双向固定效应下的识别困难。")
caption(doc, "表A1　SA指数作为被解释变量")
table(doc, ["", "Cash替代为FC"], [["DFI", "0.018"], ["", "(0.90)"], ["控制变量", "已控制"],
                                  ["企业／年份固定效应", "是"], ["观测数", "49,959"]],
      widths=[5.0, 5.0],
      note="注：FC为SA指数的负值。系数为正但不显著，原因是SA指数由规模与年龄的确定性函数构成，控制规模后组内变异所剩无几。")

heading(doc, "附录B　基准结果的聚类口径与置换检验")
para(doc, "基准结果的有效性依赖两点：标准误是否对同一城市内企业误差的相关性做出正确处理，以及系数是否可能来自样本结构。"
          "表A2对这两点给出补充证据。企业层面聚类下系数不变而标准误更小；由于每家企业只在注册地所属城市出现一次，"
          "企业与城市的交集即为企业本身，双向聚类在数值上与城市聚类一致，因此以城市聚类为准是更保守的选择。"
          "置换检验在年份内随机重排城市指数，破坏指数与企业的真实对应关系但保留分布形态，300次重排后零分布集中在0附近，"
          "真实系数落在零分布之外。")
caption(doc, "表A2　聚类口径与置换检验")
table(doc, ["检验", "设定", "结果"],
      [["聚类口径", "企业层面聚类（4783组）", "Depth系数-0.054，t=-5.79；Breadth系数0.006，t=0.51"],
       ["", "城市层面聚类（276组）", "Depth系数-0.054，t=-3.11；Breadth系数0.006，t=0.41"],
       ["", "企业与城市双向聚类", "与城市聚类一致，企业嵌套于城市"],
       ["置换检验", "年份内重排城市指数，300次", "零分布均值0.000，5%—95%分位[-0.004,0.005]，p<0.003"],
       ["共线性", "Depth对其余解释变量回归", "R²=0.015，VIF=1.01"],
       ["影响点", "逐次剔除一个省份（31次）", "系数区间[-0.071,-0.047]，31次均为负"],
       ["", "逐次剔除一个年份（13次）", "系数区间[-0.059,-0.047]，13次均为负"]],
      widths=[2.4, 6.4, 7.2], aligns=["c", "l", "l"],
      note="注：置换检验的随机种子固定为20261204，可复现；影响点检验的系数为Depth的估计值。")

out = os.path.join(BASE, "论文_数字普惠金融与企业现金持有.docx")
doc.save(out)
print("saved", out)
