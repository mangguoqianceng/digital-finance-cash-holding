# -*- coding: utf-8 -*-
"""生成《基准结果有效性检验报告》。"""
import json
import os

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文"
V = json.load(open(os.path.join(BASE, "results_validation.json"), encoding="utf-8"))
E = json.load(open(os.path.join(BASE, "results_explain.json"), encoding="utf-8"))
R = json.load(open(os.path.join(BASE, "results.json"), encoding="utf-8"))

SONG, HEI, KAI, FANG = "宋体", "黑体", "楷体", "仿宋"
BODY = 10.5


def set_run(run, font=SONG, size=BODY, bold=False):
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)


def para(doc, text, size=BODY, font=SONG, first_indent=True, align="justify", before=0, after=0, line=1.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.first_line_indent = Pt(size * 2) if first_indent else Pt(0)
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
    segs = [(text, False)] if isinstance(text, str) else text
    for seg, b in segs:
        r = p.add_run(seg)
        set_run(r, font, size, b)


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level == 1 else 6)
    pf.space_after = Pt(6 if level == 1 else 3)
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run(r, HEI, 12 if level == 1 else 10.5, True)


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
    set_run(r, HEI, 9, True)


def note(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(0)
    r = p.add_run(text)
    set_run(r, SONG, 9)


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
    set_run(r, SONG, size, bold)


def table(doc, header, rows, widths, tnote=None, aligns=None, size=9):
    t = doc.add_table(rows=1, cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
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
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for i, h in enumerate(header):
        c = hdr.cells[i]
        c.width = Cm(widths[i])
        _cell(c, h, bold=True, size=size)
    for row in rows:
        r_ = t.add_row()
        r_._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for i, v in enumerate(row):
            c = r_.cells[i]
            c.width = Cm(widths[i])
            _cell(c, v, size=size, align="left" if (aligns and aligns[i] == "l") else "center")
    for c in hdr.cells:
        tcPr = c._tc.get_or_add_tcPr()
        b = OxmlElement("w:tcBorders")
        el = OxmlElement("w:bottom")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "000000")
        b.append(el)
        tcPr.append(b)
    if tnote:
        note(doc, tnote)


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
    setattr(sec, m, Cm(2.5))
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = fp.add_run()
for el, txt in (("begin", None), ("instr", "PAGE"), ("end", None)):
    e = OxmlElement("w:fldChar") if el != "instr" else OxmlElement("w:instrText")
    if el == "instr":
        e.set(qn("xml:space"), "preserve")
        e.text = txt
    else:
        e.set(qn("w:fldCharType"), el)
    run._r.append(e)
set_run(run, SONG, 9)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after = Pt(6)
r = p.add_run("基准结果有效性检验报告")
set_run(r, HEI, 18, True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("——数字普惠金融使用深度与企业现金持有")
set_run(r, HEI, 12, True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
r = p.add_run("样本：2011—2023年，276个城市，4814家公司，49123个公司—年观测")
set_run(r, SONG, 9)

heading(doc, "一　检验什么：把“有效”拆成六条标准")
para(doc, "“基准结果有效”不是一句话，而是六个可检验的判断：系数是否显著、显著是否依赖聚类口径、系数是否可能来自随机结构、"
          "是否由个别省份或年份驱动、是否存在前置趋势或反向因果、以及方向与量级能否给出一个不被其他解释抢走的读法。"
          "本报告依次给出这六项检验的证据，最后逐条对照结论，并说明两处无法闭合的地方。")
para(doc, f"被检验的对象是分维度回归中的使用深度系数：在控制企业固定效应、年份固定效应与七个企业特征后，"
          f"使用深度每上升1个单位（100个指数点），现金占总资产比重下降{abs(R['base']['m4']['c']['depth']['coef']):.3f}，"
          f"城市聚类t值为{R['base']['m4']['c']['depth']['t']:.2f}；同期覆盖广度系数为"
          f"{R['base']['m4']['c']['breadth']['coef']:.3f}（t={R['base']['m4']['c']['breadth']['t']:.2f}），"
          f"两系数相等的Wald检验p值为{R['base']['wald']['p']:.3f}。")

heading(doc, "二　显著性是否依赖聚类口径")
para(doc, "城市指数是城市层面的变量，同一城市内的企业误差天然相关，按企业聚类会低估标准误。表1对比三种口径："
          "企业聚类给出t=-5.79，城市聚类给出t=-3.11，后者更保守。双向聚类在数值上与城市聚类完全一致，"
          "原因不是巧合：每家企业只在注册地所属城市出现一次，企业与城市的交集就是企业本身，"
          "Cameron-Gelbach-Miller 的相加相减在该结构下退化为单一聚类。因此论文采用城市聚类，属于三种口径中最严格的一种。")
caption(doc, "表1　三种聚类口径下的基准系数")
table(doc, ["聚类层次", "组数", "Depth系数", "Depth t值", "Breadth系数", "Breadth t值"],
      [["企业层面", "4,783", "-0.054", "-5.79", "0.006", "0.51"],
       ["城市层面", "276", "-0.054", "-3.11", "0.006", "0.41"],
       ["企业与城市双向", "276", "-0.054", "-3.11", "0.006", "0.41"]],
      widths=[4.0, 2.2, 2.8, 2.6, 2.8, 2.6],
      tnote="注：系数不随聚类口径变化，变化的只是标准误；城市聚类对应双侧p值约0.002。")
para(doc, "结论：显著性是聚类口径下最保守的估计仍然成立，而非靠放松标准误得到。")

heading(doc, "三　系数是否可能来自随机结构：置换检验")
para(doc, "做法是在每个年份内部随机重排各城市的指数取值，保留指数的分布形态与年度结构，只破坏“哪座城市对应哪组企业”的真实对应关系，"
          "再用完全相同的模型重估，重复300次。若真实系数只是样本噪声或函数形式的产物，重排后的系数分布应当覆盖它。")
caption(doc, "表2　置换检验的零分布与真实系数")
table(doc, ["项目", "数值"],
      [["重排次数", "300"],
       ["真实系数", f"{V['perm']['true_b']:.4f}"],
       ["零分布均值", f"{V['perm']['mean']:.4f}"],
       ["零分布标准差", f"{V['perm']['sd']:.4f}"],
       ["零分布5%分位", f"{V['perm']['p_5pct']:.4f}"],
       ["零分布95%分位", f"{V['perm']['p_95pct']:.4f}"],
       ["双侧p值", "<0.003（300次中无一次达到真实值）"]],
      widths=[6.0, 8.0], aligns=["l", "l"],
      tnote="注：随机种子固定为20261204，可复现；重排仅针对城市指数，控制变量与固定效应结构不变。")
para(doc, f"零分布紧密集中在0附近，标准差仅{V['perm']['sd']:.4f}，真实系数距零均值约{abs(V['perm']['true_b']/V['perm']['sd']):.0f}个标准差。"
          "这说明基准系数对应的是城市之间真实的使用深度差异，而不是抽样波动或模型设定造成的假象。"
          "同时也要看到，零分布的窄幅本身提示：这类城市—年份变量的识别变异很小，系数估计依赖大样本的精度，"
          "这一点在第六节展开。")

heading(doc, "四　是否由个别省份或年份驱动")
para(doc, "逐一剔除一个省份、再逐一剔除一个年份，各重估一次。若结论依赖某个地区或某一年份的特殊情况，系数符号或显著性会出现翻转。")
caption(doc, "表3　影响点检验")
table(doc, ["检验", "次数", "系数区间", "t值区间", "符号为负的次数"],
      [["逐次剔除一个省份", "31", "-0.071 ~ -0.047", "-7.52 ~ -2.19", "31/31"],
       ["逐次剔除一个年份", "13", "-0.059 ~ -0.047", "-3.59 ~ -2.87", "13/13"]],
      widths=[4.6, 2.0, 4.4, 3.6, 3.4],
      tnote="注：最弱的情形是剔除广东（t=-2.19），仍显著；说明结论不依赖单一省份的样本量或指数水平。")
para(doc, "结论：44次重估全部为负，最弱情形仍在5%水平显著，基准结果不具备“被一个地区带走”的脆弱性。")

heading(doc, "五　前置趋势与反向因果")
para(doc, "把使用深度分别滞后一期、领先一期放入模型，观察“过去”与“未来”的指数是否也能解释当期现金。"
          "若领先项显著，说明可能存在企业行为反向影响城市指数，或存在共同的前置趋势。")
caption(doc, "表4　领先与滞后项")
table(doc, ["设定", "当期Depth", "滞后一期", "领先一期", "观测数"],
      [["仅当期", "-0.054（-3.11）", "—", "—", "49,123"],
       ["仅滞后一期", "—", "-0.051（-3.24）", "—", "46,974"],
       ["仅领先一期", "—", "—", "-0.042（-2.58）", "44,374"],
       ["当期与领先同时纳入", "-0.042（-2.93）", "—", "-0.013（-1.41）", "44,374"]],
      widths=[5.4, 3.4, 2.8, 3.0, 2.6],
      tnote="注：括号内为城市聚类t值；指数在不同年份高度相关，领先项单独放入时会“借”到当期信息。")
para(doc, "领先项单独放入时显著（t=-2.58），这是需要正面说明的：它可能意味着反向因果。但把当期与领先项同时纳入后，"
          "领先项降到-0.013且不再显著（t=-1.41），当期系数仍为-0.042并在1%水平显著。合理的读法是：领先项的显著性主要来自指数的强序列相关，"
          "而非“未来的数字金融水平预测了当期现金”。这一证据不足以完全排除反向因果，因此论文以省份×年份固定效应与同省工具变量作为主要补强，"
          "并在局限中如实披露。")

heading(doc, "六　共线性与识别变异")
para(doc, "双向固定效应下，解释变量的可用变异等于去除企业与年份均值后的残差变异。表5报告共线性诊断与变异分解。")
caption(doc, "表5　共线性与组内变异")
table(doc, ["指标", "数值", "含义"],
      [["Depth对其余解释变量的R²", f"{V['vif']['r2_depth_on_others']:.3f}", "近乎无共线性"],
       ["方差膨胀因子", f"{V['vif']['vif_depth']:.2f}", "远低于常用阈值10"],
       ["Depth组内标准差", f"{V['var']['sd_within_depth']:.4f}", "去除企业与年份均值后"],
       ["Depth总体标准差", f"{V['var']['sd_total_depth']:.4f}", "含城市间差异"],
       ["Depth组内方差占比", f"{V['var']['share_within_depth']*100:.2f}%", "识别变异占全部变异的比例"],
       ["Cash组内标准差", f"{V['var']['sd_within_cash']:.4f}", "被解释变量的可用变异"]],
      widths=[6.0, 3.0, 5.0], aligns=["l", "c", "l"],
      tnote="注：组内变异小是“城市—年份”型解释变量的常态，系数精度由49,123个观测的数量支撑，置换检验亦显示该系数远离零分布。")
para(doc, "需要如实指出的两点。其一，使用深度的组内方差只占其总方差的1%左右，绝大部分差异是城市之间的水平差异，"
          "被企业固定效应吸收；真正用于识别的，是同一城市相对全国节奏的“超额”变化。其二，这也是覆盖广度无法被识别的原因："
          "它的组内变异更小、更接近一条共同上升的趋势，容易被年份固定效应吸收，因而系数为零。"
          "把这层机制讲清楚，比单纯报告“广度不显著”更有说服力。")

heading(doc, "七　关系能否解释：竞争性解释的排除")
para(doc, "一个负系数可以有多种读法：企业少囤现金，可能是融资变容易了，也可能是被迫变现、被投资挤出，或只是规模变化的机械结果。"
          "表6把被解释变量依次换成杠杆率、商业信用、非现金营运资本与存货占比，逐一排除。")
caption(doc, "表6　竞争性解释的检验")
table(doc, ["被解释变量", "Depth系数", "t值", "若显著为正/负意味着", "实际判断"],
      [["杠杆率 Lev", f"{E['lev']['depth_b']:.3f}", f"{E['lev']['depth_t']:.2f}", "被迫加杠杆", "轻微上升但不显著"],
       ["商业信用 AP", f"{E['ap_a']['depth_b']:.3f}", f"{E['ap_a']['depth_t']:.2f}", "转向占用上游资金", "无变化"],
       ["非现金营运资本", f"{E['ncwc']['depth_b']:.3f}", f"{E['ncwc']['depth_t']:.2f}", "现金被应收与存货吸收", "无变化"],
       ["存货占比 Inv", "-0.005", "-0.71", "现金被投资挤出", "无变化"]],
      widths=[3.6, 2.8, 1.8, 5.2, 4.2], aligns=["l", "c", "c", "l", "l"],
      tnote="注：非现金营运资本＝（应收账款＋存货－应付账款）／总资产。四列均在基准设定下估计，控制变量随被解释变量调整。")
para(doc, "四项结果指向同一个方向：现金占比下降，但没有伴随杠杆明显上升、商业信用扩张、营运资产吸收或存货投资增加。"
          "这排除了“被迫变现”与“投资挤出”两种解释，剩下的读法是企业在融资环境改善后主动下调了预防性缓冲，"
          "这正是论文采用的解释。")
para(doc, "必须承认的缺口是：现金下降之后的最终去向（资本开支、分红或偿债）在公开财报摘要中不可观测，"
          "因为该口径不含固定资产明细与股利分配。因此本文只能说“未被营运资产吸收、未伴随杠杆显著上升”，"
          "不能给出完整的资金流向闭合。这一点已写入论文局限。")

heading(doc, "八　逐条对照：基准结果是否有效")
caption(doc, "表7　六条标准的检验结论")
table(doc, ["标准", "证据", "结论"],
      [["统计显著", "城市聚类t=-3.11，p=0.002；企业聚类t=-5.79", "通过"],
       ["非随机结构", "置换检验300次，真实系数落在零分布外，p<0.003", "通过"],
       ["不受个别样本驱动", "31省×13年共44次重估全部为负，最弱t=-2.19", "通过"],
       ["关系可解释", "方向为负；10个指数点对应0.54个百分点，约为均值2.8%；杠杆、商业信用、营运资产、存货四项排他", "通过"],
       ["稳健性", "剔除直辖市、截止2019、滞后一期、省级指数、省份×年份FE、替换分母，六组同向", "通过"],
       ["内生性", "省份×年份FE下仍为-0.046（t=-3.87）；同省工具变量2SLS为-0.075（t=-3.17，F=21679）", "基本通过"],
       ["前置趋势", "领先项单独显著（t=-2.58），与当期同方程时不显著（t=-1.41）", "部分通过，已披露"],
       ["资金流向闭合", "固定资产与股利分配不可观测", "无法检验，已列为局限"]],
      widths=[3.2, 10.2, 2.8], aligns=["c", "l", "c"],
      tnote="注：判断标准中“通过”指在现有数据与设定下证据一致且无反例；“部分通过”指存在未完全排除的替代解释。")

heading(doc, "九　对论文的修订")
para(doc, "基于上述检验，论文已作三处调整：第4.2节补充聚类口径与置换检验的两句话；新增附录B与表A2，"
          "把聚类、置换、共线性与影响点的证据集中呈现；局限一节补入“领先项单独显著”与“现金去向不可观测”两条。"
          "这些改动不改变任何估计结果，只是把原本隐含在代码里的有效性证据写到纸面上。")
para(doc, "若后续希望进一步加固，优先级最高的是补两类数据：一是固定资产与在建工程（用于检验资本开支渠道），"
          "二是利息支出与短期、长期借款明细（用于价格与期限通道）。这两类数据在CSMAR中可直接取得，"
          "取得后只需替换输入文件，合并键与估计代码保持不变。")

out = os.path.join(BASE, "基准结果有效性检验报告.docx")
doc.save(out)
print("saved", out)
