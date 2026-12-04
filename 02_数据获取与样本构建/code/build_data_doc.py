# -*- coding: utf-8 -*-
"""生成《数据来源与样本构建说明》。"""
import os

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文"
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
r = p.add_run("数据来源与样本构建说明")
set_run(r, HEI, 18, True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("——数字普惠金融指数与上市公司面板（2011—2023）")
set_run(r, HEI, 12, True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
r = p.add_run("配套论文《数字普惠金融的“可及”与“可用”》")
set_run(r, SONG, 9)

heading(doc, "一　两组数据及其匹配逻辑")
para(doc, "实证研究需要的不是一个“数据文件”，而是两组能够逐条对上号的数据：一组描述企业，一组描述企业所在城市的金融环境，"
          "二者以“城市＋年份”为键合并。本文使用的两组数据都满足三个条件：覆盖2011—2023年、可下载且无需付费、"
          "含有可与上市公司注册地对应的地理标识。")
para(doc, "第一组是北京大学数字普惠金融指数，提供城市—年份层面的总指数与分维度；第二组是上市公司基本资料与年度财务报表，"
          "提供企业—年份层面的注册地址与财务科目。前者有“城市”，后者有“企业的城市”，匹配键由此成立。"
          "需要强调的是，只有地理标识而不含财务报表，或只有财务报表而无地理标识，都无法构成可用样本，"
          "这也是本文没有采用纯宏观数据的原因。")
caption(doc, "表1　两组数据的来源与形态")
table(doc, ["", "第一组：数字普惠金融指数", "第二组：上市公司面板"],
      [["层级", "省／地级市／县域三层", "企业—年（公司代码＋年份）"],
       ["覆盖", "338个地级及以上城市，2011—2023年", "沪深A股，2011—2023年年报"],
       ["关键字段", "总指数、覆盖广度、使用深度、支付、信贷等", "注册地址、成立日期、行业、总资产、总负债、净利润等"],
       ["来源", "北京大学数字金融研究中心官网表格数据", "东方财富公开数据接口（F10基本资料＋报告期财报）"],
       ["获取方式", "网页直接下载xlsx，无需申请", "接口分页拉取，无需账号"],
       ["费用", "免费", "免费"],
       ["规模", "338×13≈4394条城市—年", "5251家公司×13年，约5.7万条公司—年"]],
      widths=[2.4, 6.8, 6.8], aligns=["c", "l", "l"],
      tnote="注：指数文件同时含省级、地级市、县域三张表，本文使用地级市表；企业侧按年度报告期逐期拉取。")

heading(doc, "二　第一组：北京大学数字普惠金融指数")
para(doc, "该指数由北京大学数字金融研究中心与蚂蚁集团研究院联合课题组编制，基于支付宝体系的海量交易数据，"
          "从覆盖广度、使用深度与数字化程度三个维度合成，2016年起逐期更新，目前已覆盖2011—2023年[1]。"
          "选择它作为核心解释变量有三个理由。")
para(doc, "其一，口径公开且连续。指数的指标构成、标准化方法与权重在编制说明中完整披露，13个年度使用同一套方法，"
          "跨年可比；其二，地理颗粒度足够细。地级市层级覆盖338个城市，允许在控制年份固定效应后仍保留城市之间的差异，"
          "这是双向固定效应识别的前提；其三，分维度可直接使用。覆盖广度与使用深度是官方发布的独立指数，"
          "不需要作者自行拆分，避免了“按指标重新合成”带来的主观性。")
para(doc, "指数的时间形态有一个值得注意的特征：两个分维度并非同向扩张，而是在2019年前后发生相对位次的反转。"
          "这一事实构成了本文研究问题的现实依据，也提示以总指数替代分维度会掩盖结构差异。")
caption(doc, "表2　指数的时间形态（地级市中位数）")
table(doc, ["年份", "总指数", "覆盖广度", "使用深度", "广度高于深度的城市占比"],
      [["2011", "46.9", "43.9", "53.6", "40.1%"],
       ["2013", "122.9", "108.0", "126.9", "22.0%"],
       ["2015", "167.0", "158.1", "140.1", "86.6%"],
       ["2017", "216.4", "191.9", "236.0", "1.8%"],
       ["2019", "238.6", "227.2", "234.3", "38.4%"],
       ["2021", "280.7", "286.2", "258.3", "93.8%"],
       ["2023", "295.4", "316.8", "250.1", "100.0%"]],
      widths=[2.4, 3.2, 3.4, 3.4, 4.6],
      tnote="注：数值为338个地级及以上城市的中位数，由指数文件“Prefecture_Level_Cities”表计算；占比指该年覆盖广度严格高于使用深度的城市比例。")
para(doc, "表2显示，2011年多数城市使用深度高于覆盖广度，2015年发生第一次换位，2019年再度交替，到2023年全部城市均为广度高于深度。"
          "这说明“铺开”在早期确实领先，随后被“用上”反超，最终又因接入饱和而重新领先。两个维度在时间上的这种交错，"
          "正是把它们分开估计的理由。")

heading(doc, "三　第二组：上市公司基本资料与财务报表")
para(doc, "企业侧数据来自东方财富公开数据接口，分两块拉取。第一块是基本资料（F10），一次分页请求即可覆盖全部两万余条证券记录，"
          "含注册地址、成立日期、上市日期、证监会行业分类与实际控制人，用于构造地理位置、企业年龄、行业与产权性质。"
          "第二块是按报告期批量发布的资产负债表与利润表摘要，按2011—2023年逐年请求，每年返回当期的全部上市公司记录。")
caption(doc, "表3　企业侧使用的字段")
table(doc, ["类别", "字段", "用途"],
      [["地理", "注册地址（REG_ADDRESS）、省份", "解析地级市，与指数合并"],
       ["企业特征", "成立日期、上市日期", "计算企业年龄"],
       ["行业与产权", "证监会行业分类、实际控制人", "剔除金融业、划分国有与非国有"],
       ["资产项", "货币资金、应收账款、存货、总资产", "被解释变量与控制变量"],
       ["负债项", "总负债、应付账款", "杠杆率、商业信用"],
       ["损益项", "营业收入、净利润、财务费用、营业收入同比", "ROA、成长性、融资成本交叉检验"]],
      widths=[2.6, 8.0, 5.4], aligns=["c", "l", "l"],
      tnote="注：字段名称为接口原始返回名，处理时统一重命名为英文变量名，映射关系见论文表1。")
para(doc, "与常见的商业数据库相比，该来源的优点是免费、可脚本复现、按报告期批量返回；代价是科目经过摘要化，"
          "不含利息支出、短期借款与长期借款的明细，也不含股权结构、机构持股与股利分配。这一取舍直接决定了本文"
          "无法构造KZ指数、也无法检验债务期限结构，只能以现金持有作为融资约束的行为表征（详见第七节）。")

heading(doc, "四　匹配：三步与97.6%的匹配率")
para(doc, "合并不是按公司名称做模糊匹配，而是先由注册地址解析出标准地级市名，再与指数的城市列对齐。三步如下。")
para(doc, "第一步，地址清洗。去掉“中华人民共和国”“中国”等前缀，对直辖市直接返回市名。第二步，地级市解析。"
          "优先取“省／自治区”之后、“市／地区／盟／自治州”结尾的行政区划名；若解析结果是县级市（如福清市、昆山市），"
          "用指数文件附带的县域—地级市对照表上溯至所属地级市（福清市→福州市，昆山市→苏州市）；"
          "若地址书写不规范（如“沈阳经济技术开发区”省略“市”字），则以城市名做最长前缀匹配。第三步，城市名与指数表对齐，"
          "对不上者剔除。7,660家沪深A股公司中7,476家匹配成功，匹配率97.6%。")
caption(doc, "表4　注册地解析与城市匹配示例")
table(doc, ["代码", "公司", "注册地址（截取）", "解析地级市"],
      [["000651", "格力电器", "珠海横琴新区汇通三路108号", "珠海市"],
       ["300750", "宁德时代", "中国福建省宁德市蕉城区漳湾镇新港路2号", "宁德市"],
       ["600660", "福耀玻璃", "福建省福清市融侨经济技术开发区福耀工业村", "福州市"],
       ["002594", "比亚迪", "广东省深圳市大鹏新区葵涌街道延安路一号", "深圳市"],
       ["600703", "三安光电", "湖北省荆州市荆州开发区东方大道131号", "荆州市"]],
      widths=[2.0, 2.6, 8.4, 2.8],
      tnote="注：福清市为县级市，经县域对照表上溯至福州市；三安光电注册地在荆州而主要经营地在厦门，"
           "本文以注册地为准，这一口径差异在第七节说明。")
para(doc, "匹配失败的2.4%主要是注册地址写成“某某经济技术开发区”“某某综合实验区”而未给出行政区划名称的企业，"
          "另有少量注册地在境外或自由贸易试验区。为避免主观指派，这部分样本一律剔除，未做人工补配。")

heading(doc, "五　样本筛选与面板构成")
para(doc, "在匹配成功的基础上按四个条件筛选：剔除金融业（证监会门类为“金融业”）120家；剔除风险警示板（ST、*ST）194家；"
          "要求总资产与总负债为正、核心变量非缺失；要求当年城市指数可得。筛选过程与结果见表5。")
caption(doc, "表5　样本筛选过程")
table(doc, ["步骤", "公司数", "公司—年观测", "说明"],
      [["沪深A股上市公司", "7,660", "—", "剔除B股，仅保留上交所与深交所A股"],
       ["城市匹配成功", "7,476", "—", "匹配率97.6%"],
       ["2011—2023年有年报记录", "5,127", "57,081", "样本期前已退市或无年报者不计"],
       ["剔除金融业", "5,007", "55,530", "银行、保险、证券等，共120家"],
       ["剔除风险警示板", "4,814", "53,073", "ST、*ST，共194家"],
       ["剔除指数缺失与关键变量缺失", "4,814", "53,067", "最终估计样本"]],
      widths=[5.6, 2.6, 3.0, 6.0], aligns=["l", "c", "c", "l"],
      tnote="注：最终样本为非平衡面板，2011年2704个观测、2023年4807个观测，公司数随上市进程逐年增加。")
para(doc, "面板为非平衡结构：2011年2,704个观测，此后逐年上升，2023年4,807个观测，13年合计53,067个公司—年。"
          "非平衡的成因是新股陆续上市与个别年份数据缺失，回归中按实际可得观测估计，未做插补，也未强制平衡化，"
          "以避免引入生存偏差。")

heading(doc, "六　变量构造口径")
caption(doc, "表6　变量构造与处理")
table(doc, ["变量", "构造", "处理"],
      [["Cash", "货币资金／总资产", "1%与99%分位缩尾"],
       ["DFI", "城市总指数／100", "除以100便于系数解读"],
       ["Breadth", "城市覆盖广度／100", "同上"],
       ["Depth", "城市使用深度／100", "同上"],
       ["Size", "ln（总资产／百万元）", "缩尾"],
       ["Lev", "总负债／总资产", "缩尾"],
       ["ROA", "净利润／总资产", "缩尾"],
       ["Growth", "营业收入同比增速", "接口返回值除以100"],
       ["Inv／AR／AP", "存货、应收账款、应付账款各自除以总资产", "缩尾"],
       ["FC（附录）", "SA指数取负：0.737Size－0.043Size²＋0.040Age", "仅用于附录对比"]],
      widths=[3.0, 8.4, 4.6], aligns=["c", "l", "l"],
      tnote="注：SA指数按Hadlock和Pierce[6]的系数计算，Age以成立年份至观测年份的差值计。")

heading(doc, "七　与CSMAR方案的比较")
para(doc, "本文最初考虑使用CSMAR，最终改用公开接口，原因不是CSMAR不好，而是可复现性与可负担性的权衡。")
caption(doc, "表7　两种来源的对照")
table(doc, ["维度", "CSMAR/Wind", "本文所用公开接口"],
      [["获取门槛", "需机构账号，校内外访问受限", "网页与接口，无需账号"],
       ["字段完整度", "高，含利息支出、借款明细、股权结构", "中，财务报表为摘要口径"],
       ["颗粒度", "公司—年，含注册地与办公地", "公司—年，含注册地地址原文"],
       ["可复现性", "他人难以复算", "脚本可一键重跑"],
       ["主要代价", "无法在无账号环境下核验", "缺利息支出与债务期限，机制检验受限"]],
      widths=[3.0, 6.4, 6.6], aligns=["c", "l", "l"],
      tnote="注：若后续获得CSMAR权限，只需替换企业侧输入文件，合并键与代码逻辑不变。")

heading(doc, "八　局限与后续可补")
para(doc, "第一，注册地不等于经营地。三安光电注册于荆州、主要生产在厦门，此类企业会被归入注册地城市，"
          "造成解释变量与被解释变量在空间上的轻微错配。稳健性检验中剔除直辖市、改用省级指数均未改变结论，"
          "说明该误差不足以主导结果，但仍是需要披露的口径风险。")
para(doc, "第二，缺少利息支出与借款期限结构。这使“融资成本”与“短贷长投”两条机制无法直接检验，"
          "本文因此只用现金持有作被解释变量，并在附录报告SA指数的失效，而不做中介效应分解[5]。")
para(doc, "第三，城市指数刻画的是地区整体水平，无法反映单个企业是否真正接入。后续可结合普惠金融改革试验区构造"
          "双重差分，或用年报文本中的“数字”“线上”“供应链金融”等词频构造企业层面的触达指标，以收紧识别。")

heading(doc, "九　复现文件清单")
table(doc, ["文件", "内容"],
      [["data/dfi_raw.xlsx", "指数原始文件（官网下载，含省、市、县三表）"],
       ["data/dfi_city.csv", "整理后的城市—年指数（338个城市，13年）"],
       ["data/company_master.csv", "上市公司基本资料全量"],
       ["data/a_share_geo.csv", "沪深A股清单及解析后的地级市"],
       ["data/fin/bs_YYYY.csv、is_YYYY.csv", "2011—2023年逐年资产负债表与利润表"],
       ["data/panel_final.csv", "最终估计面板（53,067个公司—年，39个变量）"],
       ["twfe_core.py", "双向固定效应估计核心（多向去均值、城市聚类、2SLS）"],
       ["run_regressions.py", "全部表格的估计脚本，输出results.json"],
       ["results.json", "论文表格所用全部系数、标准误与检验值"]],
      widths=[7.4, 8.2], aligns=["l", "l"],
      tnote="注：按上表顺序执行run_regressions.py即可复现论文表3至表6与附录表A1的全部数值。")

heading(doc, "参考文献")
refs = [
    "[1] 郭峰, 王靖一, 王芳, 孔涛, 张勋, 程志云. 测度中国数字普惠金融发展: 指数编制与空间特征[J]. 经济学(季刊), 2020, 19(4): 1401-1418.",
    "[2] 北京大学数字金融研究中心课题组. 北京大学数字普惠金融指数(2011—2023)[EB/OL]. (2026-03)[2026-12-04]. https://idf.pku.edu.cn/zsbz/bjdxszphjrzs/index.htm.",
    "[3] 东方财富. 上市公司基本资料与财务报表数据(2011—2023)[EB/OL]. [2026-12-04]. https://emweb.securities.eastmoney.com/.",
    "[4] HADLOCK C J, PIERCE J R. New evidence on measuring financial constraints: moving beyond the KZ index[J]. Review of Financial Studies, 2010, 23(5): 1909-1940.",
    "[5] 江艇. 因果推断经验研究中的中介效应与调节效应[J]. 中国工业经济, 2022(5): 100-120.",
]
for t in refs:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.first_line_indent = Pt(-18)
    pf.left_indent = Pt(18)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(t)
    set_run(r, SONG, 9)

out = os.path.join(BASE, "数据来源与样本构建说明.docx")
doc.save(out)
print("saved", out)
