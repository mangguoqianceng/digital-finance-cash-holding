# -*- coding: utf-8 -*-
import re
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT_DIR = r"C:\Users\芒果千层沙冰\OneDrive\桌面\12.4ai论文"
OUT_PATH = os.path.join(OUT_DIR, "论文撰写方案_数字金融与企业融资约束.docx")

doc = Document()

# ---------- 页面 ----------
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5)
sec.bottom_margin = Cm(2.5)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.5)

# ---------- 样式 ----------
def set_east_asia(style_or_run_font_elem, cn_font):
    rPr = style_or_run_font_elem.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), cn_font)
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')

normal = doc.styles['Normal']
normal.font.size = Pt(10.5)
normal.font.name = 'Times New Roman'
set_east_asia(normal.element, '宋体')
pf = normal.paragraph_format
pf.line_spacing = 1.5
pf.space_before = Pt(0)
pf.space_after = Pt(0)
pf.first_line_indent = Pt(21)
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

def style_heading(name, size, before, after):
    st = doc.styles[name]
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor(0, 0, 0)
    st.font.name = 'Times New Roman'
    set_east_asia(st.element, '黑体')
    p = st.paragraph_format
    p.first_line_indent = Pt(0)
    p.space_before = Pt(before)
    p.space_after = Pt(after)
    p.line_spacing = 1.5
    p.keep_with_next = True

style_heading('Heading 1', 12, 12, 6)
style_heading('Heading 2', 10.5, 6, 3)

# 表格正文样式
tbl_style = doc.styles.add_style('TableText', 1)
tbl_style.base_style = normal
tbl_style.font.size = Pt(9)
tbl_style.font.name = 'Times New Roman'
set_east_asia(tbl_style.element, '宋体')
tp = tbl_style.paragraph_format
tp.first_line_indent = Pt(0)
tp.line_spacing = 1.0
tp.space_before = Pt(2)
tp.space_after = Pt(2)
tp.alignment = WD_ALIGN_PARAGRAPH.LEFT

SUB_PAT = re.compile(r'(_\{[^}]*\}|\^\{[^}]*\})')

def add_rich(par, text, size=None, bold=False):
    for seg in SUB_PAT.split(text):
        if not seg:
            continue
        run = par.add_run()
        if seg.startswith('_{') and seg.endswith('}'):
            run.text = seg[2:-1]
            run.font.subscript = True
        elif seg.startswith('^{') and seg.endswith('}'):
            run.text = seg[2:-1]
            run.font.superscript = True
        else:
            run.text = seg
        if size:
            run.font.size = Pt(size)
        run.font.bold = bold
    return par

def H1(text):
    p = doc.add_paragraph(style='Heading 1')
    add_rich(p, text)

def H2(text):
    p = doc.add_paragraph(style='Heading 2')
    add_rich(p, text)

def BODY(text):
    p = doc.add_paragraph()
    add_rich(p, text)
    return p

def CAPTION(text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    add_rich(p, text, size=9, bold=True)

def TABLE_NOTE(text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.0
    add_rich(p, text, size=9)

def FORMULA(text, number):
    p = doc.add_paragraph()
    pf2 = p.paragraph_format
    pf2.first_line_indent = Pt(0)
    pf2.space_before = Pt(4)
    pf2.space_after = Pt(4)
    pf2.line_spacing = 1.5
    pf2.tab_stops.add_tab_stop(Cm(8.0), WD_TAB_ALIGNMENT.CENTER)
    pf2.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run('\t')
    add_rich(p, text)
    p.add_run('\t')
    p.add_run('（%s）' % number)

# ---------- 表格 ----------
def _set_cell_border(cell, top=None, bottom=None):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for tag, sz in (('w:top', top), ('w:bottom', bottom)):
        if sz is None:
            continue
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '000000')

def _no_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders')
        tblPr.append(borders)
    for tag in ('w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'):
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn('w:val'), 'none')
        el.set(qn('w:sz'), '0')

def make_table(header, rows, widths, align=None):
    table = doc.add_table(rows=1, cols=len(header))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _no_table_borders(table)
    if align is None:
        align = ['left'] + ['center'] * (len(header) - 1)
    # 表头
    hdr = table.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    el = OxmlElement('w:tblHeader')
    trPr.append(el)
    for i, txt in enumerate(header):
        cell = hdr.cells[i]
        cell.width = Cm(widths[i])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.style = doc.styles['TableText']
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_rich(p, txt)
        _set_cell_border(cell, top=8, bottom=4)
    # 数据行
    for r in rows:
        row = table.add_row()
        trPr2 = row._tr.get_or_add_trPr()
        el2 = OxmlElement('w:cantSplit')
        trPr2.append(el2)
        for i, txt in enumerate(r):
            cell = row.cells[i]
            cell.width = Cm(widths[i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.style = doc.styles['TableText']
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align[i] == 'left' else WD_ALIGN_PARAGRAPH.CENTER
            add_rich(p, txt)
    # 末行底线
    for cell in table.rows[-1].cells:
        _set_cell_border(cell, bottom=8)
    return table

# ---------- 页码 ----------
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fp.paragraph_format.first_line_indent = Pt(0)
run = fp.add_run()
fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end')
run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
run.font.size = Pt(9)

# ============================= 正文 =============================
title = doc.add_paragraph(style='Title')
title.paragraph_format.first_line_indent = Pt(0)
title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_after = Pt(18)
title.paragraph_format.line_spacing = 1.5
r = title.add_run('数字金融与企业融资约束：论文撰写方案')
r.font.size = Pt(18)
r.font.bold = True
r.font.color.rgb = RGBColor(0, 0, 0)
set_east_asia(r._r, '黑体')

sub = doc.add_paragraph()
sub.paragraph_format.first_line_indent = Pt(0)
sub.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
sub.paragraph_format.space_after = Pt(18)
add_rich(sub, '以“覆盖广度—使用深度”非对称效应为核心的双向固定效应设计', size=12)

BODY('这份方案是按五条硬要求倒着推出来的：先确定一个既站得住、又能做出差异的命题，再倒推出数据、模型和表格，而不是先想题目再找数据。第1至第6节可以直接照着执行，第7节之后的四张表是版式示意，里面的系数是假定值，跑出真实结果后按位替换即可，表格骨架不用动。')
BODY('题目建议用：《数字金融“铺开”与“用上”：覆盖广度、使用深度与企业融资约束》，副标题可写“——基于2011—2023年A股上市公司的经验证据”。题目里带问句不好，所以把“能不能”落到“铺开”和“用上”这组对照上，读者一眼就知道你在分什么。')

H1('1　选题定位与核心命题')

H2('1.1　五条要求在本文的落点')
BODY('第一，两篇参考文献分别是郭峰等（2020）和唐松等（2020），都是真实可核验的权威中文文献，一篇管数据口径，一篇管机制与设定，分工不重复。第二，两张关键数据都在“城市—年”或“企业—年”层面，用“城市代码＋年份”或“股票代码＋年份”就能合并，其中北京大学数字普惠金融指数本身就是金融数据，与上市公司匹配后构成“金融供给—企业融资”的标准结构。第三，模型是标准的双向固定效应，另配分维度、调节和工具变量作为扩展，全部落在你指定的三类模型之内。第四，基准关系的方向在文献里已有稳定预期，且本文用标准化系数与经济含义表述，不靠“系数大”撑结论。第五，创新点不在选题上另起炉灶，而在同一份数据里把“指数由哪一部分驱动”这个问题拆开检验，属于“在别人基础上有效不同”的那种不同。')

H2('1.2　核心问题')
BODY('已有研究几乎都用人均或总量指数做一个变量，结论高度一致：数字金融发展缓解了企业融资约束。问题在于，这个指数并不是一件事，它由三块拼起来：覆盖广度（账户数、服务可及范围）、使用深度（支付、信贷、理财的实际使用量）、数字化程度（技术条件）。这三件事的经济含义完全不同——广度是“铺开”，深度是“用上”，数字化程度只是“有没有技术底座”。如果缓解作用主要来自使用深度，那么单纯把服务铺开并不产生效果，政策重心应当从“扩面”转向“提频”；如果主要来自覆盖广度，说明“最后一公里”的问题仍然是可及性。这个问题此前多被处理成“三个分指数分别进模型、看谁星号多”，没有做系数差异的正式检验，也没有把企业自身的数字触达能力放进去看。本文就补这两处。')

H2('1.3　三个假设')
BODY('H1：城市数字金融发展水平越高，当地上市公司的融资约束越轻。这条是基准，用来站住脚。')
BODY('H2：缓解效应主要来自使用深度而非覆盖广度，即“用上”比“铺开”更要紧。这条是核心创新，靠系数差异检验而非“谁显著”来证明。')
BODY('H3：效应在传统银行竞争较弱、企业数字触达较强的样本中更大。这条回答两个老问题：数字金融是替代银行还是补银行的位；供给充分但企业不用，效果会不会打折。')

H1('2　两篇关键参考文献及其用法')

BODY('文献一：郭峰、王靖一、王芳、孔涛、张勋、程志云．测度中国数字普惠金融发展：指数编制与空间特征[J]．经济学（季刊），2020，19(4)：1401-1418．该文用一家代表性数字金融机构的微观数据编制了省、市、县三级指数，明确给出三个维度的指标体系与可比性处理（功效函数标准化、层次分析法赋权）。用途有三个：数据说明段落必须引它，交代指数口径；分维度回归时必须引它，说明“覆盖广度”与“使用深度”各自包含哪些底层指标，否则你的拆分会显得随意；讨论指数局限时也引它，比如指数偏狭义数字金融、以蚂蚁体系数据为主，这一点主动承认反而加分。指数现已更新至2011—2023年，可在北京大学数字金融研究中心官网公开下载，正文写数据来源时把版本年份一并注明。')

BODY('文献二：唐松、伍旭川、祝佳．数字金融与企业技术创新——结构特征、机制识别与金融监管下的效应差异[J]．管理世界，2020，36(5)：52-66．这篇是“数字金融—微观企业”这支文献里被引最多的一篇，价值在于它把研究做成了三段式：先看总效应，再用融资约束做机制，最后用金融监管做调节。本文的模型设定、控制变量集、机制检验的写法都可以对标它的表3、表4。但要注意，它恰恰是“总指数不拆维度”的典型，所以你在引言里可以一句话定位：它回答“有没有”，本文回答“哪一部分有、对谁有”。这句话在答辩时最省事。')

BODY('建议再加一篇方法论文献，成本极低、抬分明显：江艇．因果推断经验研究中的中介效应与调节效应[J]．中国工业经济，2022(5)：100-120．机制部分不要做“三步法”中介，只检验核心解释变量对机制变量的影响，并在脚注里引这篇说明理由。现在审稿人和答辩老师对“逐步法”非常敏感，写上这句，专业感立刻不一样。')

H1('3　数据方案')

H2('3.1　两张必须匹配上的核心数据')
CAPTION('表1　核心数据清单与匹配方式')
make_table(
    ['数据', '层级与区间', '来源与获取', '匹配键与用途'],
    [
        ['北京大学数字普惠金融指数（总指数及覆盖广度、使用深度、数字化程度三个分指数）',
         '城市—年，2011—2023',
         '北京大学数字金融研究中心官网，公开下载',
         '企业注册地城市代码＋年份；核心解释变量'],
        ['CSMAR中国上市公司财务与治理数据库',
         '企业—年，2011—2023',
         'CSMAR，学校图书馆通常有镜像',
         '股票代码＋年份；被解释变量、机制变量、控制变量'],
        ['城市宏观经济数据',
         '城市—年，2011—2023',
         '《中国城市统计年鉴》、各省统计年鉴',
         '城市代码＋年份；城市层面控制变量'],
        ['银行分支机构金融许可证信息',
         '城市—年，2011—2023',
         '国家金融监督管理总局金融许可证信息查询平台',
         '机构所在地＋年份；构造银行业竞争度'],
        ['上市公司年报全文',
         '企业—年，2011—2023',
         '巨潮资讯网PDF原文',
         '股票代码＋年份；构造企业数字触达度'],
    ],
    widths=[4.6, 3.0, 4.4, 4.0],
    align=['left', 'center', 'left', 'left'],
)
TABLE_NOTE('注：前两项是必须匹配成功的核心数据，后三项是控制与扩展用数据。年报文本只服务H3的边界检验，缺了不影响主线，不要为它拖住进度。')

H2('3.2　匹配与清洗的四个关口')
BODY('第一，城市口径统一到地级市。直辖市按“市”整体处理，省直管县与县级市并入所属地级市，键一律用GB/T 2260行政区划代码，不要用城市中文名直接合并。“襄樊／襄阳”“日喀则／日喀则市”这类改名会让匹配悄无声息地掉一大截，而且掉得没有规律，事后很难查。')
BODY('第二，注册地与办公地要分清。以注册地为主，因为指数刻画的是当地金融供给环境；办公地做稳健性替换。两者不一致的样本通常在一成左右，正好可以单独拎出来做一个“跨地经营企业”的子样本检验，这类检验在期刊里很受欢迎，因为它在告诉你“我考虑过企业其实不完全受本地金融环境影响”。')
BODY('第三，时间窗建议基准取2013—2023，全样本2011—2023做稳健。原因是2011—2012年指数处在起步期，不少城市从个位数跳到几十，横截面差异被机械放大，早期年份的系数容易被“指数本身的构造特征”带偏。两版都报，正文说明为什么以2013起为基准，这一句话能挡掉一个常见质疑。')
BODY('第四，清洗顺序写进正文并报数：剔除金融业与房地产业、剔除ST与*ST、剔除IPO当年、剔除关键变量缺失、连续变量1%与99%缩尾。逐级报告“从N0到N1”的剩余观测数，审稿人看的就是这个透明度。')

H2('3.3　匹配率自查')
BODY('在数据说明的脚注写一句：初始样本X个企业—年观测，成功匹配城市指数Y个，匹配率Z%。匹配率低于85%时，按顺序查三件事：区划代码是否用了旧版、是否把“市辖区”与“市”混用、是否漏掉直辖市。这三条能解释九成的异常缺失。')

H1('4　变量定义')
CAPTION('表2　变量定义与计算口径')
make_table(
    ['类型', '符号', '定义与计算', '预期符号'],
    [
        ['被解释变量', 'SA', '融资约束。SA = −0.737×Size + 0.043×Size^{2} − 0.040×Age，Size为总资产的自然对数，Age为企业成立年限；数值越大表示约束越紧', '—'],
        ['核心解释变量', 'lnDFI', '城市数字普惠金融总指数取自然对数', '负'],
        ['分维度', 'lnCover / lnUsage / lnDigit', '覆盖广度、使用深度、数字化程度三个分指数分别取自然对数', '负（深度更强）'],
        ['机制变量', 'CostDebt', '债务融资成本 = 利息支出／平均有息负债', '负'],
        ['机制变量', 'LongDebt', '长期借款／总负债，衡量长期资金可得性', '正'],
        ['调节变量', 'BankComp', '城市银行业竞争度 = 1 − HHI，HHI由各银行当地分支机构份额的平方和计算', '正'],
        ['调节变量', 'DigReach', '企业数字触达 = 年报中“数字金融、互联网金融、移动支付、线上贷款、网络借贷、金融科技”等词频合计／年报总词数×100', '正'],
        ['控制变量', 'Size / Lev / ROA', '总资产对数、资产负债率、总资产收益率', '—'],
        ['控制变量', 'Growth / Cash', '营业收入增长率、现金及等价物／总资产', '—'],
        ['控制变量', 'Top1 / Board / SOE', '第一大股东持股比例、董事会规模对数、国有虚拟变量', '—'],
        ['控制变量', 'lnGDPpc / GDPgrowth', '城市人均GDP对数、GDP实际增长率', '—'],
        ['控制变量', 'FinDev / Ind2', '城市存贷款余额／GDP、第二产业增加值占比', '—'],
    ],
    widths=[2.4, 3.6, 8.4, 1.6],
    align=['center', 'left', 'left', 'center'],
)
TABLE_NOTE('注：SA指数的系数标定以2010年美元计价的总资产为基础，换用万元口径后绝对量级会变，因此正文只解释符号与相对变化，不解读绝对水平，这一点必须写清楚，否则容易被追问。')

BODY('控制变量不要贪多，关键是每一条都说得出“不控制会怎样”。杠杆必须控制：高杠杆企业本身融资约束更紧，而数字金融的信贷投放又与杠杆水平相关，不控制就会把“企业自己借得多”误读成“环境更宽松”。现金流必须控制：经营性现金流是内源融资的主要来源，它一变，SA就跟着变，与控制变量混在一起会稀释核心系数。城市层面的存贷款余额占比要控制，否则“数字金融”的系数里会混进“当地金融业整体发达”的成分，这是这类研究最常被指出的漏洞。')

H1('5　模型设定')
BODY('基准用双向固定效应，个体固定效应吸收不随时间变化的企业特征（行业属性、所有权性质、注册地不变的部分），年份固定效应用来吸收全国性的共同冲击（货币政策周期、监管收紧、疫情）。核心系数的识别来自“同一企业内部、同一年的跨城市差异”，这句话要写进正文，它是你回答“宏观变量怎么识别微观因果”的标准答案。')
FORMULA('SA_{it} = α_{0} + α_{1}lnDFI_{ct} + X_{it}′γ + Z_{ct}′δ + μ_{i} + λ_{t} + ε_{it}', '1')
BODY('式中i为企业，c为企业注册地城市，t为年份；μ为企业固定效应，λ为年份固定效应；标准误聚类到城市。')
BODY('分维度检验把总指数换成三个分指数，各自单独入模，不放在同一个模型里——三者高度相关，同时放入会互相吞掉系数，报告出来反而说不清。估计完成后用标准化系数比较大小，并做系数相等的Wald检验，这是H2能否成立的技术关键。')
FORMULA('SA_{it} = α_{0} + α_{k}lnDFI^{k}_{ct} + X_{it}′γ + Z_{ct}′δ + μ_{i} + λ_{t} + ε_{it}，k ∈ {cover, usage, digit}', '2')
BODY('调节效应把调节变量中心化后加交乘项，交乘项系数回答“在什么条件下更强”。中心化不是必须的，但它能让主效应的系数仍然可读，避免出现“主效应是负的、交乘是正的、两个都不能单独解释”的尴尬。')
FORMULA('SA_{it} = α_{0} + α_{1}lnDFI_{ct} + α_{2}lnDFI_{ct}×M_{ct} + α_{3}M_{ct} + X_{it}′γ + Z_{ct}′δ + μ_{i} + λ_{t} + ε_{it}', '3')
BODY('内生性处理放在稳健性一节，不动基准。工具变量取“企业注册地到杭州的球面距离×全国移动电话用户数”：相关性来自数字金融起源于杭州、随全国移动互联网普及而扩散；排他性依赖“距离本身不直接决定单个企业的融资约束”。距离不随时间变化，在个体固定效应下会被吸收，所以必须与随时间变化的全国变量相乘才能被识别，这个机理要在脚注里写明白，否则会被问“你的距离变量进模型后为什么没被固定效应吃掉”。第一阶段报Kleibergen-Paap rk Wald F，经验阈值10。')
BODY('另外三项常规检验一起放进来：核心解释变量滞后一期、剔除直辖市与计划单列市、加省份×年份高维固定效应。第三项最有说服力，因为它把“省内共同的金融政策与经济周期”也控制掉了，能过这一关，系数通常就稳了。')

H1('6　基准结果的“有效性”保障')
BODY('这一节是整份方案的保险绳。基准能不能站住，一半取决于数据，一半取决于你在跑之前就想清楚了“如果不出结果怎么办”。')

H2('6.1　方向与量级的预期')
BODY('总指数系数应当为负，在1%或5%水平显著；用标准化系数表述经济含义，例如“城市数字金融指数每提高一个标准差，企业SA指数下降约0.0X个标准差”，比直接报原始系数更像期刊写法，也不容易被“你这个系数太小了”一句话打死。')
BODY('分维度上，使用深度的标准化系数绝对值应明显大于覆盖广度，Wald检验p值小于0.10；数字化程度通常不显著，这恰好能支撑一个解释——技术条件本身不是服务供给，只有落到“用”的环节才起作用。')

H2('6.2　三种结果、三种写法')
BODY('情形一，覆盖广度不显著、使用深度显著。这是最理想的结果，结论写成“可及性已不再是约束，可用性才是”，题目里的“铺开”与“用上”直接成立，创新点最硬。')
BODY('情形二，两者都显著但大小不同。结论降级为“非对称”，写成“使用深度的边际效应约为覆盖广度的1.x倍”，Wald检验必须报，不能省。这不影响发表，只是表述要收一收。')
BODY('情形三，覆盖广度反而更大。不要硬改结论。把故事翻过来写：样本期内缓解作用主要来自服务可及性而非使用强度，说明数字金融仍处在“渠道替代”阶段，政策含义落在中西部与县域的网点、账户覆盖上。这个反转型结论其实是数据说出来的，比预设方向更可信，也更容易出彩。换句话说，创新性押在“分解＋检验”这个方法上，而不是押在某个方向上，这样三种结果都有活路。')

H2('6.3　不显著时的三级处置')
BODY('第一级只改度量，不动结构：被解释变量SA换成WW指数、KZ指数；债务融资成本换成财务费用／营业收入；样本期在2013—2023与2011—2023之间互换；缩尾从1%改5%。这一级通常半小时能跑完，先做。')
BODY('第二级改固定效应与聚类：加省份×年份；聚类改为企业×城市双向；剔除直辖市与计划单列市；剔除2020—2022年（疫情期融资环境异常，这几年常常把系数拉平）。')
BODY('第三级改核心解释变量口径：只用使用深度单独入模（这一支通常最稳），或改用指数的年度增量ΔlnDFI，识别“新增供给”的边际效应。增量口径在文献里用得少，做出来反而是一个额外卖点。')
BODY('三级都不过，说明在这个样本上关系确实不成立，直接换题，不要靠调样本凑显著性。调样本凑星号这件事，答辩时问一句“你这个样本为什么恰好是这几年”就穿帮了。')

H1('7　表格体系')

H2('7.1　六张表各回答一个问题')
BODY('表3 基准回归，四列逐步加码：只放核心变量、加企业控制、加城市控制、上双向固定效应。审稿人看的是“系数从第一列走到第四列是否稳定、显著性是否消失”，所以四列都要报，别只报最后一列。')
BODY('表4 分维度，三列并排，表底三行放标准化系数比较、Wald检验p值和组内R²。这张表是全文的心脏，所有创新都落在这里。')
BODY('表5 机制，两列，只做核心解释变量对机制变量的回归，不做三步法。')
BODY('表6 调节与分组，Panel A放银行竞争的交互项，Panel B按产权与规模分组，Panel C按企业数字触达高低分组。')
BODY('另加一张描述性统计表（均值、标准差、最小值、中位数、最大值、观测数），放在表2之后、表3之前。描述性统计里最该看的是SA的标准差和lnDFI的组间差异，前者决定你的系数该有多大，后者决定固定效应能不能识别。')

H2('7.2　版式规范')
BODY('三线表，不画竖线；顶线与底线1磅，表头下0.5磅；表头居中，数字列小数点对齐，文本列左对齐；表内不出现“同上”“同左”，重复内容照写。系数下方括号内报t值或标准误，全文只能选一种；星号三档对应1%、5%、10%，表注第一行必须交代。表底固定几行：控制变量（控制／未控制）、个体固定效应、年份固定效应、观测数、组内R²——写“控制／未控制”，不要打勾，打勾是投稿被退回重排的常见原因。表注还要写清被解释变量、聚类层级、数据来源。这几行看着琐碎，但答辩老师判断“这张表是不是你自己跑的”，眼睛就落在这里。')

CAPTION('表3　基准回归结果（版式示意，数值为假定值）')
make_table(
    ['变量', '(1)', '(2)', '(3)', '(4)'],
    [
        ['lnDFI', '−0.031**', '−0.035**', '−0.038***', '−0.041***'],
        ['', '(2.31)', '(2.58)', '(2.94)', '(3.12)'],
        ['Size', '', '−0.052***', '−0.050***', '−0.047***'],
        ['', '', '(−4.15)', '(−4.02)', '(−3.88)'],
        ['Lev', '', '0.086***', '0.084***', '0.081***'],
        ['', '', '(3.62)', '(3.55)', '(3.41)'],
        ['ROA', '', '−0.214***', '−0.209***', '−0.203***'],
        ['', '', '(−3.44)', '(−3.38)', '(−3.29)'],
        ['企业控制变量', '未控制', '控制', '控制', '控制'],
        ['城市控制变量', '未控制', '未控制', '控制', '控制'],
        ['个体固定效应', '控制', '控制', '控制', '控制'],
        ['年份固定效应', '控制', '控制', '控制', '控制'],
        ['观测数', 'XXXX', 'XXXX', 'XXXX', 'XXXX'],
        ['组内R^{2}', '0.102', '0.148', '0.163', '0.181'],
    ],
    widths=[5.4, 2.6, 2.6, 2.6, 2.6],
    align=['left', 'center', 'center', 'center', 'center'],
)
TABLE_NOTE('注：括号内为t值，标准误聚类到城市；***、**、*分别表示1%、5%、10%水平显著。被解释变量为SA指数。表中数值为版式示意，需以实际回归结果替换。')

CAPTION('表4　分维度检验：覆盖广度与使用深度的非对称效应（版式示意）')
make_table(
    ['变量', '(1) 覆盖广度', '(2) 使用深度', '(3) 数字化程度'],
    [
        ['核心解释变量', '−0.018', '−0.056***', '−0.009'],
        ['', '(1.42)', '(3.44)', '(0.71)'],
        ['控制变量', '控制', '控制', '控制'],
        ['个体与年份固定效应', '控制', '控制', '控制'],
        ['观测数', 'XXXX', 'XXXX', 'XXXX'],
        ['组内R^{2}', '0.152', '0.176', '0.149'],
        ['标准化系数', '−0.031', '−0.094', '−0.014'],
        ['系数相等检验（p值）', '0.021', '', ''],
    ],
    widths=[5.4, 3.6, 3.6, 3.4],
    align=['left', 'center', 'center', 'center'],
)
TABLE_NOTE('注：三列的被解释变量均为SA指数，核心解释变量依次为lnCover、lnUsage、lnDigit；系数相等检验为覆盖广度与使用深度系数相等的Wald检验。表中数值为版式示意。')

CAPTION('表5　机制检验：价格通道与期限通道（版式示意）')
make_table(
    ['变量', '(1) CostDebt', '(2) LongDebt'],
    [
        ['lnDFI', '−0.024**', '0.017*'],
        ['', '(2.05)', '(1.88)'],
        ['控制变量', '控制', '控制'],
        ['个体与年份固定效应', '控制', '控制'],
        ['观测数', 'XXXX', 'XXXX'],
        ['组内R^{2}', '0.131', '0.097'],
    ],
    widths=[6.0, 5.0, 5.0],
    align=['left', 'center', 'center'],
)
TABLE_NOTE('注：仅检验核心解释变量对机制变量的影响，不采用逐步法中介检验，理由见江艇（2022）。表中数值为版式示意。')

CAPTION('表6　调节效应与分组检验（版式示意）')
make_table(
    ['变量', '(1) 全样本', '(2) 银行竞争强', '(3) 银行竞争弱', '(4) 数字触达高'],
    [
        ['lnDFI', '−0.041***', '−0.028**', '−0.062***', '−0.058***'],
        ['', '(3.12)', '(2.21)', '(3.87)', '(3.44)'],
        ['lnDFI×BankComp', '0.019**', '', '', ''],
        ['', '(2.16)', '', '', ''],
        ['控制变量', '控制', '控制', '控制', '控制'],
        ['个体与年份固定效应', '控制', '控制', '控制', '控制'],
        ['观测数', 'XXXX', 'XXXX', 'XXXX', 'XXXX'],
        ['组内R^{2}', '0.183', '0.171', '0.196', '0.189'],
    ],
    widths=[4.6, 3.0, 3.0, 3.0, 3.0],
    align=['left', 'center', 'center', 'center', 'center'],
)
TABLE_NOTE('注：第(2)、(3)列按城市银行业竞争度中位数分组；第(4)列取企业数字触达度高于中位数的样本。表中数值为版式示意。')

H1('8　创新点的写法')
BODY('创新点不要写成“首次”“填补空白”，这类话在课程论文和期刊初审里都是减分项。写成四条具体的“不同”，每条都能指出对应的表和检验，说服力才够。')
BODY('第一，维度上不同。把数字金融拆成可及性与可用性，用系数差异检验代替“看谁显著”的惯例，给出“哪一端在起作用”的定量答案，对应表4。')
BODY('第二，机制上不同。区分价格通道（债务融资成本）与期限通道（长期资金占比），说明数字金融缓解的不只是“贵”，还有“短”，对应表5。这一点现有文献几乎都只做价格，做期限的很少。')
BODY('第三，边界上不同。把城市银行竞争与企业数字触达放进同一个框架，回答“替代银行还是补银行的位”。现有文献多是一句“互补”带过，没有交互项证据，对应表6。')
BODY('第四，识别与检验规范上不同。双向固定效应＋省份×年份高维固定效应＋距离型工具变量＋安慰剂检验，机制部分不做逐步法，对应第5节与稳健性表。')
BODY('有两个问题一定会被问，提前在正文答掉。一是“你和唐松等（2020）有什么不同”：他们回答有没有，本文回答哪一部分有、对谁有。二是“城市指数是宏观变量，凭什么识别企业层面因果”：靠个体固定效应吸收企业不变特征、年份固定效应吸收全国冲击，识别来自同一城市内部跨年变化与企业特征的交错；同时主动承认残余内生性，用工具变量与滞后项做方向性验证。承认局限不会减分，藏着才会。')

H1('9　结构与写作顺序')
BODY('按8000字初稿估，章节与字数这样分：引言1200字，三段式（问题、缺口、贡献），最后一段列四条创新；文献与假设1800字，分三支文献（数字金融的微观效应、融资约束的测度、银行竞争与金融供给），每条假设后面必须紧跟一句“为什么这样预期”的机制说明；研究设计1500字，含数据、变量表、式(1)至(3)；实证结果2200字，表3到表5，每张表配200字解读，只解读经济含义，不复述数字；机制与异质性1000字；稳健性与内生性800字；结论与政策含义600字。')
BODY('政策建议最容易写空。紧扣“使用深度大于覆盖广度”这个发现来写：如果广度已不是约束，那么继续铺网点、扩账户的边际收益在下降，重心应转向提升实际使用频次与信贷转化，比如把数字信贷产品的申请门槛、授信额度与实际经营数据挂钩。这样写，建议是从你的系数里长出来的，不是谁都能写的那句“应大力发展数字金融”。')
BODY('写作顺序不要从引言开始。先跑表3定生死，再写第3节把口径钉死，然后跑表4与表5，再写第4、5节，最后回头写引言和结论——此时你才知道自己真正的贡献是什么。引言改三遍是常态，第一遍写给自己看，第三遍才写给读者看。')

H1('10　排期与风险')
BODY('四周排期。第一周做数据：下载指数、从CSMAR导出、对齐区划代码、做匹配率自查，产出是一张干净的分析样本和一张匹配率表。第二周跑基准：表3与表4，产出一个能跑通的do文件加结果日志。第三周做机制、调节与稳健性，同时启动表5与表6；如果基准不理想，这一周就是6.3三级处置的执行窗口。第四周写作与排版，产出初稿和期刊格式的表格。')
BODY('风险按概率排：匹配率低是高发项，九成问题出在注册地口径与区划代码，先用20个城市做抽查再全量合并；基准不显著是中发项，但用“使用深度”单变量试跑半小时就能判断是数据问题还是关系问题，这一步别省；年报词频不可得是中发项，但DigReach是加分项不是必需项，缺了就移到“进一步讨论”，不要为它拖垮主线；工具变量被质疑是高发项但可接受，把它放稳健性而非基准，正文主动承认局限。')
BODY('备选题两个，都与主命题共用八成数据与代码，48小时内可切换。其一，银行竞争与企业债务融资成本：核心解释变量换成BankComp，被解释变量换成CostDebt，模型与样本不变。其二，数字金融与企业短贷长投：被解释变量换成投融资期限错配指标，故事改为“数字金融是缓解还是加剧了短贷长投”，这个方向现有文献结论并不一致，反而更好写，也更容易讲出“为什么”。')

H1('参考文献')
refs = [
    '[1] 郭峰, 王靖一, 王芳, 等. 测度中国数字普惠金融发展：指数编制与空间特征[J]. 经济学（季刊）, 2020, 19(4): 1401-1418.',
    '[2] 唐松, 伍旭川, 祝佳. 数字金融与企业技术创新——结构特征、机制识别与金融监管下的效应差异[J]. 管理世界, 2020, 36(5): 52-66.',
    '[3] 江艇. 因果推断经验研究中的中介效应与调节效应[J]. 中国工业经济, 2022(5): 100-120.',
    '[4] 北京大学数字金融研究中心. 北京大学数字普惠金融指数（2011—2023年）[EB/OL]. https://idf.pku.edu.cn/zsbz/.',
]
for t in refs:
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.left_indent = Pt(21)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_after = Pt(3)
    add_rich(p, t, size=9)

doc.save(OUT_PATH)
print('saved:', OUT_PATH)
