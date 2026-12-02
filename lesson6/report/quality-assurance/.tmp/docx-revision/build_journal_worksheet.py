from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(r"C:\Users\wrz\Desktop\AI人工智能应用\6. multiple-test")
OUT = ROOT / "multiple-test-student-worksheet.docx"
CHARTS = ROOT / ".tmp" / "docx-revision" / "charts"
BLACK = "000000"
GREY = "666666"
LIGHT_GREY = "F2F2F2"
GRID = "BFBFBF"
BLUE = "274C77"


def font(run, size=10.5, bold=None, italic=None, color=BLACK):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def set_cell_style(cell, fill=None):
    tc_pr = cell._tc.get_or_add_tcPr()
    if fill:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), fill)
        tc_pr.append(shd)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", 90), ("start", 100), ("bottom", 90), ("end", 100)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), "5")
        node.set(qn("w:color"), GRID)
        borders.append(node)
    tc_pr.append(borders)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_cell_text(cell, text, size=8.8, bold=False, center=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run(str(text))
    font(r, size=size, bold=bold)


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    item = OxmlElement("w:tblHeader")
    item.set(qn("w:val"), "true")
    tr_pr.append(item)


def add_table(doc, headers, rows, widths, font_size=8.7):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, value in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = widths[i]
        set_cell_style(cell, LIGHT_GREY)
        set_cell_text(cell, value, size=font_size, bold=True, center=True)
    repeat_header(table.rows[0])
    for row_index, row in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].width = widths[i]
            set_cell_style(cells[i], "FFFFFF")
            numeric = isinstance(value, (int, float)) or (isinstance(value, str) and value[:1] in "0123456789<−-")
            set_cell_text(cells[i], value, size=font_size, center=numeric or i == 0)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    return table


def para(doc, text="", *, align=None, size=10.5, bold=False, italic=False, after=5, line=1.14):
    p = doc.add_paragraph(style="Normal")
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    r = p.add_run(text)
    font(r, size=size, bold=bold, italic=italic)
    return p


def rich_para(doc, chunks, *, after=5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=10.5):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.14
    for text, bold, italic in chunks:
        r = p.add_run(text)
        font(r, size=size, bold=bold, italic=italic)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    font(r, size=14 if level == 1 else 11.5, bold=True)
    return p


def caption(doc, text):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    font(r, size=9, bold=True)
    return p


def note(doc, text):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run("注：")
    font(r, size=8.7, bold=True)
    r = p.add_run(text)
    font(r, size=8.7)
    return p


def add_figure(doc, file_name, width_cm, alt_text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run()
    picture = r.add_picture(str(CHARTS / file_name), width=Cm(width_cm))
    picture._inline.docPr.set("descr", alt_text)
    picture._inline.docPr.set("title", alt_text)
    return p


doc = Document()
section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.left_margin = Cm(1.8)
section.right_margin = Cm(1.8)
section.top_margin = Cm(1.75)
section.bottom_margin = Cm(1.75)
section.header_distance = Cm(0.7)

for name, size, bold in (("Normal", 10.5, False), ("Title", 18, True), ("Heading 1", 14, True), ("Heading 2", 11.5, True)):
    style = doc.styles[name]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)

hp = section.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
hr = hp.add_run("多重检验校正的证据评估")
font(hr, size=8.5, color=GREY)

title = doc.add_paragraph(style="Title")
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_after = Pt(3)
font(title.add_run("多重检验校正的证据评估"), size=18, bold=True)
subtitle = para(doc, "基于 Golub 白血病表达数据的模拟、发现与留出验证工作单", align=WD_ALIGN_PARAGRAPH.CENTER, size=11.5, italic=True, after=9)

rich_para(doc, [
    ("摘要  ", True, False),
    ("目的：", True, False),
    ("评估大量表达探针同时检验时，原始 p 值、Bonferroni 和 BH 校正如何改变发现与解释。", False, False),
    ("方法：", True, False),
    ("按预设协议在 1,000 次全零及部分信号模拟中比较错误控制和检出力，并在 Golub 数据的 train 部分对 7,129 个探针实施双侧 Welch t 检验；随后锁定前 10 个 BH 候选，在 test 中进行候选家族 Bonferroni 验证。", False, False),
    ("结果：", True, False),
    ("训练集原始 p、Bonferroni 和 BH 分别得到 1,694、26 和 535 个发现；10 个预先锁定候选中 7 个满足方向一致且验证 p≤0.05。", False, False),
    ("结论：", True, False),
    ("校正后的结果可形成值得进一步研究的候选，但不能单独证明机制、因果或临床有效性。", False, False),
], after=4)
rich_para(doc, [("关键词  ", True, False), ("多重检验；Bonferroni；Benjamini-Hochberg；FDR；Welch t 检验；留出验证", False, False)], after=8)

heading(doc, "1 研究问题与预设分析方案", 1)
heading(doc, "1.1 研究问题与数据对象", 2)
para(doc, "本工作单比较 AML 与 ALL 两种白血病亚型的探针表达差异。每行是一份表达样本，每列探针为一项测量。数据不包含健康对照，因此统计问题限定为两种白血病亚型之间的均值差异，而非疾病发病、病因方向或个体诊断能力。")
heading(doc, "1.2 预先固定的家族与验证规则", 2)
caption(doc, "表 1  分析对象、检验家族与预设规则")
add_table(doc, ["项目", "预设规则"], [
    ["发现部分", "train：ALL 27、AML 11"],
    ["留出验证", "test：ALL 20、AML 14；仅在候选锁定后访问"],
    ["检验家族", "全部 7,129 个探针；不按 p 值预筛选"],
    ["单项检验", "双侧 Welch t 检验；零假设为两组总体平均表达相等"],
    ["效应方向", "AML 平均表达值减去 ALL 平均表达值"],
    ["候选与验证", "train 中 BH 显著者按 raw p 排序取前 10；test 中方向一致且候选家族 Bonferroni≤0.05"],
], [Cm(4.2), Cm(13.2)], font_size=9.0)
note(doc, "sample_id、original_split 和 diagnosis 仅用于识别、划分与分组，不属于探针检验家族。表达值保留原尺度，含负值，不取 log 或 log1p。")

heading(doc, "2 已知真值模拟结果", 1)
heading(doc, "2.1 全零效应", 2)
para(doc, "全零模拟中，1,000 个变量均无真实差异。原始 p 值在 1,000 次重复中平均给出 49.944 个发现，而 Bonferroni 和 BH 分别仅给出 0.051 与 0.052 个发现。全零条件下，每个发现都是假发现，因此 raw、Bonferroni 和 BH 的 FDR 分别为 1.000、0.051 和 0.051。")
caption(doc, "表 2  全零效应下的发现数量与错误率估计")
add_table(doc, ["方法", "首次 R", "平均 R", "SD", "5% 至 95%", "FWER", "FDR"], [
    ["raw p", "42", "49.944", "6.762", "39 至 61", "1.000", "1.000"],
    ["Bonferroni", "0", "0.051", "0.220", "0 至 1", "0.051", "0.051"],
    ["BH", "0", "0.052", "0.227", "0 至 1", "0.051", "0.051"],
], [Cm(2.6), Cm(1.6), Cm(2.0), Cm(1.6), Cm(2.4), Cm(1.6), Cm(1.6)], font_size=8.6)
caption(doc, "图 1  三种显著性规则在模拟中的平均发现数")
add_figure(doc, "figure-1-simulation-discoveries.png", 16.8, "三种检验策略在全零、强信号和弱信号模拟中平均发现数的分组柱状图。")
note(doc, "全零、δ=1.0 和 δ=0.5 均重复 1,000 次。未标示的小于 1 的柱形高度仍保留在图中，具体数值见表 2 和表 3。")

heading(doc, "2.2 部分真信号", 2)
para(doc, "在前 100 个变量存在真实信号的情境中，原始 p 值具有较高检出力，但代价是明显的假发现。BH 在 δ=1.0 时保留的发现数和检出力均高于 Bonferroni，同时 FDR 估计为 0.046；当信号减弱至 δ=0.5 时，两种校正方法的检出力均接近零，说明未显著不能解释为真实效应不存在。")
caption(doc, "表 3  部分真信号下的发现、假发现与检出力")
add_table(doc, ["δ", "方法", "平均 R", "平均 V", "FWER", "FDR", "检出力"], [
    ["1.0", "raw", "122.523", "44.799", "1.000", "0.364", "0.777"],
    ["1.0", "Bonferroni", "6.001", "0.044", "0.044", "0.007", "0.060"],
    ["1.0", "BH", "30.094", "1.445", "0.754", "0.046", "0.286"],
    ["0.5", "raw", "72.361", "44.799", "1.000", "0.619", "0.276"],
    ["0.5", "Bonferroni", "0.270", "0.044", "0.044", "0.039", "0.002"],
    ["0.5", "BH", "0.407", "0.072", "0.070", "0.045", "0.003"],
], [Cm(1.2), Cm(3.0), Cm(2.1), Cm(2.1), Cm(2.0), Cm(2.0), Cm(2.0)], font_size=8.4)

heading(doc, "3 真实表达数据的发现与留出验证", 1)
heading(doc, "3.1 完整 7,129 项家族", 2)
para(doc, "训练部分的 Bonferroni 原始 p 值阈值为 7.014×10^-6。以 raw p≤0.05 计数时有 1,694 个探针；严格控制 FWER 的 Bonferroni 结果为 26 个；以 BH 控制发现集合的预期错误比例时有 535 个候选。发现数不同不意味着某种方法算错，而是它们控制的错误目标不同。")
caption(doc, "图 2  训练部分的发现数量")
add_figure(doc, "figure-2-train-discoveries.png", 16.2, "真实数据发现集在未校正、Benjamini-Hochberg 和 Bonferroni 策略下发现数的柱状图。")
note(doc, "所有柱形均基于同一组 7,129 个原始 p 值。BH 调整后的 p 值不是单项结果为真的概率，也不等同于 Storey q-value。")
caption(doc, "表 4  完整家族分析的解释边界")
add_table(doc, ["规则", "发现数", "可支持的表述", "不能支持的表述"], [
    ["raw p≤0.05", "1,694", "存在大量未经校正的差异线索", "这些线索全部真实或有生物学意义"],
    ["Bonferroni≤0.05", "26", "严格 FWER 控制下仍存在差异证据", "已证明机制、因果或临床价值"],
    ["BH≤0.05", "535", "可形成待验证的候选集合", "每一项候选各自都为真"],
], [Cm(3.0), Cm(1.8), Cm(6.4), Cm(6.0)], font_size=8.5)

heading(doc, "3.2 候选锁定与 test 验证", 2)
para(doc, "在查看 test 前，按照预设规则锁定 10 个 BH 候选。留出验证中仅校正这 10 个候选，并同时要求方向与发现阶段一致。结果显示，7 个候选通过了预定判据。以 X59417_at 为例，发现阶段 AML−ALL 均值差为 -3223.189，BH adjusted p=3.501×10^-4；test 阶段差值仍为 -2887.307，候选家族 Bonferroni adjusted p=1.547×10^-4。")
caption(doc, "图 3  预先锁定候选在留出样本中的验证强度")
add_figure(doc, "figure-3-holdout-validation.png", 16.8, "十个预先锁定候选在留出集上的 Bonferroni 校正 p 值图，虚线为 0.05 阈值。")
note(doc, "横轴为候选家族 Bonferroni adjusted p 的 -log10 值。虚线为 p=0.05；蓝色条满足方向一致且 p≤0.05 的预设判据。")
caption(doc, "表 5  锁定候选的发现与留出验证结果")
add_table(doc, ["探针", "train 差值", "train BH", "test 差值", "test Bonferroni", "方向", "通过"], [
    ["U22376_cds2_s_at", "-3160.933", "5.980×10^-5", "-1766.729", "0.0232", "一致", "是"],
    ["X59417_at", "-3223.189", "3.501×10^-4", "-2887.307", "1.547×10^-4", "一致", "是"],
    ["M55150_at", "1025.976", "4.636×10^-4", "758.129", "0.0090", "一致", "是"],
    ["M31211_s_at", "-398.845", "4.636×10^-4", "-292.329", "1.024×10^-4", "一致", "是"],
    ["L13278_at", "-127.380", "4.636×10^-4", "-77.164", "0.1075", "一致", "否"],
    ["D26156_s_at", "-727.182", "6.159×10^-4", "-671.200", "0.0197", "一致", "是"],
    ["M92287_at", "-2955.845", "6.606×10^-4", "-3661.464", "5.412×10^-5", "一致", "是"],
    ["U09087_s_at", "-133.980", "6.606×10^-4", "-49.814", "0.3902", "一致", "否"],
    ["U05259_rna1_at", "-3274.744", "0.0010", "-4460.907", "5.659×10^-5", "一致", "是"],
    ["X74262_at", "-1161.236", "0.0010", "-352.243", "0.2604", "一致", "否"],
], [Cm(3.9), Cm(2.0), Cm(2.2), Cm(2.0), Cm(2.6), Cm(1.3), Cm(1.2)], font_size=7.6)
note(doc, "差值均按 AML−ALL 计算。test 是同一历史研究的留出部分，而非新招募的外部独立队列。")

heading(doc, "4 统计解释与结论边界", 1)
heading(doc, "4.1 为什么不能只报告前 20 个 p 值", 2)
para(doc, "以 U22376_cds2_s_at 为例，raw p=8.389×10^-9，完整 7,129 项家族中的 BH adjusted p=5.980×10^-5。若先按 raw p 选出前 20 个再校正，BH 约为 1.678×10^-7。后一个数更小只是因为事后缩小家族，而不是证据增加。只有当这 20 个探针在分析前已明确指定时，20 项家族才可能合理。")
heading(doc, "4.2 主张 证据 推理 边界", 2)
para(doc, "X59417_at 在训练集经 BH 校正后显著，留出集差值仍为负且方向一致，候选家族 Bonferroni p=1.547×10^-4。因此它值得进一步验证。然而，test 并非外部独立队列，且探针相关性、批次和未测混杂均未被完全排除；这些结果不能证明生物学机制、因果关系或临床用途。")

heading(doc, "5 数据说明与统计报告要点", 1)
para(doc, "本工作单使用 Golub 白血病微阵列表达数据。模拟部分的真值已知，可计算 V、FDP、FWER、FDR 与检出力；真实数据的真值未知，不能把发现数量直接当作真实发现数。报告应同时给出完整家族、样本量、效应方向、均值差、置信区间、校正方法、候选锁定规则和验证结果。")
para(doc, "运行记录：种子 42；每个模拟情境 1,000 次重复；阈值 0.05；发现家族为全部 7,129 个探针；验证家族为预先锁定的 10 个候选。结构化结果见 .tmp/multiple-test/student-results/course-analysis.json。", size=9.0, after=0)

doc.core_properties.title = "多重检验校正的证据评估"
doc.core_properties.subject = "Golub 白血病表达数据的模拟、发现与留出验证工作单"
doc.core_properties.author = ""
doc.save(OUT)
print(OUT)
