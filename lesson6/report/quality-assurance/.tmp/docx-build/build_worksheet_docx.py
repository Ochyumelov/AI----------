from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


OUT = Path(r"C:\Users\wrz\Desktop\AI人工智能应用\6. multiple-test\multiple-test-student-worksheet.docx")
TEAL = "24586A"
PALE_TEAL = "EAF3F5"
PALE_GREY = "F5F7F8"
GRID = "D9D9D9"


def set_run_font(run, name="Arial", east_asia="Microsoft YaHei", size=None, bold=None, italic=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=110, start=115, bottom=110, end=115):
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = tc_pr.first_child_found_in("w:tcMar")
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tc_pr.append(mar)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_border(cell, color=GRID, size="6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = qn(f"w:{edge}")
        element = borders.find(tag)
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:color"), color)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    marker = OxmlElement("w:tblHeader")
    marker.set(qn("w:val"), "true")
    tr_pr.append(marker)


def set_cell_text(cell, text, *, bold=False, color="000000", align=WD_ALIGN_PARAGRAPH.LEFT, size=9.2):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(str(text))
    set_run_font(r, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_margins(cell)
    set_cell_border(cell)


def add_table(doc, headers, rows, widths=None, font_size=8.8):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    header_cells = table.rows[0].cells
    for i, value in enumerate(headers):
        set_cell_text(header_cells[i], value, bold=True, color="FFFFFF", align=WD_ALIGN_PARAGRAPH.CENTER, size=font_size)
        shade(header_cells[i], TEAL)
        if widths:
            header_cells[i].width = widths[i]
    set_repeat_table_header(table.rows[0])
    for r_idx, row in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            is_number = isinstance(value, (int, float)) or (isinstance(value, str) and value[:1].isdigit())
            align = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 and len(headers) <= 3) or is_number else WD_ALIGN_PARAGRAPH.LEFT
            set_cell_text(cells[i], value, align=align, size=font_size)
            if r_idx % 2 == 1:
                shade(cells[i], PALE_GREY)
            if widths:
                cells[i].width = widths[i]
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_body(doc, text, *, bold_lead=None):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.18
    if bold_lead and text.startswith(bold_lead):
        r = p.add_run(bold_lead)
        set_run_font(r, size=10.5, bold=True)
        r = p.add_run(text[len(bold_lead):])
        set_run_font(r, size=10.5)
    else:
        r = p.add_run(text)
        set_run_font(r, size=10.5)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.left_indent = Cm(0.45)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run("• ")
    set_run_font(r, size=10.3, bold=True, color=TEAL)
    r = p.add_run(text)
    set_run_font(r, size=10.3)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(13 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text)
    set_run_font(r, size=15 if level == 1 else 12, bold=True, color=TEAL)
    return p


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("第 ")
    set_run_font(run, size=8.5, color="666666")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)
    run = paragraph.add_run(" 页")
    set_run_font(run, size=8.5, color="666666")


doc = Document()
section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.left_margin = Cm(1.65)
section.right_margin = Cm(1.65)
section.top_margin = Cm(1.65)
section.bottom_margin = Cm(1.65)

for style_name, size, bold, color in (("Normal", 10.5, False, "000000"), ("Title", 22, False, "000000"), ("Subtitle", 14, False, "000000"), ("Heading 1", 15, True, TEAL), ("Heading 2", 12, True, TEAL)):
    style = doc.styles[style_name]
    style.font.name = "Arial"
    style._element.rPr.rFonts.set(qn("w:ascii"), "Arial")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(color)

footer = section.footer
add_page_number(footer.paragraphs[0])

title = doc.add_paragraph(style="Title")
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_after = Pt(3)
set_run_font(title.add_run("多重检验校正的证据评估"), size=22, color="000000")

subtitle = doc.add_paragraph(style="Subtitle")
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.paragraph_format.space_after = Pt(12)
set_run_font(subtitle.add_run("AML 与 ALL 表达差异分析  完成版学生工作单"), size=14, italic=True, color="000000")

intro = doc.add_paragraph(style="Normal")
intro.paragraph_format.space_after = Pt(10)
intro.paragraph_format.line_spacing = 1.18
r = intro.add_run("核心结论：")
set_run_font(r, size=10.5, bold=True, color=TEAL)
r = intro.add_run("仅凭原始 p 值显著不能宣布发现疾病相关基因。训练集中对 7,129 个探针进行完整家族校正后，BH 得到 535 个待验证候选；预先锁定的 10 个候选中，7 个在留出样本中保持方向一致并通过候选家族 Bonferroni 验证。")
set_run_font(r, size=10.5)

add_heading(doc, "研究问题与固定分析协议", 1)
add_body(doc, "本工作单比较 AML 与 ALL 两种白血病亚型的探针表达差异。数据没有健康对照，因此结果不能解释为白血病与健康人的差异，也不能直接证明疾病机制、因果关系或临床用途。")
add_table(doc, ["项目", "预先固定的规则"], [
    ["发现与验证样本", "train：ALL 27、AML 11；test：ALL 20、AML 14"],
    ["检验家族", "全部 7,129 个探针；sample_id、original_split 和 diagnosis 不纳入"],
    ["单项检验", "每个探针做双侧 Welch t 检验；零假设为两组总体均值相等"],
    ["显著性比较", "raw p、Bonferroni adjusted p、BH adjusted p 均与 0.05 比较"],
    ["效应方向", "AML 平均表达值减去 ALL 平均表达值"],
    ["候选与验证", "BH 显著者按 raw p、探针名排序，锁定前 10 个；test 中方向一致且候选家族 Bonferroni≤0.05"],
], widths=[Cm(4.0), Cm(13.1)], font_size=9.2)

add_heading(doc, "任务 1 先判断再定义家族", 1)
add_bullet(doc, "若 1,000 个变量均无真实差异，以 0.05 为单项阈值，预计约有 50 个原始显著结果。这是期望值，不是每次实验必须恰好出现的数量。")
add_bullet(doc, "53 个原始显著结果不能直接称为 53 个疾病相关基因。还需要完整检验家族、校正方法、效应大小、置信区间、探针注释和独立验证信息。")
add_bullet(doc, "变量增加到 5,000 个时，原始 p≤0.05 的期望假阳性数约为 250，至少出现一次假阳性的风险也会升高。")
add_table(doc, ["分析行为", "应纳入的机会", "预先说明"], [
    ["比较 5 个临床指标", "5 项主要检验及额外终点或模型", "写明指标集合与主、次要终点"],
    ["分析 4 个亚组", "各亚组比较及可能的交互作用", "指定亚组、比较方式和校正家族"],
    ["尝试 3 个模型后报最显著者", "3 个模型及其终点组合", "预先指定主模型或纳入全部尝试"],
    ["从 7,129 个 p 值中选前 20", "全部检验及结果驱动的筛选步骤", "家族仍固定为全部 7,129 个探针"],
], widths=[Cm(4.0), Cm(6.4), Cm(6.7)], font_size=8.6)

add_heading(doc, "任务 2 全零效应模拟", 1)
add_body(doc, "模拟包含 1,000 个独立变量，ALL 27 个观测、AML 11 个观测，两组均来自 N(0,1)。种子固定为 42，重复 1,000 次。所有零假设均为真，因此每个发现都是假发现，检出力记为 N/A。")
add_table(doc, ["方法", "首次 R", "平均 R", "标准差", "5% 至 95%"], [
    ["raw p", "42", "49.944", "6.762", "39 至 61"],
    ["Bonferroni", "0", "0.051", "0.220", "0 至 1"],
    ["BH", "0", "0.052", "0.227", "0 至 1"],
], widths=[Cm(4.0), Cm(2.2), Cm(2.7), Cm(2.7), Cm(5.5)], font_size=9.0)
add_body(doc, "FWER 估计为 raw 1.000、Bonferroni 0.051、BH 0.051；FDR 估计相同。一次没有发现不代表方法永不出错。平均发现数描述数量，FWER 描述至少一次假发现的概率；全零实验中出现一个发现时，单次 FDP 为 1，而长期 FDR 是跨重复实验的 FDP 平均。")

add_heading(doc, "任务 3 部分真信号模拟", 1)
add_body(doc, "前 100 个变量在 AML 组具有真实均值偏移，其余 900 个变量无差异。每种设置均重复 1,000 次，并复用种子 42 的随机噪声序列。")
add_table(doc, ["δ", "方法", "平均 R", "平均 V", "FWER", "FDR", "检出力"], [
    ["1.0", "raw", "122.523", "44.799", "1.000", "0.364", "0.777"],
    ["1.0", "Bonferroni", "6.001", "0.044", "0.044", "0.007", "0.060"],
    ["1.0", "BH", "30.094", "1.445", "0.754", "0.046", "0.286"],
    ["0.5", "raw", "72.361", "44.799", "1.000", "0.619", "0.276"],
    ["0.5", "Bonferroni", "0.270", "0.044", "0.044", "0.039", "0.002"],
    ["0.5", "BH", "0.407", "0.072", "0.070", "0.045", "0.003"],
], widths=[Cm(1.0), Cm(3.5), Cm(2.2), Cm(2.2), Cm(2.2), Cm(2.2), Cm(2.2)], font_size=8.2)
add_bullet(doc, "推荐治疗靶点的错误代价很高时，应优先控制 FWER，Bonferroni 更合适。")
add_bullet(doc, "探索性组学筛选可使用 BH-FDR，但应把显著结果视为待验证候选，而非已证实发现。")
add_bullet(doc, "δ=0.5 时 Bonferroni 的检出力仅 0.002，说明未显著不等于没有真实效应。")
add_bullet(doc, "FDR 不能用平均 V 除以平均 R 替代，必须先逐次计算 FDP，再取平均。")

add_heading(doc, "任务 4 真实表达数据的证据链", 1)
add_heading(doc, "C1 完整发现家族", 2)
add_body(doc, "家族大小 m=7,129；Bonferroni 对应的原始 p 值阈值为 7.014×10^-6。三种发现数不同不是计算错误，而是因为它们控制的错误目标不同。真实数据未知哪些零假设为真，不能直接计算真实 V、FDP 或检出力。")
add_table(doc, ["方法", "发现数", "可支持的主张", "仍不能说明"], [
    ["raw p≤0.05", "1,694", "存在大量未经校正的差异线索", "这些线索全部真实或有生物学意义"],
    ["Bonferroni≤0.05", "26", "严格 FWER 控制下仍有差异证据", "已证明因果关系或临床价值"],
    ["BH≤0.05", "535", "可形成待验证候选集合", "每个探针各自都为真"],
], widths=[Cm(3.2), Cm(2.0), Cm(6.2), Cm(5.3)], font_size=8.7)

add_heading(doc, "C2 选择性报告为何不可靠", 2)
add_body(doc, "以 U22376_cds2_s_at 为例，raw p 为 8.389×10^-9，完整 7,129 项家族的 BH adjusted p 为 5.980×10^-5。若错误地先挑 raw p 最小的 20 个探针再校正，BH adjusted p 会变成约 1.678×10^-7。后一数值更小只是因为事后缩小了家族，并不表示证据增强。")

add_heading(doc, "C3 候选锁定与 C4 留出验证", 2)
add_table(doc, ["X59417_at 的证据", "结果"], [
    ["训练样本量 AML / ALL", "11 / 27"],
    ["训练均值差 AML−ALL", "-3223.189"],
    ["训练 95% Welch CI", "[-4187.524, -2258.853]"],
    ["Cohen d", "-1.636"],
    ["raw p / Bonferroni / BH", "9.822×10^-8 / 7.002×10^-4 / 3.501×10^-4"],
    ["test 均值差 AML−ALL", "-2887.307，方向一致"],
    ["test 候选家族 Bonferroni p", "1.547×10^-4，通过预定验证判据"],
], widths=[Cm(7.0), Cm(9.7)], font_size=9.0)
add_body(doc, "按预先规定的规则锁定 10 个候选后，7 个在留出部分满足方向一致且候选家族 Bonferroni≤0.05。均值差为负表示 AML 的平均表达低于 ALL；该差异是原表达尺度上的均值差，不是表达倍数变化。逐项 95% CI 不控制整个家族，也未校正筛选造成的选择偏倚。")

add_heading(doc, "退出卡与概念短答", 1)
add_table(doc, ["概念", "完成回答"], [
    ["p-value", "在零假设和统计模型成立时，观察到当前或更极端结果的概率；不是零假设为真的概率，也不是效应大小。"],
    ["adjusted p-value", "考虑完整检验家族后的显著性量；解释依赖家族定义、校正方法及其适用条件。"],
    ["FWER 与 FDR", "FWER 是至少出现一次假发现的概率；FDR 是发现集合中假发现比例的期望。"],
    ["BH adjusted p 与 q-value", "BH adjusted p 不是单项真值概率；本作业未计算需要估计真零比例的 Storey q-value。"],
    ["下一步证据", "效应大小、置信区间、独立队列复现、探针注释、机制研究和临床相关性评价。"],
], widths=[Cm(4.0), Cm(12.7)], font_size=9.2)

add_heading(doc, "主张 证据 推理 边界", 1)
add_body(doc, "X59417_at 在训练集经 BH 校正后显著，留出集差值仍为负且方向一致，候选家族 Bonferroni p=1.547×10^-4。因此它值得进一步验证。test 仍来自同一历史研究，不是外部独立队列；探针相关性、批次和未测混杂也未被完全排除，故不能据此证明机制、因果或临床用途。")

add_body(doc, "运行记录：种子 42；每个模拟情境 1,000 次重复；阈值 0.05；完整家族校正和预先规定的留出验证规则。结构化结果保存于 .tmp/multiple-test/student-results/course-analysis.json。")

doc.core_properties.title = "多重检验校正的证据评估"
doc.core_properties.subject = "AML 与 ALL 表达差异分析 完成版学生工作单"
doc.core_properties.author = ""
doc.save(OUT)
print(OUT)
