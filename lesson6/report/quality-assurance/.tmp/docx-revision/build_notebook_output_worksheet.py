from __future__ import annotations

from pathlib import Path

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(r"C:\Users\wrz\Desktop\AI人工智能应用\6. multiple-test")
OUT = ROOT / "multiple-test-student-worksheet.docx"
RESULTS = ROOT / ".tmp" / "multiple-test" / "student-results" / "session-01"
FIGURE = ROOT / ".tmp" / "docx-revision" / "figure-1-abc-notebook-output.png"

BLACK = "000000"
GREY = "5D5D5D"
LIGHT_GREY = "F2F2F2"
GRID = "BFBFBF"
TEAL = (40, 127, 142)
BLUE = (38, 89, 132)
ORANGE = (185, 105, 55)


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


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    e = OxmlElement("w:shd")
    e.set(qn("w:fill"), fill)
    tc_pr.append(e)


def borders(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    node = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), GRID)
        node.append(el)
    tc_pr.append(node)


def set_cell(cell, value, bold=False, size=8.5, header=False):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    borders(cell)
    if header:
        shade(cell, LIGHT_GREY)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    r = p.add_run(str(value))
    font(r, size=size, bold=bold)


def add_table(doc, headers, rows, widths=None, size=8.2):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"
    for j, header in enumerate(headers):
        set_cell(t.rows[0].cells[j], header, bold=True, size=size, header=True)
    header_pr = t.rows[0]._tr.get_or_add_trPr()
    repeat_header = OxmlElement("w:tblHeader")
    repeat_header.set(qn("w:val"), "true")
    header_pr.append(repeat_header)
    for row in rows:
        cells = t.add_row().cells
        for j, value in enumerate(row):
            set_cell(cells[j], value, size=size)
    if widths:
        for row in t.rows:
            for cell, width in zip(row.cells, widths):
                cell.width = width
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return t


def paragraph(doc, text="", size=10.5, after=4, italic=False, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    font(r, size=size, italic=italic)
    return p


def heading(doc, text, level):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.space_before = Pt(9 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    font(r, size=14 if level == 1 else 11.5, bold=True)
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    font(r, size=9, bold=True)
    return p


def note(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.02
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run("注：")
    font(r, size=8.5, bold=True)
    r = p.add_run(text)
    font(r, size=8.5)
    return p


def sci(x, digits=3):
    if pd.isna(x):
        return "—"
    x = float(x)
    if x == 0:
        return "0"
    if abs(x) < 0.001 or abs(x) >= 10000:
        return f"{x:.{digits}e}"
    return f"{x:.{digits}f}"


def make_signal_panel(signal):
    width, height = 820, 420
    im = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(im)
    font_path = r"C:\Windows\Fonts\arial.ttf"
    f_title = ImageFont.truetype(font_path, 23)
    f_label = ImageFont.truetype(font_path, 17)
    f_tick = ImageFont.truetype(font_path, 14)
    d.text((66, 20), "Signal simulations: power and FDR", fill="black", font=f_title)
    left, right, top, bottom = 75, 770, 80, 350
    d.line((left, top, left, bottom), fill="black", width=2)
    d.line((left, bottom, right, bottom), fill="black", width=2)
    for tick in [0, .25, .5, .75, 1.0]:
        y = bottom - (bottom-top)*tick
        d.line((left, y, right, y), fill=(220,220,220), width=1)
        d.text((35, y-8), f"{tick:.2f}", fill="black", font=f_tick)
    categories = [("δ=1.0", "raw"), ("δ=1.0", "bonferroni"), ("δ=1.0", "bh"),
                  ("δ=0.5", "raw"), ("δ=0.5", "bonferroni"), ("δ=0.5", "bh")]
    by_key = {(r.scenario, r.method): r for r in signal.itertuples()}
    centers = [135, 245, 355, 490, 600, 710]
    barw = 28
    for idx, ((scenario, method), x) in enumerate(zip(categories, centers)):
        row = by_key[("signal_1.0" if scenario == "δ=1.0" else "signal_0.5", method)]
        vals = [(row.mean_power, BLUE), (row.FDR_estimate, ORANGE)]
        for offset, (value, color) in zip((-17, 17), vals):
            y = bottom - (bottom-top)*float(value)
            d.rectangle((x+offset-barw/2, y, x+offset+barw/2, bottom), fill=color)
        label = "Bonf." if method == "bonferroni" else method.upper() if method == "bh" else "Raw"
        d.text((x-21, bottom+8), label, fill="black", font=f_tick)
        if idx in (0, 3):
            d.text((x-30, bottom+30), scenario, fill="black", font=f_tick)
    d.rectangle((530, 42, 546, 58), fill=BLUE)
    d.text((552, 40), "Mean power", fill="black", font=f_label)
    d.rectangle((660, 42, 676, 58), fill=ORANGE)
    d.text((682, 40), "Estimated FDR", fill="black", font=f_label)
    return im


def main_figure(signal):
    a = Image.open(RESULTS / "all-null-variation.png").convert("RGB")
    b = Image.open(RESULTS / "discovery-p-values.png").convert("RGB")
    a = a.resize((1640, 448), Image.Resampling.LANCZOS)
    b = b.resize((800, 400), Image.Resampling.LANCZOS)
    c = make_signal_panel(signal).resize((800, 400), Image.Resampling.LANCZOS)
    canvas = Image.new("RGB", (1700, 945), "white")
    canvas.paste(a, (30, 35))
    canvas.paste(b, (45, 525))
    canvas.paste(c, (855, 525))
    d = ImageDraw.Draw(canvas)
    f = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", 27)
    for label, xy in [("A", (42, 45)), ("B", (57, 535)), ("C", (867, 535))]:
        d.rectangle((xy[0], xy[1], xy[0]+43, xy[1]+38), fill="black")
        d.text((xy[0]+10, xy[1]+3), label, fill="white", font=f)
    canvas.save(FIGURE, quality=95)


def figure(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    pic = r.add_picture(str(FIGURE), width=Cm(16.7))
    alt = "主图1。A为全零效应模拟中不同校正方法的每次重复发现数分布；B为发现集全部探针的原始p值分布；C为含信号模拟中平均检出力与估计FDR。"
    pic._inline.docPr.set("descr", alt)
    pic._inline.docPr.set("title", alt)


def main():
    null = pd.read_csv(RESULTS / "simulation-all-null.csv")
    signal = pd.read_csv(RESULTS / "signal-summary.csv")
    discovery = pd.read_csv(RESULTS / "discovery.csv")
    selection = pd.read_csv(RESULTS / "selection-bias.csv")
    locked = pd.read_csv(RESULTS / "locked-candidates.csv")
    replication = pd.read_csv(RESULTS / "replication.csv")
    main_figure(signal)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.75)
    sec.header_distance = Cm(.7)
    header = sec.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = header.add_run("多重检验校正的证据评估")
    font(r, size=8.5, color=GREY)

    styles = doc.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("多重检验校正的证据评估")
    font(r, size=18, bold=True)
    paragraph(doc, "Golub 白血病表达数据的模拟、发现与留出验证工作单", size=10.5, after=8, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4)
    r=p.add_run("摘要  "); font(r, size=10.5, bold=True)
    r=p.add_run("目的：在同一研究中区分单项显著性与多重检验校正后的证据。方法：以固定随机种子进行 1,000 次模拟；在训练集对 7,129 个探针实施双侧 Welch 检验，并将预先锁定的 10 个候选在留出集中验证。结果：未校正检验在全零情境的家族错误率为 1.000；含信号情境中 BH 的估计 FDR 约为 0.045–0.046。真实发现集中，raw、Bonferroni 与 BH 的发现数分别为 1,694、26 与 535；10 个锁定候选中 7 个通过留出集 Bonferroni 验证。结论：完整检验家族与候选锁定规则必须先于结果选择而确定。")
    font(r, size=10.5)
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(7)
    r=p.add_run("关键词  "); font(r, size=9.5, bold=True)
    r=p.add_run("多重检验；Benjamini–Hochberg；Bonferroni；家族错误率；假发现率；留出验证")
    font(r, size=9.5)

    heading(doc, "1 结果来源与预先设定方案", 1)
    paragraph(doc, "本工作单整理自 notebooks/multiple-test-lab.ipynb 的 session-01 运行结果包。主图 1A、1B 直接采用该 Notebook 保存的 PNG 输出；主图 1C 仅以其 signal-summary.csv 中的原始结果做统一版式呈现。训练集包含 AML 11 例、ALL 27 例；留出集包含 AML 14 例、ALL 20 例。发现家族预先定义为全部 7,129 个探针，候选验证家族预先锁定为 10 个探针。")

    heading(doc, "2 模拟结果：错误控制与检出力", 1)
    heading(doc, "2.1 全零效应模拟", 2)
    run0 = null[null.run.eq(0)].set_index("method")
    var = null.groupby("method", sort=False).R.agg(mean_R="mean", sd_R="std", p05=lambda x:x.quantile(.05), p95=lambda x:x.quantile(.95))
    sim0 = null.groupby("method", sort=False).agg(FWER=("any_false","mean"), FDR=("FDP","mean"))
    rows=[]
    for method in ["raw","bonferroni","bh"]:
        x=run0.loc[method]; v=var.loc[method]; s=sim0.loc[method]
        rows.append([method, int(x.R), int(x.V), f"{x.FDP:.3f}", f"{v.mean_R:.3f} ± {v.sd_R:.3f}", f"{v.p05:.0f}–{v.p95:.0f}", f"{s.FWER:.3f}", f"{s.FDR:.3f}"])
    caption(doc, "表 1  全零效应模拟的单次结果与 1,000 次重复汇总")
    add_table(doc, ["方法","run 0: R","run 0: V","run 0: FDP","平均 R ± SD","R 的 5%–95%分位","FWER","FDR"], rows, size=7.5)
    note(doc, "全零效应时 R 均为错误发现，故 V=R；power 未定义，不应记作 0。")

    heading(doc, "2.2 含信号模拟", 2)
    rows=[]
    for scenario, label in [("signal_1.0","δ=1.0"),("signal_0.5","δ=0.5")]:
        for method in ["raw","bonferroni","bh"]:
            x=signal[(signal.scenario==scenario)&(signal.method==method)].iloc[0]
            rows.append([label,method,int(x.repeats),f"{x.mean_R:.3f}",f"{x.mean_V:.3f}",f"{x.FWER_estimate:.3f}",f"{x.FDR_estimate:.3f}",f"{x.mean_power:.3f}"])
    caption(doc, "表 2  含 100 个真实信号的模拟汇总（每个情境 1,000 次）")
    add_table(doc, ["情境","方法","重复","平均 R","平均 V","FWER","FDR","平均检出力"], rows, size=7.7)
    note(doc, "每个情境的前 100 个检验项具有非零均值偏移；FDR 为各次 FDP 的平均值。")

    heading(doc, "3 真实数据的发现、选择与留出验证", 1)
    heading(doc, "3.1 发现集的检验家族", 2)
    counts = {m:int((discovery[m] <= .05).sum()) for m in ["raw","bonferroni","bh"]}
    caption(doc, "表 3  发现集的数据组成与多重检验发现数")
    add_table(doc, ["数据部分","AML","ALL","探针数","raw 发现","Bonferroni 发现","BH 发现","Bonferroni 原始 p 阈值"], [["训练集",11,27,7129,counts['raw'],counts['bonferroni'],counts['bh'],sci(.05/7129,3)]], size=7.7)
    note(doc, "发现集针对全部 7,129 个探针进行 Welch 双侧检验；真实数据未知 V，不能从发现数直接推断真实发现数。")

    figure(doc)
    caption(doc, "主图 1  Notebook 运行产物与统一呈现的模拟结果。A，all-null-variation.png：全零效应下每次重复的发现数分布，raw 方法会在每次重复中产生大量错误发现，Bonferroni 与 BH 通常为 0 或 1。B，discovery-p-values.png：训练集全部 7,129 个探针的原始 p 值分布。C，signal-summary.csv：含 100 个信号时 δ=1.0 与 δ=0.5 的平均检出力（蓝）和估计 FDR（橙）；该面板仅统一视觉样式，未改变 Notebook 输出数值。")
    note(doc, "A 与 B 为 Notebook 在 session-01 中直接写出的图像文件；C 由同次运行写出的 signal-summary.csv 重排。")

    heading(doc, "3.2 事后缩小检验家族的偏差", 2)
    sel_rows=[]
    for x in selection.itertuples():
        sel_rows.append([x.probe,sci(x.raw,3),sci(x.bonferroni,3),sci(x.bh,3),sci(x.WRONG_bh_after_selecting_top20,3),sci(x.WRONG_bonf_after_selecting_top20,3)])
    caption(doc, "表 4  原始 p 值最小的 20 个探针：完整家族校正与错误的事后校正")
    add_table(doc, ["探针","raw p","Bonferroni（7,129）","BH（7,129）","错误：BH（先选20）","错误：Bonf.（先选20）"], sel_rows, size=6.5)
    note(doc, "后两列仅用于说明选择偏差，不能作为正式校正结果；选择前并未将家族限定为这 20 个探针。")

    heading(doc, "3.3 候选锁定与留出集验证", 2)
    cand = discovery.merge(locked, on="probe", how="inner", validate="one_to_one").sort_values("raw")
    crows=[]
    for x in cand.itertuples():
        crows.append([x.probe, f"{x.delta_AML_minus_ALL:.1f}", f"[{x.ci95_low:.1f}, {x.ci95_high:.1f}]", f"{x.cohen_d:.2f}", sci(x.raw,3),sci(x.bh,3)])
    caption(doc, "表 5  预先锁定的 10 个候选在发现集的效应与校正后证据")
    add_table(doc, ["探针","AML−ALL 均值差","95% CI","Cohen's d","raw p","BH adjusted p"], crows, size=7.1)
    note(doc, "locked-candidates.csv 记录的 probe 与 discovery_delta 与本表的 10 行一一对应；排序规则为发现集 BH≤0.05 后，按 raw p 与 probe 排序取前 10 个。")

    rrows=[]
    for x in replication.sort_values("raw").itertuples():
        rrows.append([x.probe,f"{x.discovery_delta:.1f}",f"{x.delta_AML_minus_ALL:.1f}",f"[{x.ci95_low:.1f}, {x.ci95_high:.1f}]",sci(x.bonferroni,3),"一致" if x.same_direction else "不一致","是" if x.replicated else "否"])
    caption(doc, "表 6  留出集对锁定候选的验证结果")
    add_table(doc, ["探针","发现集 Δ","留出集 Δ","留出集 95% CI","候选集 Bonf. p","方向","通过验证"], rrows, size=7.0)
    note(doc, "留出验证在 10 个预先锁定候选组成的家族内使用 Bonferroni 校正；7/10 个候选同时满足校正后 p≤0.05 与方向一致。")

    heading(doc, "4 解释与报告边界", 1)
    paragraph(doc, "从结果看，未校正 p 值在全零模拟中不能控制家族错误率；Bonferroni 控制最严格，代价是检出力明显下降；BH 在含信号情境中维持约 0.05 的估计 FDR，并保留更多发现。真实数据中，训练集的发现与留出集验证支持 7 个锁定候选，但留出集仍来自同一历史研究。结果支持差异表达的统计证据，不构成因果、生物学机制或临床效用的证明。")
    paragraph(doc, "报告时应明确检验家族、样本拆分、校正方法、候选锁定规则、效应方向及验证准则。任何在查看 p 值后缩小家族的做法，都会给出过于乐观的校正后 p 值。", size=9.5, after=0)

    doc.core_properties.title = "多重检验校正的证据评估"
    doc.core_properties.subject = "基于 multiple-test-lab.ipynb 实际运行产物的工作单"
    doc.core_properties.author = ""
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
