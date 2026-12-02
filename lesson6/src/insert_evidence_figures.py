from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "5-多重检验.docx"
OUTPUT = ROOT / "5-多重检验-图表扩展.docx"
FIGURES = ROOT / ".tmp" / "journal-figures"


def find_paragraph(doc, starts_with):
    match = next((p for p in doc.paragraphs if p.text.startswith(starts_with)), None)
    if match is None:
        raise ValueError(f"Paragraph not found: {starts_with}")
    return match


def set_bilingual_font(run, size, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "宋体")


def move_after(paragraph, anchor):
    anchor._p.addnext(paragraph._p)
    return paragraph


def insert_figure(doc, anchor, image_path, alt_text, caption_text):
    image_p = doc.add_paragraph()
    image_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_p.paragraph_format.space_before = Pt(4)
    image_p.paragraph_format.space_after = Pt(2)
    pic = image_p.add_run().add_picture(str(image_path), width=Cm(16.7))
    pic._inline.docPr.set("descr", alt_text)
    pic._inline.docPr.set("title", alt_text)
    move_after(image_p, anchor)

    caption_p = doc.add_paragraph()
    caption_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption_p.paragraph_format.space_before = Pt(2)
    caption_p.paragraph_format.space_after = Pt(4)
    set_bilingual_font(caption_p.add_run(caption_text), 9, bold=True)
    move_after(caption_p, image_p)
    return caption_p


doc = Document(SOURCE)

# Each figure follows the paragraph that introduces the question it visualizes,
# before the section note that defines the corresponding statistical boundary.
anchor = find_paragraph(doc, "与第2部分的模拟一致")
insert_figure(
    doc,
    anchor,
    FIGURES / "figure-2-discovery-landscape.png",
    "图2。发现集完整检验家族的效应、显著性和不同校正规则下的发现数量。",
    "图 2  发现集完整检验家族中的效应、显著性及发现数量。A，discovery.csv：7,129 个探针按 AML−ALL 均值差和 −log10 raw p 值绘制；灰、青、深蓝和橙分别表示 BH 非显著、BH 显著、Bonferroni 显著及预先锁定的 10 个候选，虚线表示 raw p=0.05。B，同一完整家族下 raw、BH 与 Bonferroni 的发现数分别为 1,694、535 和 26。",
)

anchor = find_paragraph(doc, "这一比较不否定表4中探针的排序价值")
insert_figure(
    doc,
    anchor,
    FIGURES / "figure-3-selection-bias.png",
    "图3。原始 p 值最小的20个探针，在完整7,129项家族与事后20项家族下的校正后 p 值比较。",
    "图 3  事后缩小检验家族造成的校正差异。selection-bias.csv 中原始 p 值最小的 20 个探针按排序位置展示；每条连线连接完整 7,129 项家族的校正后 p 值（实心蓝点）与事后仅按 20 项校正的数值（空心橙点）。A，Bonferroni；B，BH。纵轴为 −log10 adjusted p，位置越高表示表面上的校正后证据越强。",
)

anchor = find_paragraph(doc, "“7/10通过”是本次锁定候选的验证结果")
insert_figure(
    doc,
    anchor,
    FIGURES / "figure-4-holdout-effects.png",
    "图4。10个预先锁定候选在发现集和留出集中的AML减ALL均值差，留出集同时显示95%置信区间和验证结果。",
    "图 4  锁定候选在发现集与留出集中的效应证据。replication.csv 中 10 个候选按留出集 AML−ALL 均值差排列。A，发现集均值差；B，留出集均值差及逐项 95% Welch 置信区间。虚线表示零差异；深蓝表示同时满足候选家族 Bonferroni 校正与方向一致的验证判据，灰色表示未满足该判据。",
)

doc.save(OUTPUT)
print(OUTPUT)
