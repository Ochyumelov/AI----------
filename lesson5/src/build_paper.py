import json
import csv
import random
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Cm, Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).parent
OUT = ROOT / '心脏病证据与最大运动心率的关联 投稿排版校对版.docx'
r = json.loads((ROOT / 'analysis-results.json').read_text(encoding='utf-8'))
with (ROOT / 'data' / 'heart-disease-hypothesis.csv').open(encoding='utf-8-sig', newline='') as f:
    DATA = list(csv.DictReader(f))

FIG1 = ROOT / 'figure1_distribution.png'
FIG2 = ROOT / 'figure2_effect_estimates.png'

def fmt(x, n=2): return f'{x:.{n}f}'
def set_cell_margins(cell, top=90, start=110, bottom=90, end=110):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr(); mar = tcPr.first_child_found_in('w:tcMar')
    if mar is None: mar = OxmlElement('w:tcMar'); tcPr.append(mar)
    for side, val in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node = mar.find(qn(f'w:{side}'))
        if node is None: node = OxmlElement(f'w:{side}'); mar.append(node)
        node.set(qn('w:w'), str(val)); node.set(qn('w:type'),'dxa')
def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr(); elm = OxmlElement('w:tblHeader'); elm.set(qn('w:val'), 'true'); trPr.append(elm)
def set_cell_text(cell, text, bold=False, size=9, align=WD_ALIGN_PARAGRAPH.CENTER, color=None):
    cell.text = ''
    p = cell.paragraphs[0]; p.alignment=align; p.paragraph_format.space_after=Pt(0); p.paragraph_format.space_before=Pt(0)
    run=p.add_run(str(text)); run.bold=bold; run.font.size=Pt(size); run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun')
    if color: run.font.color.rgb=RGBColor(*color)
    cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; set_cell_margins(cell)
def set_table_rules(table):
    tblPr=table._tbl.tblPr
    borders=tblPr.first_child_found_in('w:tblBorders')
    if borders is None: borders=OxmlElement('w:tblBorders'); tblPr.append(borders)
    for edge in ('top','bottom'):
        el=OxmlElement(f'w:{edge}'); el.set(qn('w:val'),'single'); el.set(qn('w:sz'),'10'); el.set(qn('w:space'),'0'); el.set(qn('w:color'),'222222'); borders.append(el)
    for edge in ('left','right','insideV','insideH'):
        el=OxmlElement(f'w:{edge}'); el.set(qn('w:val'),'nil'); borders.append(el)
def add_table(doc, headers, rows, widths=None):
    table=doc.add_table(rows=1, cols=len(headers)); table.alignment=WD_TABLE_ALIGNMENT.CENTER; table.style='Table Grid'
    table.autofit=False
    set_table_rules(table)
    hdr=table.rows[0]; set_repeat_table_header(hdr)
    for i,h in enumerate(headers):
        set_cell_text(hdr.cells[i],h,True,8.5)
        if widths: hdr.cells[i].width=Cm(widths[i])
        tcPr=hdr.cells[i]._tc.get_or_add_tcPr(); cb=OxmlElement('w:tcBorders'); edge=OxmlElement('w:bottom'); edge.set(qn('w:val'),'single'); edge.set(qn('w:sz'),'6'); edge.set(qn('w:color'),'222222'); cb.append(edge); tcPr.append(cb)
    for ri,row in enumerate(rows):
        cells=table.add_row().cells
        for i,v in enumerate(row):
            align=WD_ALIGN_PARAGRAPH.LEFT if i==0 and len(str(v))>12 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell_text(cells[i],v,False,8.5,align)
            if widths: cells[i].width=Cm(widths[i])
    return table
def add_caption(doc, text):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(5); p.paragraph_format.space_after=Pt(3); p.paragraph_format.keep_with_next=True
    text = text.replace('图 1 ', '图 1. ', 1).replace('图 2 ', '图 2. ', 1) if text.startswith('图 ') else text
    run=p.add_run(text); run.bold=True; run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); run.font.size=Pt(9)
def add_note(doc, text):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(7); p.paragraph_format.line_spacing=1.1; p.paragraph_format.keep_together=True
    run=p.add_run('注：'+text); run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); run.font.size=Pt(8.5)
def add_figure(doc, path, label, caption, note):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(3); p.paragraph_format.space_after=Pt(0); p.paragraph_format.keep_with_next=True
    p.add_run().add_picture(str(path),width=Inches(3.05))
    cp=doc.add_paragraph(); cp.alignment=WD_ALIGN_PARAGRAPH.CENTER; cp.paragraph_format.space_before=Pt(2); cp.paragraph_format.space_after=Pt(1); cp.paragraph_format.keep_with_next=True
    a=cp.add_run(label+'. '); a.bold=True; b=cp.add_run(caption)
    for run in (a,b): run.font.name='Microsoft YaHei'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); run.font.size=Pt(9)
    add_note(doc,note)
def set_columns(section, count, space=360):
    sectPr=section._sectPr
    cols=sectPr.first_child_found_in('w:cols')
    if cols is None:
        cols=OxmlElement('w:cols'); sectPr.append(cols)
    cols.set(qn('w:num'),str(count)); cols.set(qn('w:space'),str(space))
def start_full_width_block(doc):
    section=doc.add_section(WD_SECTION.CONTINUOUS)
    section.page_width=Cm(21); section.page_height=Cm(29.7)
    section.top_margin=Cm(1.75); section.bottom_margin=Cm(1.75); section.left_margin=Cm(1.8); section.right_margin=Cm(1.8)
    set_columns(section,1)
def end_full_width_block(doc):
    section=doc.add_section(WD_SECTION.CONTINUOUS)
    section.page_width=Cm(21); section.page_height=Cm(29.7)
    section.top_margin=Cm(1.75); section.bottom_margin=Cm(1.75); section.left_margin=Cm(1.8); section.right_margin=Cm(1.8)
    set_columns(section,2,360)
def add_full_width_figure(doc, path, label, caption, note):
    # Switch to a full-width continuous section so figures sit near the
    # relevant text instead of forcing an otherwise empty page.
    section=doc.add_section(WD_SECTION.CONTINUOUS)
    section.page_width=Cm(21); section.page_height=Cm(29.7)
    section.top_margin=Cm(1.75); section.bottom_margin=Cm(1.75); section.left_margin=Cm(1.8); section.right_margin=Cm(1.8)
    set_columns(section,1)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(12); p.paragraph_format.space_after=Pt(5); p.paragraph_format.keep_with_next=True
    p.add_run().add_picture(str(path),width=Inches(6.75))
    cp=doc.add_paragraph(); cp.alignment=WD_ALIGN_PARAGRAPH.LEFT; cp.paragraph_format.space_before=Pt(4); cp.paragraph_format.space_after=Pt(2); cp.paragraph_format.keep_with_next=True
    a=cp.add_run(label+'. '); a.bold=True; b=cp.add_run(caption)
    for run in (a,b): run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); run.font.size=Pt(9)
    add_note(doc,note)
    section=doc.add_section(WD_SECTION.CONTINUOUS)
    section.page_width=Cm(21); section.page_height=Cm(29.7)
    section.top_margin=Cm(1.75); section.bottom_margin=Cm(1.75); section.left_margin=Cm(1.8); section.right_margin=Cm(1.8)
    set_columns(section,2,360)
def font(size, bold=False):
    base=Path('C:/Windows/Fonts')
    candidates=['msyhbd.ttc','msyh.ttc'] if bold else ['msyh.ttc','msyhbd.ttc']
    for name in candidates:
        if (base/name).exists(): return ImageFont.truetype(str(base/name),size)
    return ImageFont.load_default()
def make_figures():
    blue=(38,111,155); orange=(202,111,53); green=(60,130,98); gray=(98,106,112); pale=(222,228,231); ink=(35,40,44)
    # Distribution plot: all observed records with a box summary and mean marker.
    W,H=1800,660; im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)
    left,right,top,bottom=330,1640,40,520; xmin,xmax=60,210
    def sx(v): return left+(v-xmin)/(xmax-xmin)*(right-left)
    for v in range(60,211,25):
        x=sx(v); d.line((x,top,x,bottom),fill=pale,width=2); d.text((x,bottom+16),str(v),font=font(27),fill=gray,anchor='mt')
    d.line((left,bottom,right,bottom),fill=ink,width=3)
    d.text(((left+right)/2,585),'最大运动心率（次/分钟）',font=font(31),fill=ink,anchor='mt')
    groups=[('无病证据组',0,blue,185),('心脏病证据组',1,orange,385)]
    random.seed(2026)
    for label,g,color,y in groups:
        vals=[float(row['thalach']) for row in DATA if row['thalach'] and row['disease']==str(g)]
        vals.sort(); n=len(vals)
        def q(p):
            pos=(n-1)*p; lo=int(pos); hi=min(lo+1,n-1); return vals[lo]+(vals[hi]-vals[lo])*(pos-lo)
        q1,med,q3=q(.25),q(.5),q(.75); mean=sum(vals)/n
        d.text((left-30,y),label,font=font(29,True),fill=ink,anchor='rm'); d.text((left-30,y+42),f'n = {n}',font=font(24),fill=gray,anchor='rm')
        for v in vals:
            py=y+random.randint(-55,55); d.ellipse((sx(v)-5,py-5,sx(v)+5,py+5),fill=color)
        d.line((sx(min(vals)),y,sx(max(vals)),y),fill=ink,width=3)
        d.line((sx(min(vals)),y-20,sx(min(vals)),y+20),fill=ink,width=3); d.line((sx(max(vals)),y-20,sx(max(vals)),y+20),fill=ink,width=3)
        d.rectangle((sx(q1),y-40,sx(q3),y+40),outline=color,width=5)
        d.line((sx(med),y-40,sx(med),y+40),fill=ink,width=4)
        d.polygon([(sx(mean),y-14),(sx(mean)+14,y),(sx(mean),y+14),(sx(mean)-14,y)],fill=green,outline='white')
    im.save(FIG1,dpi=(300,300),optimize=True)

    # Forest plot of the two prespecified levels of adjustment.
    W,H=1800,600; im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)
    left,right,top,bottom=600,1620,50,430; xmin,xmax=-28,4
    def sx(v): return left+(v-xmin)/(xmax-xmin)*(right-left)
    for v in [-25,-20,-15,-10,-5,0]:
        x=sx(v); d.line((x,top,x,bottom),fill=(198,80,62) if v==0 else pale,width=3 if v==0 else 2)
        d.text((x,bottom+12),str(v),font=font(27),fill=gray,anchor='mt')
    d.line((left,bottom,right,bottom),fill=ink,width=3)
    rows=[('未调整（Welch t 检验）',r['welch']['diff'],r['welch']['ci'],blue,165),('调整年龄、性别和中心',r['adjusted']['beta'],r['adjusted']['ci'],orange,330)]
    for label,estimate,ci,color,y in rows:
        d.text((left-28,y),label,font=font(29,True),fill=ink,anchor='rm')
        d.line((sx(ci[0]),y,sx(ci[1]),y),fill=color,width=9)
        d.line((sx(ci[0]),y-19,sx(ci[0]),y+19),fill=color,width=4); d.line((sx(ci[1]),y-19,sx(ci[1]),y+19),fill=color,width=4)
        d.ellipse((sx(estimate)-14,y-14,sx(estimate)+14,y+14),fill=color,outline='white',width=3)
        d.text((left+12,y-35),f'{estimate:.2f} [{ci[0]:.2f}, {ci[1]:.2f}]',font=font(24),fill=ink,anchor='ls')
    d.text(((left+right)/2,525),'均值差（次/分钟）；负值表示疾病证据组均值较低',font=font(25),fill=ink,anchor='mt')
    im.save(FIG2,dpi=(300,300),optimize=True)
def add_heading(doc, text, level=1):
    p=doc.add_paragraph(style=f'Heading {level}'); p.paragraph_format.keep_with_next=True
    run=p.add_run(text); run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimHei'); run.font.color.rgb=RGBColor(0,0,0)
    return p
def add_body(doc, text, indent=True):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.line_spacing=1.2; p.paragraph_format.space_after=Pt(3)
    if indent: p.paragraph_format.first_line_indent=Cm(0.74)
    run=p.add_run(text); run.font.name='Times New Roman'; run._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); run.font.size=Pt(10.5)
    return p
def add_label_body(doc, label, text):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.line_spacing=1.2; p.paragraph_format.space_after=Pt(2)
    a=p.add_run(label); a.bold=True; a.font.name='Times New Roman'; a._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); a.font.size=Pt(10.5)
    b=p.add_run(text); b.font.name='Times New Roman'; b._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); b.font.size=Pt(10.5)
    return p

make_figures()
doc=Document()
sec=doc.sections[0]; sec.page_width=Cm(21); sec.page_height=Cm(29.7); sec.top_margin=Cm(1.75); sec.bottom_margin=Cm(1.75); sec.left_margin=Cm(1.8); sec.right_margin=Cm(1.8)
# Journal opening: title block and abstract run at full page width; the article
# body begins below in two columns.
set_columns(sec,1)
styles=doc.styles
styles['Normal'].font.name='Times New Roman'; styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); styles['Normal'].font.size=Pt(10.5)
for name, size in [('Title',18),('Heading 1',14),('Heading 2',11.5)]:
    st=styles[name]; st.font.name='Times New Roman'; st._element.rPr.rFonts.set(qn('w:eastAsia'),'SimHei'); st.font.size=Pt(size); st.font.bold=True; st.font.color.rgb=RGBColor(0,0,0)
    st.paragraph_format.space_before=Pt(10); st.paragraph_format.space_after=Pt(5)
title_ppr=styles['Title']._element.pPr
if title_ppr is not None:
    title_border=title_ppr.find(qn('w:pBdr'))
    if title_border is not None: title_ppr.remove(title_border)

# Header and footer
header=sec.header.paragraphs[0]; header.alignment=WD_ALIGN_PARAGRAPH.CENTER
hr=header.add_run('心脏病证据与最大运动心率的关联'); hr.font.name='Times New Roman'; hr._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); hr.font.size=Pt(8); hr.font.color.rgb=RGBColor(90,90,90)
footer=sec.footer.paragraphs[0]; footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
fr=footer.add_run('第 '); fr.font.name='Microsoft YaHei'; fr._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); fr.font.size=Pt(8)
fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),'PAGE'); footer._p.append(fld)
fr2=footer.add_run(' 页'); fr2.font.name='Microsoft YaHei'; fr2._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); fr2.font.size=Pt(8)

p=doc.add_paragraph(style='Title'); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(18); p.paragraph_format.space_after=Pt(10)
p.add_run('心脏病证据与最大运动心率的关联').font.color.rgb=RGBColor(0,0,0)
p2=doc.add_paragraph(); p2.alignment=WD_ALIGN_PARAGRAPH.CENTER; p2.paragraph_format.space_after=Pt(16)
rr=p2.add_run('一项基于四中心观察性数据的双侧 Welch t 检验研究'); rr.bold=True; rr.font.name='Microsoft YaHei'; rr._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); rr.font.size=Pt(12)
abstract = (
    f'目的：评估心脏病证据与最大运动心率（thalach）的统计关联。方法：使用四中心心脏病教学数据。将 num>0 定义为有心脏病证据，纳入 disease 与 thalach 均完整的受试者；比较疾病证据组与无病证据组的总体平均最大运动心率。预先设定双侧 alpha=0.05，以 Welch 独立样本 t 检验为主分析，报告均值差、95% 置信区间（CI）与标准化效应量；以年龄、性别和中心为协变量作线性回归补充分析。结果：920 名原始受试者中，865 名进入主分析。疾病证据组（n=474）与无病证据组（n=391）的平均最大心率分别为 {fmt(r["groups"][1]["mean"])} 与 {fmt(r["groups"][0]["mean"])} 次/分钟。疾病证据组减无病证据组的均值差为 {fmt(r["welch"]["diff"])} 次/分钟（95% CI {fmt(r["welch"]["ci"][0])} 至 {fmt(r["welch"]["ci"][1])}；Welch t={fmt(r["welch"]["t"],3)}，p<0.001）。调整年龄、性别和中心后，差异为 {fmt(r["adjusted"]["beta"])} 次/分钟（95% CI {fmt(r["adjusted"]["ci"][0])} 至 {fmt(r["adjusted"]["ci"][1])}，p<0.001）。结论：样本内心脏病证据与较低的最大运动心率存在统计关联；该横断面、非随机比较不能证明发病因果关系或个体诊断价值。'
)
add_label_body(doc, '摘要  ', abstract)
add_label_body(doc, '关键词  ', '心脏病；最大运动心率；Welch t 检验；假设检验；混杂；观察性研究')

body=doc.add_section(WD_SECTION.CONTINUOUS)
body.page_width=Cm(21); body.page_height=Cm(29.7)
body.top_margin=Cm(1.75); body.bottom_margin=Cm(1.75); body.left_margin=Cm(1.8); body.right_margin=Cm(1.8)
set_columns(body,2,360)

add_heading(doc, '1 对问题的分析与解释')
add_heading(doc, '1.1 研究问题、分析对象与推广范围', 2)
add_body(doc, '本研究将“心脏病发病与心率的关系”落实为数据能够回答的统计问题：在本四中心教学数据中，是否有心脏病证据的受试者，其最大运动心率的总体均值是否不同？需要澄清的是，数据中的 disease 来源于既有疾病等级 num，并非随访获得的新发病例。因此，本研究考察的是横断面疾病证据状态与最大运动心率的关联，不能估计发病率、风险比或疾病发生的时间顺序。')
add_body(doc, '分析单位为单个受试者。原始数据共 920 人；主分析纳入 disease 和 thalach 均非缺失的 865 人。其余 55 人因最大心率缺失而未进入完整病例主分析，其中无病证据组缺失 20 人，疾病证据组缺失 35 人。研究样本来自 Cleveland、Hungary、Switzerland 和 VA Long Beach 四个数据来源中心。统计推断最直接适用于这些来源中心中符合相同纳入与测量条件的类似受试者；由于并非概率抽样，不能自动推广至所有国家、所有临床就诊者或一般人群。')
add_heading(doc, '1.2 比较对象、主要终点与变量类型', 2)
add_body(doc, '比较对象为 disease=1（num>0，有心脏病证据）与 disease=0（num=0，无病证据）两个互不重叠的独立组。主要终点为最大运动心率 thalach，反映运动负荷试验中达到的最高心率，单位为次/分钟。它是定量连续变量，虽然以整数记录，但数值差异和均值具有直接临床解释。主要解释变量 disease 是二分类变量。年龄为连续变量，性别为二分类变量，site 为四水平名义分类变量。')

start_full_width_block(doc)
add_caption(doc, '表 1  主要变量的定义、分析角色与解释')
add_table(doc, ['变量', '数据类型', '分析角色', '操作性定义或单位'], [
    ['thalach', '连续定量', '主要结局', '最大运动心率，次/分钟'],
    ['disease', '二分类', '主要分组变量', '1=num>0；0=num=0'],
    ['age', '连续定量', '潜在混杂因素', '年龄，岁'],
    ['sex', '二分类', '潜在混杂因素', '0=女性；1=男性'],
    ['site', '名义分类', '聚类/来源中心', '4 个数据来源中心']
], [2.2,2.0,3.1,7.5])
add_note(doc, 'thalach 为最大运动心率；disease 根据原始疾病等级 num 二分；site 为数据来源中心而非随机分配的处理组。')
end_full_width_block(doc)

add_heading(doc, '2 分析方案与假设检验选择')
add_heading(doc, '2.1 预设假设与显著性标准', 2)
add_body(doc, '在查看主要结果前，设定显著性水平 alpha=0.05，并采用双侧检验。双侧选择与研究问题“是否存在差异”一致；在观察性数据中，疾病证据组可能较高或较低，不能仅凭预期方向排除相反方向的结果。令 mu1 为疾病证据组总体平均最大运动心率，mu0 为无病证据组总体平均最大运动心率，定义均值差 Delta=mu1-mu0。')
add_label_body(doc, '原假设 H0：', 'Delta=0，即两组总体平均最大运动心率相同。')
add_label_body(doc, '备择假设 H1：', 'Delta 不等于 0，即两组总体平均最大运动心率不同。')
add_heading(doc, '2.2 为什么选择 Welch 独立样本 t 检验', 2)
add_body(doc, '本研究的结局是连续型 thalach，研究设计中有两个独立组，每名受试者仅提供一条记录，不是治疗前后配对，也不是重复测量。因此配对 t 检验不适用。研究目标参数是两组总体均值之差 Delta，而非中位数差、比例差或相关系数；Welch 独立样本 t 检验正是对该均值差进行推断的方法。选择 Welch 版本而非合并方差 t 检验，是因为其不要求两组方差相等，在方差可能不同且样本量不等时更稳健。')
add_body(doc, '该检验要求观察值在给定设计下近似独立、结局在各组内的均值推断近似有效，并要求分组和结局测量可比。两组样本量较大（391 与 474），中心极限定理使均值差的近似推断通常较稳健；两组标准差接近（23.61 与 24.02 次/分钟），未见需要放弃均值比较的明显不稳定性。最大与最小值提示应关注异常值和分布形状，但 Welch 检验对轻至中度非正态具有稳健性。中心并非随机处理组；同一中心患者的病例构成和检测流程可能相似，故主检验是未调整的总体组间比较，补充回归中将 site 作为分类固定效应，以评估中心差异对关联估计的影响。')
add_body(doc, '若数据呈现强烈偏态、极端离群且均值不再具有代表性，或独立性假设明显不成立，可采用 Mann-Whitney U 检验作为分布位置差异的敏感性分析，或采用考虑中心聚类的模型。后者检验的参数和解释与本研究的主要均值差不同，不能替代预设主分析。')

start_full_width_block(doc)
add_caption(doc, '表 2  纳入主分析受试者的最大运动心率描述性统计')
add_table(doc, ['组别', 'n', '均值 (SD)', '中位数', 'Q1 至 Q3', '范围'], [
    ['无病证据（disease=0）', r['groups'][0]['n'], f"{fmt(r['groups'][0]['mean'])} ({fmt(r['groups'][0]['sd'])})", fmt(r['groups'][0]['median'],0), f"{fmt(r['groups'][0]['q1'],1)} 至 {fmt(r['groups'][0]['q3'],1)}", f"{fmt(r['groups'][0]['min'],0)} 至 {fmt(r['groups'][0]['max'],0)}"],
    ['心脏病证据（disease=1）', r['groups'][1]['n'], f"{fmt(r['groups'][1]['mean'])} ({fmt(r['groups'][1]['sd'])})", fmt(r['groups'][1]['median'],0), f"{fmt(r['groups'][1]['q1'],1)} 至 {fmt(r['groups'][1]['q3'],1)}", f"{fmt(r['groups'][1]['min'],0)} 至 {fmt(r['groups'][1]['max'],0)}"]
], [3.8,1.0,2.5,1.5,3.0,2.5])
add_note(doc, '所有心率指标单位均为次/分钟；SD 为标准差，Q1 和 Q3 分别为第 25 与第 75 百分位数。分析样本为 disease 和 thalach 均完整者。')
end_full_width_block(doc)
add_full_width_figure(doc, FIG1, '图 1', '不同疾病证据组的最大运动心率分布', '每个散点代表 1 名受试者；箱体表示第 25 至第 75 百分位数，箱内横线表示中位数，菱形表示均值。无病证据组 n=391，疾病证据组 n=474。最大运动心率单位为次/分钟。')
add_body(doc, '如图 1 所示，疾病证据组的心率分布整体向较低值偏移；个体观测仍有较大重叠，因此该组间差异本身不能用于判断单个受试者的疾病状态。')

add_heading(doc, '3 假设检验过程与结果')
add_heading(doc, '3.1 主分析的估计与决策', 2)
add_body(doc, f'疾病证据组平均最大运动心率为 {fmt(r["groups"][1]["mean"])} 次/分钟，无病证据组为 {fmt(r["groups"][0]["mean"])} 次/分钟。以疾病证据组减无病证据组计算，未调整均值差为 {fmt(r["welch"]["diff"])} 次/分钟，标准误为 {fmt(r["welch"]["se"])}。Welch t 统计量为 {fmt(r["welch"]["t"],3)}，自由度为 {fmt(r["welch"]["df"],2)}，双侧 p<0.001。95% CI 为 {fmt(r["welch"]["ci"][0])} 至 {fmt(r["welch"]["ci"][1])} 次/分钟，未跨越 0。故在 alpha=0.05 下拒绝 H0。')
add_body(doc, f'除原始单位效应量外，标准化均值差 Cohen d 为 {fmt(r["welch"]["cohen_d"])}（绝对值约 0.86）。这说明两组差异不只是统计上可检出，也具有相对于组内离散程度的较大幅度；不过临床重要性仍应以预先指定的最小临床重要差异、受试者功能结局和测量条件为准，本数据未提供此阈值。')

start_full_width_block(doc)
add_caption(doc, '表 3  Welch 独立样本 t 检验的主要结果')
add_table(doc, ['比较与参数', '估计值', '95% CI', '检验统计量', 'p 值', 'H0 决策'], [
    ['Delta = mu1 - mu0（次/分钟）', fmt(r['welch']['diff']), f"{fmt(r['welch']['ci'][0])} 至 {fmt(r['welch']['ci'][1])}", f"t={fmt(r['welch']['t'],3)}；df={fmt(r['welch']['df'],2)}", '<0.001', '拒绝 H0'],
    ['标准化均值差 Cohen d', fmt(r['welch']['cohen_d']), '未报告', '描述性效应量', '不适用', '不适用']
], [4.0,2.0,3.3,3.2,1.6,2.0])
add_note(doc, 'Delta=mu1-mu0；mu1 和 mu0 分别为疾病证据组与无病证据组的总体均值。p 值是在 H0 及检验假设成立时，观察到当前或更极端统计量的概率，不是 H0 为真的概率。均值差单位为次/分钟；Cohen d 为无量纲标准化效应量。')
end_full_width_block(doc)
add_full_width_figure(doc, FIG2, '图 2', '未调整及调整后的最大运动心率均值差', '均值差按“疾病证据组减无病证据组”计算；未调整估计来自双侧 Welch t 检验，调整估计来自纳入年龄、性别和中心固定效应的线性回归。圆点表示均值差估计，横线表示 95% CI；竖直参考线为无差异值 0。两个模型均以次/分钟为单位，调整模型 n=865。')
add_body(doc, '图 2 显示，调整年龄、性别与中心后，均值差绝对值从 20.54 次/分钟缩小至 12.17 次/分钟，但两个估计的 95% CI 均位于 0 以下。该变化提示可测量的人口学与中心构成可能解释部分粗关联，同时仍需考虑模型未纳入的混杂因素。')

add_heading(doc, '3.2 结果的统计解释、实际意义与边界', 2)
add_body(doc, '统计上，样本提供了反对“两组总体平均最大运动心率相同”这一原假设的强证据。95% CI 的整个范围均低于 0，支持疾病证据组的平均最大运动心率较低。这里的结论是样本所支持的组间关联，不是“心率降低导致心脏病”或“心脏病必然导致心率降低”的证据。p 值很小也不说明效应必然具有临床可干预性，更不能从组均值差推出单个患者可据此被诊断。')

add_heading(doc, '4 后续混杂补充分析')
add_heading(doc, '4.1 混杂因素与补充模型', 2)
add_body(doc, '年龄可能同时影响心脏病证据状态和运动可达到的最大心率；性别也可能与病例构成、运动能力和心率分布共同相关。site 可能代理转诊来源、疾病严重程度、试验设备或检测流程。上述变量均不应仅因其单变量 p 值而决定是否调整。本研究将 age、sex 及 C(site) 同时纳入普通最小二乘线性回归：thalach = beta0 + beta1*disease + beta2*age + beta3*sex + beta4*C(site) + error。beta1 表示在年龄、性别与中心相同条件下，疾病证据组相对无病证据组的平均最大心率差。该模型是补充性、关联性分析，不会自动消除未测量混杂。')
add_body(doc, f'在 865 名完整病例中，调整后 disease 系数为 {fmt(r["adjusted"]["beta"])} 次/分钟（95% CI {fmt(r["adjusted"]["ci"][0])} 至 {fmt(r["adjusted"]["ci"][1])}，p<0.001）。其绝对值较未调整估计小，说明年龄、性别或中心构成可能解释了部分粗关联；但置信区间仍未跨越 0，方向与主分析一致。由于模型没有纳入用药、运动能力、疾病严重程度、检测协议等变量，调整后结果仍不能解释为因果效应。')

start_full_width_block(doc)
add_caption(doc, '表 4  按来源中心分层的最大运动心率描述性统计')
site_rows=[]
for site, vals in r['site_groups'].items():
    site_rows.append([site, vals[0]['n'], f"{fmt(vals[0]['mean'])} ({fmt(vals[0]['sd'])})", vals[1]['n'], f"{fmt(vals[1]['mean'])} ({fmt(vals[1]['sd'])})"])
table4=add_table(doc, ['来源中心', '无病 n', '无病均值 (SD)', '疾病 n', '疾病均值 (SD)'], site_rows, [3.4,1.5,3.4,1.5,3.4])
for row in table4.rows[:-1]:
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            paragraph.paragraph_format.keep_with_next=True
add_note(doc, '各中心行是未调整描述结果，心率单位为次/分钟；SD 为标准差。中心样本量不均衡，尤其 Switzerland 的无病证据组较小，因此该表用于展示构成差异，不用于中心内假设检验。')
end_full_width_block(doc)
start_full_width_block(doc)
add_caption(doc, '表 5  年龄、性别与中心调整后的主要关联估计')
add_table(doc, ['模型', '分析样本 n', '调整均值差 (次/分钟)', '95% CI', 'p 值'], [
    ['thalach ~ disease + age + sex + C(site)', r['adjusted']['n'], fmt(r['adjusted']['beta']), f"{fmt(r['adjusted']['ci'][0])} 至 {fmt(r['adjusted']['ci'][1])}", '<0.001']
], [6.1,1.7,2.7,3.3,1.4])
add_note(doc, '调整均值差为疾病证据组减无病证据组；模型将 site 作为四水平固定效应。仅有 4 个中心，未使用基于中心簇的稳健标准误；固定效应仅控制观测中心间平均差异，不能完全处理中心内相关或未测量混杂。')
end_full_width_block(doc)

add_heading(doc, '4.2 缺失、多重比较与稳健性限制', 2)
add_body(doc, '主分析采用完整病例。最大心率缺失比例在疾病证据组为 35/509（6.9%），在无病证据组为 20/411（4.9%）。若缺失与未观测的运动能力或疾病状态相关，完整病例比较可能产生选择偏倚。未来分析应比较有无缺失者的已观测特征，并在明确缺失机制后考虑多重插补或其他敏感性分析。')
add_body(doc, 'thalach 已在分析前指定为主要终点，因此表 3 的 alpha=0.05 不需要因寻找多个终点而调整。相反，若同时检验 20 个彼此独立且原假设均为真的指标，每个均按 0.05 判断，至少一次假阳性的概率约为 1-0.95^20=64.2%。实际指标常相关，该数值并非精确概率，但选择性只报告“显著”结果仍会夸大证据。对于共同确认性的多终点检验，可采用 Holm 或 Bonferroni 调整；探索性结果应完整报告并在独立数据中验证。')

add_heading(doc, '5 研究结论')
add_body(doc, f'在本四中心数据中，865 名最大运动心率完整的受试者显示：疾病证据组的平均最大运动心率比无病证据组低 {fmt(abs(r["welch"]["diff"]))} 次/分钟，Welch 检验 p<0.001，95% CI 为 {fmt(r["welch"]["ci"][0])} 至 {fmt(r["welch"]["ci"][1])} 次/分钟。在控制年龄、性别和来源中心的补充模型后，关联方向仍为负。该结果支持“心脏病证据状态与最大运动心率存在样本内统计关联”的表述。它不支持有关心脏病新发、病因方向、干预效果或个体诊断准确性的结论。结论的可推广范围限于与本数据来源、受试者选择和运动试验测量条件相近的人群；若要获得因果或预后证据，需要预先设计的纵向研究、充分测量混杂因素及外部验证。')

add_heading(doc, '数据说明与统计报告要点')
add_body(doc, '数据为四中心心脏病教学数据的字段子集。疾病证据定义为 num>0；每行代表一名受试者。主要分析为未调整的完整病例 Welch t 检验，补充分析为含年龄、性别和中心固定效应的线性回归。本文报告了样本量、均值、标准差、均值差、95% CI、p 值和效应量，并将统计关联与因果解释严格区分。', indent=False)

def clear_paragraph(p):
    for child in list(p._p):
        if child.tag != qn('w:pPr'):
            p._p.remove(child)
def add_border(p, edge, color='808080', size='6'):
    pPr=p._p.get_or_add_pPr(); pBdr=pPr.first_child_found_in('w:pBdr')
    if pBdr is None: pBdr=OxmlElement('w:pBdr'); pPr.append(pBdr)
    el=OxmlElement(f'w:{edge}'); el.set(qn('w:val'),'single'); el.set(qn('w:sz'),size); el.set(qn('w:space'),'4'); el.set(qn('w:color'),color); pBdr.append(el)
def configure_headers_footers(document):
    settings=document.settings._element
    even=settings.find(qn('w:evenAndOddHeaders'))
    if even is None: settings.append(OxmlElement('w:evenAndOddHeaders'))
    for section in document.sections:
        section.header_distance=Cm(0.8); section.footer_distance=Cm(0.8)
        section.header.is_linked_to_previous=False; section.even_page_header.is_linked_to_previous=False; section.footer.is_linked_to_previous=False
        odd=section.header.paragraphs[0]; clear_paragraph(odd); odd.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        ro=odd.add_run('心脏病证据与最大运动心率的关联'); ro.italic=True; ro.font.name='Times New Roman'; ro._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); ro.font.size=Pt(8); ro.font.color.rgb=RGBColor(70,70,70)
        add_border(odd,'bottom')
        evenp=section.even_page_header.paragraphs[0]; clear_paragraph(evenp); evenp.alignment=WD_ALIGN_PARAGRAPH.LEFT
        re=evenp.add_run('学生工作单'); re.italic=True; re.font.name='Times New Roman'; re._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); re.font.size=Pt(8); re.font.color.rgb=RGBColor(70,70,70)
        add_border(evenp,'bottom')
        foot=section.footer.paragraphs[0]; clear_paragraph(foot); foot.alignment=WD_ALIGN_PARAGRAPH.CENTER
        rf=foot.add_run(); rf.font.name='Times New Roman'; rf._element.rPr.rFonts.set(qn('w:eastAsia'),'SimSun'); rf.font.size=Pt(8)
        fld=OxmlElement('w:fldSimple'); fld.set(qn('w:instr'),'PAGE'); foot._p.append(fld)
        add_border(foot,'top')

configure_headers_footers(doc)

doc.save(OUT)
print(OUT)
