from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "deliverables"
ASSET = ROOT / "assets" / "pbl-machine-learning-basics-naive-bayes"
OUT.mkdir(exist_ok=True)


def setup(doc, short_title):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(2.0), Cm(1.8)
    sec.left_margin, sec.right_margin = Cm(2.1), Cm(2.1)
    for name, size in [("Normal", 10.5), ("Title", 24), ("Subtitle", 12),
                       ("Heading 1", 16), ("Heading 2", 12), ("Heading 3", 11)]:
        st = doc.styles[name]
        st.font.name = "Arial"
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.line_spacing = 1.12
        for border in list(st.element.iter(qn("w:pBdr"))):
            border.getparent().remove(border)
        if name.startswith("Heading"):
            st.paragraph_format.space_before = Pt(10)
    header = sec.header.paragraphs[0]
    header.text = short_title
    header.style = "Caption"
    header.runs[0].font.color.rgb = RGBColor(70, 85, 90)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("机器学习基础与朴素贝叶斯  |  ")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    footer._p.append(fld)


def title(doc, text, subtitle=None):
    p = doc.add_paragraph(style="Title")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = bool(subtitle)
    p.add_run(text)
    if subtitle:
        q = doc.add_paragraph(style="Subtitle")
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.add_run(subtitle)


def para(doc, text, bold_lead=None):
    p = doc.add_paragraph()
    p.paragraph_format.widow_control = True
    if bold_lead and text.startswith(bold_lead):
        p.add_run(bold_lead).bold = True
        p.add_run(text[len(bold_lead):])
    else:
        p.add_run(text)
    return p


def heading(doc, text, level=1):
    return doc.add_heading(text, level=level)


def table(doc, headers, rows, widths=None, font_size=9):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    if widths:
        for c, w in zip(t.columns, widths):
            c.width = Inches(w)
    for i, val in enumerate(headers):
        t.rows[0].cells[i].text = str(val)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)
    for ri, row in enumerate(t.rows):
        trpr = row._tr.get_or_add_trPr()
        trpr.append(OxmlElement("w:cantSplit"))
        if ri == 0:
            trpr.append(OxmlElement("w:tblHeader"))
        for ci, cell in enumerate(row.cells):
            if widths and ci < len(widths):
                cell.width = Inches(widths[ci])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            tcpr = cell._tc.get_or_add_tcPr()
            mar = OxmlElement("w:tcMar")
            for side in ["top", "start", "bottom", "end"]:
                el = OxmlElement(f"w:{side}")
                el.set(qn("w:w"), "90")
                el.set(qn("w:type"), "dxa")
                mar.append(el)
            tcpr.append(mar)
            if ri == 0:
                sh = OxmlElement("w:shd")
                sh.set(qn("w:fill"), "DCE8EC")
                tcpr.append(sh)
            for p in cell.paragraphs:
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.05
                for run in p.runs:
                    run.font.size = Pt(font_size)
                    run.bold = ri == 0
    return t


def figure(doc, filename, caption, width=6.1):
    path = ASSET / filename
    if not path.exists():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    inline_shape = p.add_run().add_picture(str(path), width=Inches(width))
    # Store an accessible, editable description with the image in Word.
    inline_shape._inline.docPr.set("descr", caption)
    inline_shape._inline.docPr.set("title", caption.split("。", 1)[0])
    c = doc.add_paragraph(style="Caption")
    c.add_run(caption)
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.keep_together = True
    c.paragraph_format.keep_with_next = True
    c.paragraph_format.space_after = Pt(8)
    for r in c.runs:
        r.font.size = Pt(8.5)
        r.font.italic = True


def figure_note(doc, text):
    """Add the short interpretation that makes a figure analytical rather than decorative."""
    p = para(doc, text, "图示解读：")
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_together = True
    return p


def report_doc():
    d = Document()
    setup(d, "课程研究报告  朴素贝叶斯症状分类分析")
    title(d, "朴素贝叶斯症状分类的教学研究", "数据审计、预测评价与泛化边界")
    para(d, "报告性质：基于课程材料与本地数据包的可复核分析报告。研究对象是UCI Acute Inflammations的专家构造记录；本报告评估的是教学数据内的预测表现，而非临床有效性。")
    heading(d, "摘要")
    para(d, "目的：以六项二元症状预测膀胱炎症标签，展示Bernoulli朴素贝叶斯的参数估计、阈值选择与评价流程，并检验高内部成绩能支持何种结论。方法：使用120条UCI记录，将体温按预设38°C切点二值化；按固定种子分为训练、验证和测试集72/24/24。模型采用加一平滑的BernoulliNB，训练集估计参数，验证集比较阈值，冻结后评价留出测试集。结果：包内已保存分析记录显示，验证集阈值0.50时TN=12、FP=0、FN=0、TP=12，log loss为0.0872；固定测试集为24/24分类正确，log loss为0.0745。Wilson区间显示测试准确率的95%区间约为0.862至1.000，敏感度及特异度各为12/12，区间均约为0.758至1.000。二值化后全数据仅有9种症状组合，测试集24条的组合均已在训练中出现；原数据也有21条完全重复记录余量。结论：结果支持模型在该专家构造数据上重现有限症状规则，不足以证明对独立患者、未见症状模式或其他医疗机构的泛化。报告同时提供新版七任务工作单流程和后续研究设计。")
    para(d, "关键词：朴素贝叶斯；症状分类；数据审计；阈值；泛化；医学机器学习")

    heading(d, "研究问题与背景")
    para(d, "医学分类研究常将一个高准确率结果当作模型质量的充分证据。这个做法忽略了阳性率、错误代价、概率是否可信，以及测试样本是否代表真正未见的人群。本报告将课程问题转化为一个可复核的教学研究：六项症状如何通过训练数据形成膀胱炎症概率，分类结果随阈值如何变化，现有划分能检验哪些泛化主张？")
    para(d, "主要问题包括：第一，训练计数如何产生先验、条件概率与后验；第二，accuracy之外的指标和概率损失提供什么信息；第三，重复记录与有限特征组合怎样限制结论；第四，若要获得更强证据，下一阶段应怎样采集和验证数据。")

    heading(d, "材料与方法")
    heading(d, "数据来源与观察单位", 2)
    para(d, "数据来源为Jacek Czerniak提供的UCI Acute Inflammations数据集（DOI: 10.24432/C5V59S，CC BY 4.0）。原始文件包含120行、8列：体温、五项yes/no症状，以及膀胱炎症和肾盂肾炎两个标签。来源说明指出数据由医学专家创建，用于测试泌尿系统疾病专家系统。文件没有患者标识或独立抽样说明，因此本报告将行称为记录，不将其等同独立患者。")
    table(d, ["变量角色", "字段", "处理与用途"], [
        ["输入特征", "体温", "按预设≥38°C转为0/1发热特征"],
        ["输入特征", "恶心、腰痛、尿意频繁、排尿痛、尿道烧灼", "yes/no映射为1/0"],
        ["主标签", "bladder_inflammation", "预测目标，yes=1"],
        ["次标签", "nephritis", "仅供独立迁移练习，不作主模型输入"],
        ["审计字段", "sample_id、temperature_c", "关联及核查使用，不进入六特征模型"],
    ], [1.25, 2.2, 2.7])

    heading(d, "预处理与数据划分", 2)
    para(d, "按原始顺序生成A001至A120编号；将五项症状和两个标签编码为0/1，体温转换为fever_ge_38。原始文件为UTF-16、制表符分隔且小数点使用逗号；发布CSV为UTF-8。数据没有缺失值。主标签阳性59、阴性61。完整八列比较存在21条额外重复记录；连续体温加五症状的原始六输入有99种组合，体温二值化后六输入只有9种组合。")
    para(d, "固定分层方案先留出20%测试集，再从其余记录中留出25%验证集，random_state=7，形成训练72、验证24、测试24。train只用于估参；validation用于比较和选择阈值；test在方案冻结后作最终评价。三个集合的记录ID互不重叠，但同一症状组合可能跨集合出现。")
    figure(d, "main-result-clean-vs-audit.png", "图1  内部分类表现与输入模式覆盖审计。左侧给出固定测试集的分类计数；右侧显示测试中的二值症状组合均已在训练集中出现。数据为包内保存的分析产物。")
    figure_note(d, "图示解读：24/24分类正确描述的是同源留出集上的结果；由于测试组合没有超出训练组合，图1不能回答模型对未见症状组合或独立患者的表现。")

    heading(d, "模型与评价方案", 2)
    para(d, "主模型为BernoulliNB(alpha=1.0, binarize=None)。类别先验按训练集频率计算；每个二元特征的类条件概率采用加一平滑 θ=(n_feature+1)/(n_class+2)。模型以条件独立假设将六项条件似然相乘，再用Bayes定理归一化为后验概率。阈值只影响概率到类别的映射，不改变模型参数或概率。基线模型对所有记录输出训练集阳性比例。")
    para(d, "预先规定的验证阈值候选为0.05、0.10、0.20、0.30、0.50、0.70、0.80、0.90、0.95。先要求敏感度至少0.90，再最大化特异度；平手时选更接近0.50者，仍平手则取较小阈值。最终报告accuracy、敏感度、特异度、precision、F1、ROC-AUC、平均精确率、Brier score与log loss。Wilson区间用于呈现小样本分类比例的不确定性。")
    para(d, "代码执行状态：本轮尝试通过scripts/lesson7_analysis.py和scripts/teacher_analysis.py复跑，但当前环境没有scikit-learn；安装依赖时遭遇包解析冲突及PyPI下载超时，未能完成重新拟合。因此，以下模型数值标记为包内保存的computed-evidence及规划分析产物，数据结构与CSV摘要做了本地读取核对。报告不将这些数值表述为本轮成功复跑结果。")

    heading(d, "分析流程")
    table(d, ["阶段", "工作", "代码或材料", "产出与停止条件"], [
        ["1 数据审计", "核对来源、编码、范围、缺失、重复及模式数", "data/README.md、原始ZIP、audit_datasets.py", "冻结变量解释；不确定记录单位时限制总体结论"],
        ["2 固定方案", "确认标签、六特征、温度切点、72/24/24划分", "prepare_data.py、split-manifest.json", "生成可复核划分；ID不重叠"],
        ["3 估参与手算", "从train计算先验、类条件概率和指定查询后验", "lab_utils.py、Notebook A2", "手算与BernoulliNB输出一致"],
        ["4 验证与选择", "对照基线、损失、阈值及错误类型", "Notebook B", "依预先规则选阈值；test保持封存"],
        ["5 假设审查", "查看类内相关、复制症状及概率质量", "Notebook C、duplicate audit", "描述条件独立局限；不把复制实验当新样本"],
        ["6 冻结与测试", "提交固定协议后解封test标签，一次评价", "Notebook D、教师标签文件", "不按测试结果改模型；报告区间和覆盖范围"],
        ["7 综合解释", "把模型、损失、指标、数据边界连接成研究结论", "七任务工作单", "区分结果、解释和未来验证建议"],
    ], [1.0, 2.0, 1.45, 1.75], 8.4)

    heading(d, "研究结果")
    heading(d, "验证集表现与阈值", 2)
    para(d, "包内验证证据表显示，在阈值0.50时六症状模型得到TN=12、FP=0、FN=0、TP=12，accuracy、敏感度、特异度、precision和F1均为1.00。阈值0.10时TN=7、FP=5、FN=0、TP=12，敏感度仍为1.00而特异度降至0.583；阈值0.90时TN=12、FP=0、FN=2、TP=10，敏感度降至0.833。先验基线概率为35/72，阈值0.50下全部判阴性，accuracy=0.50、敏感度=0。")
    figure(d, "packet-b-threshold-tradeoff.png", "图2  验证集阈值与敏感度、特异度的权衡。每个点对应同一批24条验证记录；降低阈值会增加预测阳性的数量。")
    figure_note(d, "图示解读：从0.50降至0.10没有减少漏判，却增加5个假阳性；升至0.90没有减少假阳性，却增加2个假阴性。因此，在预设的敏感度优先规则下，0.50是该验证集的合理选择，而非普适的临床阈值。")
    figure(d, "packet-b-validation-confusion-matrix.png", "图3  阈值0.50时验证集的混淆矩阵。行列合计均为24条，其中实际阳性与阴性各12条。", 3.8)
    figure_note(d, "图示解读：图3的零错误解释了本次验证的各项分类指标为何为1.00；但每个敏感度和特异度的分母只有12，因此应与小样本区间和数据覆盖审计一同阅读。")

    heading(d, "概率损失与概率解释", 2)
    para(d, "保存结果中验证log loss为0.0872、Brier score为0.0118；测试log loss为0.0745、Brier score为0.0126。两项评分均依赖预测概率，不能由分类正确率替代。验证ROC-AUC、平均精确率和梯形PR面积均为1.00，表示本划分中阳性与阴性排序可分；它们不证明概率校准良好。24条验证记录分箱只有少数小箱，实际频率估计不稳定，应作描述性观察。")
    figure(d, "packet-c-calibration-audit.png", "图4  验证概率的分箱审计。每个箱同时显示样本数、平均预测概率与观察到的阳性比例；箱内比例基于24条记录。")
    figure_note(d, "图示解读：高概率箱的观测结果与模型方向一致，但中间概率箱样本很少，观察比例会随少量记录变化。图4用于发现值得进一步核验的校准偏差，不足以证明模型已校准。")
    figure(d, "packet-c2-ranking.png", "图5  验证集的ROC与PR排序曲线。AUC和平均精确率均基于同一批24条验证记录的预测排序。")
    figure_note(d, "图示解读：排序指标为1.00说明该验证划分中阳性记录的分数整体高于阴性记录；这与阈值0.50的零错误一致，但既不检验概率数值是否准确，也不能替代外部验证。")

    heading(d, "条件依赖与重复证据", 2)
    para(d, "训练计数显示，给定类别后症状并非严格独立。以症状类别内联合频率和边缘频率乘积比较，可以观察到部分组合偏离条件独立近似。人工复制一个已有症状不会增加新信息，却会在朴素贝叶斯乘积中重复该证据；包内穷举64个六位向量的审计显示，加入复制恶心特征时，部分预测概率变化超过0.22，若干输入向量甚至发生类别判定变化。该分析说明模型概率可能受相关特征影响，不能据此断言所有复制都会降低指标。")
    figure(d, "packet-c-conditional-dependence.png", "图6  训练集中症状对的类内依赖审计。图比较联合经验频率与边缘频率乘积；两者不一致时，条件独立近似受到挑战。")
    figure_note(d, "图示解读：该差异是对模型假设的诊断，而不是显著性检验。它提示多个症状可能包含重叠信息，因而贝叶斯乘积规则可能把同一证据计入多次。")
    figure(d, "packet-c-duplicate-feature-shift.png", "图7  复制一个已有症状列后，部分六位症状向量的阳性概率变化。横轴为64种可能的二元输入向量，而非64名患者。")
    figure_note(d, "图示解读：复制列没有增加任何新观察，却可使部分后验概率改变超过0.22，并改变若干向量的类别。这是相关特征会放大证据权重的机制演示，不是复制一定降低总体准确率的证明。")

    heading(d, "固定测试与统计不确定性", 2)
    para(d, "既有固定测试结果在阈值0.50下为TN=12、FP=0、FN=0、TP=12，24条全部分类正确。Wilson 95%区间：accuracy 0.862–1.000；敏感度0.758–1.000；特异度0.758–1.000。宽区间提醒读者，12/12的分子分母不足以支持总体表现接近确定的判断。更关键的是测试集仅含训练中出现过的八种二值症状组合，因此本结果不检验未见组合泛化。材料编写者此前已探索过测试结果，故教学中的“冻结后解封”是流程演练，不是独立盲测。")
    figure(d, "packet-d-locked-test-confusion-matrix.png", "图8  固定测试集的混淆矩阵。24/24正确仅描述这个小型、同源且模式已覆盖的留出集。", 3.8)
    figure_note(d, "图示解读：图8应与图1右侧的模式覆盖、Wilson区间及测试曾被早期探索的事实共同解释。它为教学流程提供了最终留出集示例，却不能作为独立盲测或临床部署证据。")

    heading(d, "讨论")
    para(d, "本案例说明，预测性能必须结合数据生成过程解释。BernoulliNB的计数估计透明、计算简单，适合课堂将Bayes定理落实到每个症状项；但条件独立近似在症状数据中可能不成立。重复特征审计进一步展示，后验概率会对同一信息的多次计入作出响应。概率能够被手算追踪，并不等于它具有因果解释或临床校准。")
    para(d, "高内部性能可由有限模式覆盖和规则化数据结构解释。测试集的行号与训练集分开，确实避免了相同记录ID直接重叠；但同一输入模式跨集出现，也没有患者来源信息，因此数据划分不能模拟独立医院验证。应把研究结论限制在现有专家构造记录及已覆盖的症状模式上。")
    para(d, "在低患病率筛查场景中，即便敏感度与特异度都较高，precision也可能低。课程提供的1%患病率、95%敏感度和95%特异度是假设例子：10000人中预期真阳性约95、假阳性约495，阳性预测值约16%。这个计算说明precision依赖患病率，并非本数据实测结果。")

    heading(d, "局限与下一阶段研究")
    para(d, "当前分析有四项主要限制。第一，数据为专家系统测试记录，观察单位和抽样框不清。第二，只有120条记录、9种二元输入模式，且存在重复，导致有效独立信息有限。第三，固定测试集每类仅12条，区间宽，且测试曾被材料编写过程探索。第四，没有外部中心、时间维度、患者特征或诊断流程资料，无法评估分布转移、亚组公平性、临床决策效用或真实患病率下的概率校准。")
    table(d, ["后续阶段", "研究设计", "需预先规定的证据"], [
        ["目标定义", "明确目标人群、预测时点、标签标准、预测时间范围及使用场景", "研究方案、结局判定流程、错误代价"],
        ["数据采集", "获取具有患者ID和中心信息的独立临床队列，保留连续测量与时间戳", "纳排标准、缺失与重复处理、样本流程图"],
        ["模型开发", "固定特征处理；比较NB与简单基线及合理替代模型", "训练内重采样、预设模型与阈值选择规则"],
        ["验证", "按患者分组并进行时间或中心外部验证；test全程封存", "AUC、PR、灵敏度/特异度、校准、决策曲线和置信区间"],
        ["报告与复现", "保存代码、环境版本、随机种子和数据字典；报告全部预设分析", "可复现脚本、模型卡、数据限制和临床用途边界"],
    ], [1.1, 2.6, 2.5], 8.5)
    para(d, "若只有本教学数据，可将未见症状组合留出作为模式泛化压力测试，但需承认只有9种组合，分组后可用样本极少。这类分析用于说明验证目标差异，不能替代独立患者队列。")

    heading(d, "结论")
    para(d, "六症状Bernoulli朴素贝叶斯在包内固定划分上显示了很高的内部分类表现，适合教学展示训练计数、Bayes后验、阈值和指标之间的联系。数据来源、重复记录、有限模式和小测试样本共同限制了结果的解释范围。当前证据支持对该专家构造数据模式的再现，不支持临床部署或跨机构有效性主张。下一步研究应使用有患者与中心标识的独立数据，按目标人群与用途制定验证方案，并同时报告区分度、概率质量、错误代价和不确定性。")

    heading(d, "可复现材料与运行说明")
    para(d, "项目中的学生Notebook为notebooks/naive-bayes-lab.ipynb；核心辅助函数位于scripts/lab_utils.py。教师分析入口为scripts/teacher_analysis.py，数据审计为scripts/audit_datasets.py，固定划分重建为scripts/prepare_data.py。建议使用项目requirements.txt创建独立环境。执行分析前先审阅测试标签的释放规则；学生不应直接运行读取教师测试标签的教师脚本。")
    for code in [
        "python -m venv .venv",
        ".venv\\Scripts\\Activate.ps1",
        "pip install -r requirements.txt",
        "python scripts/audit_datasets.py",
        "python scripts/prepare_data.py  # 仅在需要重建固定CSV时",
        "python scripts/teacher_analysis.py  # 教师复现，含测试标签",
        "jupyter lab notebooks/naive-bayes-lab.ipynb",
    ]:
        p = d.add_paragraph()
        p.paragraph_format.left_indent = Cm(.6)
        r = p.add_run(code)
        r.font.name = "Consolas"
        r.font.size = Pt(9)
    heading(d, "参考文献")
    para(d, "Czerniak J. Acute Inflammations. UCI Machine Learning Repository. DOI: 10.24432/C5V59S. CC BY 4.0.")
    para(d, "scikit-learn developers. Naive Bayes. https://scikit-learn.org/stable/modules/naive_bayes.html")
    para(d, "scikit-learn developers. Model evaluation: quantifying the quality of predictions. https://scikit-learn.org/stable/modules/model_evaluation.html")
    para(d, "scikit-learn developers. Probability calibration. https://scikit-learn.org/stable/modules/calibration.html")
    d.save(OUT / "naive_bayes_research_report_polished.docx")


def worksheet_doc():
    d = Document()
    setup(d, "学生工作单初稿  机器学习基础与朴素贝叶斯")
    title(d, "从症状到预测", "机器学习基础与朴素贝叶斯学生工作单初稿")
    para(d, "姓名：____________________    日期：____________________    小组或班级：____________________")
    para(d, "驱动问题：给定一条记录中的六项症状，怎样从已有数据学到疾病预测模型，又怎样知道它预测得好不好？")
    heading(d, "学习目标")
    para(d, "完成工作单后，你应能定义输入、模型和标签；区分训练、预测与泛化；安排训练集、验证集和测试集；用Bayes定理计算Bernoulli朴素贝叶斯后验；解释log loss与分类指标；结合数据来源判断accuracy能支持的结论。")
    heading(d, "任务流程")
    table(d, ["阶段", "时间建议", "你要完成的事", "Notebook"], [
        ["课前与第一课", "45分钟", "任务1至3：定义模型、训练预测、数据分工", "A"],
        ["课间", "60–90分钟", "任务4至5：Bayes手算、依赖实验、损失和验证比较", "A2、B、C"],
        ["第二课", "45分钟", "任务6至7：阈值、accuracy局限、冻结方案后测试及综合", "D按教师开放"],
    ], [1.2, 1.0, 3.3, .8])
    para(d, "提交物：填写后的工作单、核心Notebook运行记录、一页综合说明或带解释的流程图。测试标签须按教师通知开放。")

    heading(d, "任务一 定义一个预测模型")
    para(d, "数据中的一行是什么？六项输入是什么？主标签是什么？写出从症状向量x到阳性概率p、再由阈值t产生类别的关系。")
    table(d, ["问题", "我的回答"], [
        ["一行记录代表什么？有哪些信息不足？", "\n\n"],
        ["六项输入X是什么？标签Y是什么？", "\n\n"],
        ["我提出的预测规则或模型是什么？", "\n\n"],
        ["概率p与预测类别有什么不同？", "\n\n"],
    ], [2.5, 3.8])

    heading(d, "任务二 区分训练 预测与泛化")
    para(d, "使用教师给出的8条教学记录。输入x=0有3条，其中1条阳性；x=1有5条，其中4条阳性。先用频率估计P(Y=1|x)，再加入一条(x=1,Y=0)并重新估计。")
    table(d, ["计算或解释", "填写"], [
        ["训练频率 p(Y=1|x=0)", "________________"],
        ["训练频率 p(Y=1|x=1)", "________________"],
        ["阈值0.5时，x=1的预测类别", "________________"],
        ["加入新训练记录后，x=1的新概率", "________________"],
        ["固定模型预测与加入有标签记录后重训，有何区别？", "\n\n"],
        ["怎样才能评价泛化？", "\n\n"],
    ], [3.0, 3.3])

    heading(d, "任务三 规划数据分工")
    para(d, "把每项工作分配给train、validation或test。写明为何看过test再改模型会改变评价含义。")
    table(d, ["工作", "使用哪一部分数据？", "理由"], [
        ["估计类别先验和症状概率", "____________", "________________________"],
        ["比较模型方案或选择阈值", "____________", "________________________"],
        ["方案固定后作最终评价", "____________", "________________________"],
        ["看过最终测试结果后改模型", "____________", "________________________"],
    ], [2.6, 1.5, 2.2])
    para(d, "画出你的流程：原始数据 → __________________ → __________________ → __________________。")

    heading(d, "任务四 用Bayes定理计算朴素贝叶斯")
    para(d, "先验是观察症状前的类别概率；似然是给定类别后观察到输入的概率；后验是结合两者后的概率。Bernoulli朴素贝叶斯假设给定类别后各输入条件独立，并对零计数使用加一平滑。")
    para(d, "本数据特征顺序为：发热、恶心、腰痛、尿意频繁、排尿痛、尿道烧灼。训练集阳性35条、阴性37条。查询向量为(0,0,0,1,1,1)。参数表请从工作单配套的Notebook A2及训练数据取得。")
    table(d, ["步骤", "阳性类Y=1", "阴性类Y=0"], [
        ["类别先验", "____________", "____________"],
        ["发热=0 的似然项", "____________", "____________"],
        ["恶心=0 的似然项", "____________", "____________"],
        ["腰痛=0 的似然项", "____________", "____________"],
        ["尿意频繁=1 的似然项", "____________", "____________"],
        ["排尿痛=1 的似然项", "____________", "____________"],
        ["尿道烧灼=1 的似然项", "____________", "____________"],
        ["未归一化类别分数 S_c", "____________", "____________"],
        ["归一化后验 P(Y=1|x)", "\n", "类别：___________"],
    ], [2.6, 1.8, 1.8], 8.5)
    para(d, "为什么x中取值为0的症状仍要乘入似然？____________________________________________________________")
    para(d, "若把腰痛列复制一次，新增信息了吗？模型概率为什么可能改变？________________________________________")

    heading(d, "任务五 比较概率损失")
    para(d, "对真实标签y和预测阳性概率p，二分类交叉熵为L=−[y ln(p)+(1−y)ln(1−p)]。回归常用均方误差MSE=(y−ŷ)²。计算时保留至少三位小数。")
    table(d, ["真实标签y", "模型A概率", "模型B概率", "模型A损失", "模型B损失"], [
        ["1", "0.80", "0.99", "________", "________"],
        ["0", "0.20", "0.01", "________", "________"],
        ["1", "0.40", "0.01", "________", "________"],
        ["0", "0.10", "0.01", "________", "________"],
        ["平均log loss", "", "", "________", "________"],
    ], [1.0, 1.0, 1.0, 1.5, 1.5], 8.4)
    para(d, "两个模型在阈值0.5下都判对几条？为什么损失仍然不同？____________________________________________")
    para(d, "Notebook B中NB训练/验证log loss与先验基线的结果：_______________________________________________")

    heading(d, "任务六 阅读混淆矩阵并比较阈值")
    para(d, "固定阈值后记录TP、FP、FN、TN。敏感度=TP/(TP+FN)，特异度=TN/(TN+FP)，precision=TP/(TP+FP)，accuracy=(TP+TN)/N。")
    table(d, ["验证集方案", "TN", "FP", "FN", "TP", "敏感度", "特异度"], [
        ["六特征NB 阈值0.10", "7", "5", "0", "12", "________", "________"],
        ["六特征NB 阈值0.50", "12", "0", "0", "12", "________", "________"],
        ["六特征NB 阈值0.90", "12", "0", "2", "10", "________", "________"],
        ["先验基线 阈值0.50", "12", "0", "12", "0", "________", "________"],
    ], [.95, .45, .45, .45, .45, 1.05, 1.05], 8.0)
    para(d, "选择一个阈值并说明漏诊与误报的取舍。研究用途不同，阈值理由也可能不同。")
    table(d, ["我的选择", "理由与相关错误代价"], [["____________", "\n\n\n"]], [1.3, 4.5])
    para(d, "ROC-AUC、平均精确率与校准分别回答什么问题？_______________________________________________")

    heading(d, "任务七 解释accuracy的边界并完成综合")
    para(d, "设想1000条记录中990条阴性、10条阳性，模型把所有记录都判为阴性。计算accuracy、敏感度和特异度，再解释仅报告accuracy会遗漏什么。")
    table(d, ["指标", "分子/分母", "结果"], [
        ["accuracy", "________________", "________"],
        ["sensitivity", "________________", "________"],
        ["specificity", "________________", "________"],
        ["precision", "________________", "________或未定义"],
    ], [1.5, 2.6, 1.8])
    para(d, "本数据固定测试集有24条记录，其中所有二值症状模式都在训练集中出现。这个结果支持什么结论？仍缺少什么证据？")
    para(d, "________________________________________________________________________________________")
    para(d, "________________________________________________________________________________________")
    para(d, "综合说明或流程图：写清输入、训练得到的参数、Bayes概率、阈值、损失、分类评价与泛化边界。")
    for _ in range(6):
        d.add_paragraph("________________________________________________________________________________________")
    heading(d, "研究者延伸问题")
    para(d, "若要将该模型研究推进到真实临床人群，你需要补充哪些数据来源信息、验证设计和性能报告？至少写三项，并说明它们解决什么问题。")
    table(d, ["需要补充的设计或证据", "它解决的问题"], [["\n\n", "\n\n"], ["\n\n", "\n\n"], ["\n\n", "\n\n"]], [3.0, 3.2])
    heading(d, "自我检查")
    for item in [
        "□ 我能说明训练数据如何变成模型参数。",
        "□ 我能手算一次后验概率，并解释0值特征的似然项。",
        "□ 我能区分accuracy、敏感度、特异度、precision和log loss。",
        "□ 我没有用测试集选择模型或阈值。",
        "□ 我能说明现有内部测试无法证明什么。",
    ]:
        para(d, item)
    para(d, "提交：工作单 + Notebook核心运行记录 + 综合说明/流程图。可选拓展：Wilson区间、输入翻转模拟、nephritis迁移分析。")
    d.save(OUT / "naive_bayes_student_worksheet_draft.docx")


if __name__ == "__main__":
    report_doc()
    worksheet_doc()
    print("Created", OUT / "naive_bayes_research_report_polished.docx")
    print("Created", OUT / "naive_bayes_student_worksheet_draft.docx")
