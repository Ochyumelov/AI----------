from copy import deepcopy
from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


SOURCE = "multiple-test-student-worksheet.docx"
OUTPUT = "multiple-test-student-worksheet-revised.docx"


def set_paragraph_text(paragraph, text):
    """Replace a reserved blank paragraph while retaining its paragraph properties."""
    paragraph.clear()
    paragraph.add_run(text)


def insert_after(paragraph, text):
    new_p = OxmlElement("w:p")
    if paragraph._p.pPr is not None:
        new_p.append(deepcopy(paragraph._p.pPr))
    paragraph._p.addnext(new_p)
    new_paragraph = Paragraph(new_p, paragraph._parent)
    new_paragraph.add_run(text)
    return new_paragraph


def fill_blank_after(doc, anchor_text, paragraphs):
    anchor_index = next(
        (i for i, paragraph in enumerate(doc.paragraphs) if paragraph.text == anchor_text),
        None,
    )
    if anchor_index is None:
        raise ValueError(f"Anchor paragraph not found: {anchor_text!r}")
    anchor = doc.paragraphs[anchor_index + 1]
    if anchor.text.strip():
        raise ValueError(f"Expected a blank paragraph at index {paragraph_index}, found: {anchor.text!r}")
    set_paragraph_text(anchor, paragraphs[0])
    current = anchor
    for text in paragraphs[1:]:
        current = insert_after(current, text)


def insert_after_text(doc, anchor_text, paragraphs):
    current = next((p for p in doc.paragraphs if p.text == anchor_text), None)
    if current is None:
        raise ValueError(f"Anchor paragraph not found: {anchor_text!r}")
    for text in paragraphs:
        current = insert_after(current, text)


doc = Document(SOURCE)

# Section 2: simulation results establish the statistical decision rule.
fill_blank_after(doc, "表 1  全零效应模拟的单次结果与 1,000 次重复汇总", [
    "在全零效应情境中，任何被报告的发现都必然是错误发现，因此这一模拟直接检验不同策略能否控制整体第一类错误。表1和图1A显示，未校正的 raw 方法在 1,000 次重复中的平均发现数为 49.944，5%至95%分位范围仍为39至61；其 FWER 与 FDR 均为1.000。这说明当7,129个检验项分别按单项显著性阈值判定时，几乎每一次重复都会产生一组看似显著、实则完全由随机波动形成的结果。",
    "相较之下，Bonferroni 与 BH 的平均发现数分别仅为0.051和0.052，FWER 均为0.051。图1A中两种校正方法的分布主要集中在0，偶尔出现1个发现，这与名义0.05错误水平相符。由于全零情境不存在真实信号，FDR 在这里与 FWER 数值相同；该结果验证的是错误控制，而不是检出力。"
])

fill_blank_after(doc, "表 2  含 100 个真实信号的模拟汇总（每个情境 1,000 次）", [
    "含100个真实信号后，方法间的差异不再只是“是否保守”，而是错误控制目标与检出力之间的可量化取舍。对于较强信号（δ=1.0），raw 方法的平均检出力为0.777，但估计 FDR 同时达到0.364，意味着其较高发现数中混入了不可忽略的错误发现。Bonferroni 将 FWER 控制在0.044、FDR 降至0.007，但平均检出力只有0.060；BH 则在估计 FDR 为0.046时保留0.286的平均检出力和30.094个平均发现数。",
    "当信号减弱至δ=0.5时，所有校正方法的检出力都显著下降，提示本样本量下弱效应本身难以稳定识别。raw 方法仍报告72.361个平均发现，但 FDR 为0.619；BH 的 FDR 维持在0.045，却只保留0.003的平均检出力。由此，BH 适合用于以发现为目标、允许控制平均假发现比例的筛选阶段，而 Bonferroni 更适合候选数量有限且需要严格家族错误控制的确认阶段。"
])

# Section 3: apply the simulation-based logic to the held-out data workflow.
fill_blank_after(doc, "表 3  发现集的数据组成与多重检验发现数", [
    "训练集的原始 p 值分布在图1B中于0附近明显堆积，而不是接近全零假设下的均匀分布；这一形态与存在一批非零效应相一致。对应地，表3中 raw、Bonferroni 与 BH 的发现数分别为1,694、26与535。差异首先反映了三种阈值规则的不同，并不意味着 raw 的1,694项都具有同等证据强度，也不能仅凭发现数反推出其中真实信号的数量。",
    "与第2部分的模拟一致，Bonferroni 的原始 p 值阈值被压低至7.014e-06，因此仅保留最强的26项；BH 在控制预期假发现比例的框架下保留更多候选。需要注意，BH 的0.05目标针对重复研究下的平均错误比例，并不表示当前535项中恰有5%为假发现。真实数据中未知每个探针是否为真信号，因而后续验证仍是将统计发现转化为更稳健证据的必要步骤。"
])

insert_after_text(doc, "注：发现集针对全部 7,129 个探针进行 Welch 双侧检验；真实数据未知 V，不能从发现数直接推断真实发现数。", [
    "图1C进一步说明，真实数据中大量小 p 值应被理解为“需要在完整检验家族内校正的发现线索”，而不是对单个探针的独立确认。第2部分已经表明，只有在检验家族与校正规则先于结果选择确定时，图中的错误控制解释才成立；这一前提直接引出下一节对事后缩小家族的检验。"
])

fill_blank_after(doc, "表 4  原始 p 值最小的 20 个探针：完整家族校正与错误的事后校正", [
    "表4将完整的7,129项家族校正与“先挑出原始 p 值最小的20项、再校正”的做法并列。后者将校正分母从7,129人为缩小到20，因此会系统性地产生过于乐观的校正后 p 值。例如，U22376_cds2_s_at 的完整家族 Bonferroni p 值为5.980e-05，而事后按20项校正得到1.678e-07；数值变小并非证据在选择后增强，而是选择过程没有被纳入错误率计算。",
    "这一比较不否定表4中探针的排序价值，也不改变基于完整家族得到的正式 BH 或 Bonferroni 结果。原始 p 值最小的探针可作为描述性优先级，用于提出后续研究假设；但若在看过全部结果后才定义20项候选集，则不能把该候选集当作预先设定的检验家族来报告确认性 p 值。"
])

fill_blank_after(doc, "表 5  预先锁定的 10 个候选在发现集的效应与校正后证据", [
    "为避免将发现集中的排序优势误作重复证据，本研究先在发现集内按 BH≤0.05、raw p 值及探针标识确定并锁定10个候选，再将这些候选带入未参与筛选的留出集。表5显示，10项候选的发现集效应方向与置信区间均提供了候选排序所依据的样本内证据，但这些数值本身仍属于发现阶段的结果，不能替代独立验证。"
])

fill_blank_after(doc, "表 6  留出集对锁定候选的验证结果", [
    "留出集验证为候选提供了与发现阶段分离的检验机会。表6中7个候选在10项预先锁定的候选家族内经 Bonferroni 校正后仍达到 p≤0.05，且效应方向均与发现集一致；其留出集95%置信区间也均未跨越0。其余3项虽然方向一致，且未校正的区间仍显示差异，但在10项家族的严格阈值下未达到验证标准，因而不能与已验证候选并列解释。",
    "“7/10通过”是本次锁定候选的验证结果，而不是对全部7,129个探针的总体复现率。由于发现集与留出集均来自同一历史研究，其证据主要表明在该研究框架内结果具有可重复性；不同队列、平台或临床场景中的外部可推广性仍需独立研究进一步评估。"
])

# Extend the synthesis without replacing the original conclusion or its reporting boundary.
conclusion = next(p for p in doc.paragraphs if p.text.startswith("从结果看，未校正 p 值"))
reporting_boundary = next(p for p in doc.paragraphs if p.text.startswith("报告时应明确检验家族"))
insert_after(conclusion, "综合第2部分的模拟与第3部分的真实数据可见，统计策略应与研究阶段相匹配：在高维初筛中，BH 能在可解释的假发现率目标下保留可供后续研究的候选；在候选数量已预先锁定的验证环节，Bonferroni 则提供更直接的家族错误控制。两类方法并非相互替代，而是分别服务于发现与确认这两个不同问题。")
insert_after(reporting_boundary, "因此，完整报告应同时给出检验家族、校正方法、发现数、效应方向及验证结果，并明确哪些结论来自探索性筛选、哪些结论来自留出验证。只有将这些步骤按时间顺序呈现，读者才能区分统计显著性、筛选优先级与可重复证据。")

doc.save(OUTPUT)
print(OUTPUT)
