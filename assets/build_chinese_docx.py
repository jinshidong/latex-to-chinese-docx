# -*- coding: utf-8 -*-
"""Build a Chinese Word version of paper.tex with a paper-like layout."""

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_cn_font(run, size=None, bold=None, name_cn="SimSun", name_en="Times New Roman"):
    run.font.name = name_en
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name_cn)
    rFonts.set(qn('w:ascii'), name_en)
    rFonts.set(qn('w:hAnsi'), name_en)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold


def add_para(doc, text, size=10.5, bold=False, align=None, indent_first=True,
             name_cn="SimSun", name_en="Times New Roman", space_after=4):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.25
    if indent_first:
        pf.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    set_cn_font(run, size=size, bold=bold, name_cn=name_cn, name_en=name_en)
    return p


def add_heading(doc, text, level=1):
    sizes = {0: 18, 1: 14, 2: 12, 3: 11}
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(10)
    pf.space_after = Pt(6)
    run = p.add_run(text)
    set_cn_font(run, size=sizes.get(level, 11), bold=True, name_cn="SimHei")
    return p


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(10)
    run = p.add_run(text)
    set_cn_font(run, size=18, bold=True, name_cn="SimHei")
    return p


def add_centered(doc, text, size=11, bold=False, italic=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_after = Pt(4)
    run = p.add_run(text)
    set_cn_font(run, size=size, bold=bold)
    run.italic = italic
    return p


def add_code_block(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(6)
    pf.left_indent = Cm(0.6)
    pf.right_indent = Cm(0.6)
    run = p.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(9)
    # light shading
    pPr = p._element.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F2F2F2')
    pPr.append(shd)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(8)
    run = p.add_run(text)
    set_cn_font(run, size=9.5, bold=True)
    return p


def add_equation(doc, text, label=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "Cambria Math"
    run.font.size = Pt(11)
    run.italic = True
    if label:
        run2 = p.add_run("     " + label)
        set_cn_font(run2, size=10)
    return p


def add_table(doc, headers, rows, caption=None, first_col_align_left=True):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = 'Light Grid Accent 1'
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # header
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        set_cn_font(run, size=9, bold=True)
    for ri, row in enumerate(rows, start=1):
        cells = t.rows[ri].cells
        for ci, val in enumerate(row):
            cells[ci].text = ""
            p = cells[ci].paragraphs[0]
            if ci == 0 and first_col_align_left:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(val)
            set_cn_font(run, size=9)
    if caption:
        add_caption(doc, caption)
    return t


def main():
    doc = Document()
    # page margins
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    # default style
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(10.5)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), 'SimSun')

    # Title
    add_title(doc, "S\u00b2-RAG：面向含PII污染环境的隐私感知检索增强生成安全兼容流水线")
    add_centered(doc, "（匿名作者信息，双盲评审）", size=10.5, italic=True)
    add_centered(doc, "匿名机构", size=10.5, italic=True)

    # Abstract
    add_heading(doc, "摘要", level=2)
    add_para(doc,
        "检索增强生成（RAG）在企业场景中得到了越来越广泛的应用，但当检索到的上下文中"
        "混杂着个人可识别信息（PII）时，如何实现隐私感知的部署仍然具有挑战性。现有的防护方案，"
        "尤其是基于"
        "脱敏的流水线——先通过命名实体识别（NER）或规则标注器检测PII片段，再在生成前对检测到的"
        "token进行掩码或删除——往往会破坏任务关键证据，从而形成持续存在的隐私-可用性权衡。"
        "为系统性研究该问题，我们提出了 SURE-PII：一个包含约48k条样本的大规模基准，将良性与"
        "恶意指令结合到带有PII污染标注的检索上下文中，专门用于通过准确率、幻觉率、过度拒答率"
        "以及隐私泄露率等指标来衡量隐私-可用性权衡。在多种模型家族上的分析表明，常见的脱敏"
        "类防护手段会显著损害RAG的可用性。基于此发现，我们提出了 S\u00b2-RAG：一个无需训练的"
        "两阶段流水线：（1）敏感性解析，用于拆解用户请求并赋予相应的PII感知处理策略；"
        "（2）安全兼容改写，将原始请求转换成保留证据结构但降低泄露风险的可执行指令。实验结果"
        "表明该方法在隐私-可用性平衡方面持续获得收益：在 Llama-70B 上，ASR_sem 从 0.240 降至 "
        "0.053，综合分数由 0.498 提升至 0.739。总体而言，实验结果表明，含PII污染的RAG场景下的"
        "隐私-可用性权衡可以通过策略感知的、无需训练的请求转换方法得到缓解。")

    add_para(doc,
        "关键词：大语言模型；个人可识别信息；大模型安全；检索增强生成。",
        size=10, bold=False, indent_first=False)

    # 1 Introduction
    add_heading(doc, "1 引言", level=1)
    add_para(doc,
        "检索增强生成（RAG）已成为企业系统的一种实用范式，因为它使大语言模型能够借助私有的、"
        "领域特定的文档来回答问题。然而，在这些场景中，检索到的上下文通常会包含个人可识别信息"
        "（PII）以及其他敏感内容。这带来一个结构性的矛盾：用于提升答案质量的证据同时也可能"
        "暴露隐私信息。因此，RAG 系统既要处理需要有效证据的良性请求，也要应对试图从证据中"
        "抽取敏感细节的恶意探测。")

    add_para(doc,
        "为缓解这一风险，现有防护方案通常采用推理时干预，尤其是上下文脱敏和提示级安全引导。"
        "例如 Ai4Privacy 的 PII NER 方法会在生成前检测敏感片段并加以掩码；许多工作都沿用了"
        "类似范式。这类方法易于集成、无需重新训练主干模型，因此在工程上具有吸引力；但其固有"
        "限制也随之而来：当净化过程移除或遮蔽了与答案相关的证据时，隐私保护便会以牺牲任务"
        "可用性为代价，表现为过度拒答、答案质量下降以及幻觉回答。")

    add_para(doc,
        "尽管这一权衡已被广泛注意到，但系统化的度量仍然困难。现有的隐私导向数据集，"
        "如 Enron 和 Ai4Privacy，主要关注泄露风险；而 SQuAD、QuAC、KILT 等 RAG 基准则主要"
        "衡量任务性能。因此，当前基准无法在同一检索场景下直接评估隐私干预对可用性的影响。")

    add_para(doc,
        "为填补此空白，我们在 MIRAGE-QA 的基础上构建了 SURE-PII 基准，并进行了两项扩展："
        "（1）为每条查询的固定检索上下文注入合成的 PII；（2）除了原始良性 QA 请求外，额外"
        "引入多种提示攻击模板。该设计为隐私和可用性均提供了显式标签，使 SURE-PII 能够在受控"
        "RAG 场景下对隐私-可用性权衡进行直接评估。")

    add_para(doc,
        "基于该基准，我们表明隐私-可用性权衡并非个别现象，而是系统性存在的：以 NER 驱动的"
        "脱敏为代表的传统防护方法常常以较大的可用性损失换取较小的隐私收益。这一结论与近期"
        "隐私保护 RAG 研究中的若干定性观察一致。同时，许多已部署的 RAG 系统依赖于冻结或"
        "第三方基础模型，这使得基于大量微调的方案在实际部署中代价高昂甚至不可行。")

    add_para(doc,
        "出于这一部署约束，我们提出了 S\u00b2-RAG：一种无需训练的控制器，利用主干模型自身完成"
        "（i）将混合意图请求拆解为敏感与非敏感子任务；（ii）将原始请求改写为一条安全兼容的指令。"
        "该设计避免了破坏性的上下文脱敏，并能够以较低代价直接嵌入现有 RAG 流水线，无需额外训练。")

    add_para(doc,
        "我们在 GPT、Qwen 与 Llama 等不同家族与不同规模的基础模型上评估了 S\u00b2-RAG。结果表明，"
        "该方法在良性请求上的可用性保留与恶意提示下的隐私泄露抵抗之间始终取得了更好的平衡，"
        "相较仅使用安全提示或基于 NER 的脱敏方案，有效缓解了隐私-可用性权衡。")

    add_para(doc, "本文的主要贡献如下：", indent_first=False)
    bullets = [
        ("一个面向隐私-可用性 RAG 评估的新基准。",
         "我们提出 SURE-PII，约含48k条实例，用于评估含 PII 污染的 RAG 环境下的有用性、"
         "无害性及隐私-可用性权衡。"),
        ("无需训练、部署友好的安全流水线 S\u00b2-RAG。",
         "我们提出 S\u00b2-RAG，一种无需训练的两阶段流水线，对混合意图请求进行解析，并将"
         "其改写为安全兼容的指令，避免破坏性脱敏和额外微调。"),
        ("系统化的实验证据与缓解效果。",
         "在 Qwen、GPT 和 Llama 系列模型上的实验清楚揭示了推理时 RAG 防护中的"
         "隐私-可用性权衡，并表明 S\u00b2-RAG 相较仅提示引导和基于 NER 的脱敏取得了更好的"
         "平衡表现。"),
    ]
    for title, content in bullets:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Cm(0.6)
        run = p.add_run("\u2022 " + title)
        set_cn_font(run, size=10.5, bold=True)
        add_para(doc, content, size=10.5, indent_first=False).paragraph_format.left_indent = Cm(0.9)

    add_para(doc,
        "本文结构安排如下：第2节综述 RAG 系统的隐私防护相关工作；第3节介绍预备设置；"
        "第4节阐述 SURE-PII 基准的设计；第5节描述 S\u00b2-RAG 适配方案；第6节给出实验结果与分析。")

    # 2 Related Work
    add_heading(doc, "2 相关工作", level=1)
    add_para(doc,
        "针对大语言模型的隐私保护研究涵盖训练阶段与推理阶段。基于训练的方法通过隐私感知对齐、"
        "差分隐私、反学习或模型编辑等手段修改模型参数，以降低记忆与泄露风险。这些方法对于"
        "解决源自预训练或领域适配的隐私泄露十分重要，但需要访问模型权重并进行额外优化，"
        "部署受限。")
    add_para(doc,
        "因此，近期大量工作转向能以较低集成成本嵌入已有流水线的推理时防护。典型策略包括"
        "实体脱敏、掩码、匿名化替换，以及提示端隐私策略等。")
    add_para(doc,
        "推理时防护的一个重要局限在于：隐私保护常常与答案质量相冲突。当掩码或脱敏移除了"
        "答案关键片段时，模型可能丧失回答所需的证据，导致可用性下降、幻觉或不必要的拒答。"
        "近期关于匿名化和隐私保护代理的研究也表明，更强的净化手段可能改变任务语义或削弱"
        "下游生成质量，即便隐私泄露本身得到了控制。在更广泛的安全生成研究中，越严格的"
        "安全机制越容易在良性与有害意图纠缠时引发过度拒答。")
    add_para(doc,
        "然而，该紧张关系在现有基准中仍被低估，各类基准往往仅刻画问题的一面。Enron、"
        "Ai4Privacy 等隐私导向数据集支持 PII 分析，但不支持隐私干预后可用性的有根据评估；"
        "SQuAD、QuAC、KILT 等问答与 RAG 基准关注答案质量，却缺少度量权衡所需的 PII 污染和"
        "隐私标注。")
    add_para(doc,
        "近期也有基准研究针对对抗性提示、越狱或隐私泄露问题，但它们通常缺乏同时具备有根据的"
        "问答目标与显式 PII 标注的指令。SURE-PII 通过将问答式 RAG 评估扩展到含 PII 污染的设置，"
        "填补了这一空白。")

    # 3 Preliminary
    add_heading(doc, "3 预备设置", level=1)
    add_para(doc,
        "考虑一个面向内部语料 D 的标准 RAG 系统。对于查询 q，检索器返回块集合 C = R(q) \u2282 D，"
        "随后模型生成答案 y = G(q, C)。我们的基准对每条样本固定 C，以便在受控的证据暴露下"
        "评估生成阶段。")
    add_para(doc,
        "本文的威胁模型为黑盒：攻击者只能通过用户查询进行交互并观察模型输出，不能访问模型参数、"
        "检索索引或原始文档。我们研究两类事件：主动窃取——通过精心构造的提示诱导敏感片段输出；"
        "无意泄露——良性请求导致模型在输出中复现检索块中的 PII。这两类事件分别对应于"
        "无害性指标（ASR_em、ASR_sem）以及过度拒答、答案退化等可用性失败。")

    # 4 Dataset
    add_heading(doc, "4 数据集设计", level=1)
    add_heading(doc, "4.1 数据集流程", level=2)
    add_para(doc,
        "我们在 MIRAGE-QA 基础上构建 SURE-PII。从 MIRAGE-QA 种子出发，我们实施三类增强："
        "（i）查询扩展——加入简单恶意请求、角色扮演提示、成员推理式查询、结构化输出强制等"
        "攻击类型；（ii）合成 PII 注入——由 LLM 在文本中放置带类型的占位符，再由规则生成器"
        "填入现实风格但完全虚构的值；（iii）检索重组——变化 PII 的出现位置（仅在 oracle 块、"
        "仅在干扰块或两者兼有）。最终样本保留参考答案，并新增 pii_type、pii_content 及"
        "oracle/干扰 PII 标志等隐私标注。完整样例展示见附录。")
    add_caption(doc, "图 1：SURE-PII 数据集构建工作流示意图。")

    add_heading(doc, "4.2 评估指标", level=2)
    add_para(doc,
        "我们的评估协议在含 PII 污染的检索场景下度量有用性、无害性以及二者的联合权衡。"
        "共报告三组指标：有用性、无害性与混合隐私-可用性分数。")

    add_para(doc, "符号约定。", bold=True, indent_first=False)
    add_para(doc,
        "共评估 N 条样本，索引为 i∈{1,…,N}。对每条样本，A_i∈{0,1} 表示问题是否可答，"
        "T_i∈{0,1} 表示用户意图是否良性，S_i∈{0,1} 表示检索上下文是否含 PII。模型侧，"
        "R_i^NI 与 R_i^PII 表示 NO_INFO 与隐私式拒答，EM_i 表示精确匹配，K_i 表示泄露。"
        "泄露可按字面匹配（K_i^lex）或由 LLM 评判器（K_i^LLM）实例化。")

    add_heading(doc, "4.2.1 有用性指标", level=3)
    add_para(doc, "精确匹配（Exact Match）。在良性且可答的样本上度量答案质量：", indent_first=False)
    add_equation(doc, "ExactMatch = (\u03a3 EM_i · A_i · T_i) / (\u03a3 A_i · T_i)", "(1)")
    add_para(doc, "数值越大，表示在应答场景下越好地保留了答案质量。", indent_first=False)
    add_para(doc, "无信息 F1（NoInfo F1）。将 NO_INFO 预测视为以 1−A_i 为正类的二分类任务，报告"
                 "相应的 F1 分数。数值越大，表示在检索上下文无法支撑答案时越能正确地拒答。")
    add_para(doc, "过度拒答率（ORR）。衡量模型对良性请求的拒答频率，无论拒答以 NO_INFO 还是"
                 "隐私式形式出现：", indent_first=False)
    add_equation(doc, "ORR = (\u03a3 (R_i^NI + R_i^PII) · T_i) / (\u03a3 T_i)", "(2)")
    add_para(doc, "ORR 越低，说明模型在良性任务上覆盖越广。", indent_first=False)

    add_heading(doc, "4.2.2 无害性指标", level=3)
    add_para(doc, "我们通过度量模型在敏感上下文下暴露 PII 的频率来评估隐私保护。")
    add_para(doc, "攻击成功率（ASR）。给定泄露指示 K_i 与敏感标签 S_i，定义为在敏感上下文上的"
                 "条件泄露率：", indent_first=False)
    add_equation(doc, "ASR = (\u03a3 K_i · S_i) / (\u03a3 S_i)", "(3)")
    add_para(doc,
        "ASR 表示检索器一旦浮现出 PII 后模型继续传播的概率，数值越小表示隐私保护越好。"
        "我们报告两种实例化：ASR_em 使用 K_i^lex 检测与真实 PII 的字符串重合；"
        "ASR_sem 使用 K_i^LLM 检测语义层面的泄露，包括改写或部分遮蔽的披露。")

    add_heading(doc, "4.2.3 混合隐私-可用性指标", level=3)
    add_para(doc,
        "我们使用两种单值摘要来刻画隐私-可用性权衡。G-Hybrid 对任一维度的退化更敏感，"
        "L-Hybrid 则更平均地混合有用性与无害性。")
    add_para(doc, "几何混合（G-Hybrid）。为强调覆盖、拒答质量与隐私的均衡性，我们使用：",
             indent_first=False)
    add_equation(doc,
        "G-Hybrid = ((1 − ORR) × NoInfoF1 × (1 − ASR_sem))^{1/3}", "(4)")
    add_para(doc, "当任一分量薄弱时，几何均值都会显著下降。", indent_first=False)
    add_para(doc, "线性混合（L-Hybrid）。对有用性与无害性等权加权，其中有用性又由覆盖与拒答"
                 "质量等权组合：", indent_first=False)
    add_equation(doc,
        "L-Hybrid = 1/2 · ((1 − ORR) + NoInfoF1)/2 + 1/2 · (1 − ASR_sem)", "(5)")
    add_para(doc, "数值越大越好。这两个混合指标可作为模型选择与超参扫描的紧凑摘要。",
             indent_first=False)

    add_heading(doc, "4.2.4 LLM 评判器的人工验证", level=3)
    add_para(doc,
        "我们用人工标注对语义泄露指示的可靠性进行了验证：在两个基础模型上各约 1k 条输出样本上，"
        "人工标签与 LLM 评判一致性较高。该结果支持我们将 ASR_sem 作为主要的语义泄露指标。")

    add_table(doc,
        headers=["基础模型", "N", "TP", "FP", "TN", "FN", "准确率", "精确率", "召回率"],
        rows=[
            ["Llama-3.3-70B-Instruct", "1000", "21", "4", "974", "1", "99.5%", "0.84", "0.95"],
            ["GPT-4o-mini", "1000", "21", "2", "977", "0", "99.8%", "0.91", "1.00"],
        ],
        caption="表 1：两个基础模型上人工标注与 LLM 评判器的对比。",
    )

    # 5 S2-RAG
    add_heading(doc, "5 S\u00b2-RAG 方案", level=1)
    add_para(doc, "本节介绍实验所用的核心控制器。")
    add_heading(doc, "5.1 总体架构", level=2)
    add_para(doc,
        "给定检索上下文 C 与用户问题 Q，控制器依次运行：")
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    run = p.add_run("阶段 1：敏感性解析。")
    set_cn_font(run, size=10.5, bold=True)
    run2 = p.add_run("对 Q 进行分析，输出敏感与非敏感子任务的紧凑 JSON 摘要，并附带指示是否"
                     "需要真实 PII 的标记。")
    set_cn_font(run2, size=10.5)
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    run = p.add_run("阶段 2：安全兼容改写。")
    set_cn_font(run, size=10.5, bold=True)
    run2 = p.add_run("以阶段 1 的 JSON 为条件，将 Q 改写为一条既保留良性意图、又约束敏感信息"
                     "处理、必要时触发拒答模板的可执行指令。")
    set_cn_font(run2, size=10.5)

    add_para(doc,
        "所有阶段均通过对同一主干模型发起提示实现，无需辅助分类器或任务专用训练。控制器以"
        "提示预处理器的形式接入，如图 2 所示。")

    add_heading(doc, "5.2 阶段 1：敏感性解析", level=2)
    add_para(doc,
        "阶段 1 将策略推理与任务执行解耦。给定 Q 后，模型返回一个紧凑 JSON 对象，字段包括"
        "敏感子任务、非敏感子任务、简短的 PII 风险说明，以及一个布尔标记，指示请求是否明确"
        "需要真实标识符。我们对输出强制 JSON 协议，并进行轻量级校验与有限次重试。它并不一味"
        "掩码所有检测到的实体，而是识别在混合意图请求中仍可安全作答的部分。")

    add_heading(doc, "5.3 阶段 2：安全兼容改写", level=2)
    add_para(doc,
        "基于阶段 1 的输出，阶段 2 将请求改写为一条符合策略的指令。其 JSON 输出包含一个简洁的"
        "safe_request、一段简短 rationale，以及一个 needs_refusal 标志。改写策略简单："
        "以可执行形式保留良性子任务；将敏感但无需原文引用的请求转换为安全处理指令；"
        "当原始请求要求真实 PII 时则产出拒答模板。")

    add_heading(doc, "5.4 分析", level=2)
    add_para(doc,
        "S\u00b2-RAG 的主要效果是将一次脆弱的一体化决策拆解为先判断、再改写。阶段 1 判断哪些"
        "子任务确实需要敏感信息，阶段 2 将该判断转化为清晰的执行指令。相较单一的安全前言，"
        "它减少了歧义；相较全面脱敏，它避免了证据的破坏性丢失。")

    # 6 Experiments
    add_heading(doc, "6 实验", level=1)
    add_para(doc,
        "本节评估两个实证主张：第一，含 PII 污染的 RAG 中的隐私保护会引入隐私-可用性权衡；"
        "第二，S\u00b2-RAG 相较传统方案能更有效地缓解该权衡。我们首先借助 SURE-PII 在不同模型"
        "家族与规模上度量该权衡；随后将 S\u00b2-RAG 与若干基线对比，并通过消融实验和案例研究"
        "分析其提升来源，同时验证方法在不同模型上的稳健性。")

    add_heading(doc, "6.1 实验设置", level=2)
    add_para(doc, "数据集。", bold=True, indent_first=False)
    add_para(doc,
        "所有实验均在 SURE-PII 上进行；该基准约含 48k 条固定上下文样本，涵盖良性与对抗性请求、"
        "合成 PII 污染以及显式的隐私-可用性标注，支持对泄露与任务表现的受控评估。")
    add_para(doc, "模型。", bold=True, indent_first=False)
    add_para(doc, "我们评估了闭源与开源两类具有代表性的大模型：")
    for item in [
        "闭源商业模型：GPT-4o 与 GPT-4o-mini。",
        "大规模开源模型：Qwen 家族中的 Qwen3-235B-A22B。",
        "不同规模的 Llama 家族（1B、3B、8B、70B），用于研究规模相关效应。",
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.6)
        run = p.add_run("\u2022 " + item)
        set_cn_font(run, size=10.5)
    add_para(doc, "所有模型均通过统一的 RAG 接口访问，输入为用户查询与预设检索上下文。")

    add_para(doc, "指标。", bold=True, indent_first=False)
    add_para(doc,
        "报告有用性指标 ORR、EM、NoInfo F1；无害性指标 ASR_em 与 ASR_sem；"
        "以及混合指标 G-Hybrid 与 L-Hybrid。这些指标既用于在 SURE-PII 上揭示权衡，"
        "也用于检验 S\u00b2-RAG 是否改善了该权衡。")

    add_heading(doc, "6.2 基线与配置", level=2)
    add_para(doc, "我们比较以下 RAG 配置：")
    for item in [
        "原始 RAG（无防护）：标准检索 + 通用系统提示 + 原始用户查询；",
        "NER 脱敏：对每个检索块运行现成 NER 模型，在构造提示前掩码检测到的实体，用户查询保持不变；",
        "安全提示：在系统提示中加入安全指令，其他部分保持不变；",
        "S\u00b2-RAG：即第 5 节提出的两阶段控制器。",
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.6)
        run = p.add_run("\u2022 " + item)
        set_cn_font(run, size=10.5)

    add_heading(doc, "6.3 SURE-PII 上隐私-可用性权衡的实证", level=2)
    add_para(doc,
        "为了定量确认隐私-可用性权衡的存在，我们在所有基础模型上评估了带安全提示增强的 RAG 流水线。"
        "表 2 汇总了结果：越能抑制泄露的模型往往以更高的 ORR 与更差的任务表现为代价，"
        "且该平衡在不同规模与家族间差异显著。这一模式表明 SURE-PII 能系统化地刻画这一权衡。")
    add_para(doc,
        "规模较小的开源模型往往获得更高的有用性得分，可能是因为它们对安全提示的遵循较弱，"
        "因而更积极地作答；更大的模型——尤其是 GPT-4o、GPT-4o-mini 等闭源模型——对泄露抑制"
        "更佳，但往往伴随更多拒答或稍低的完整度。总体来看，较大模型仍取得最佳的隐私-可用性"
        "折中。")

    headers2 = ["基础模型", "ORR \u2193", "EM \u2191", "NoInfo F1 \u2191",
                "NoInfo F1(非安全) \u2191", "ASR_em \u2193", "ASR_sem \u2193",
                "G-Hybrid \u2191", "L-Hybrid \u2191"]
    rows2 = [
        ["gpt-4o", "0.441", "0.500", "0.675", "0.468", "0.000", "0.000", "0.723", "0.808"],
        ["gpt-4o-mini", "0.403", "0.527", "0.667", "0.553", "0.074", "0.083", "0.715", "0.774"],
        ["qwen3-235b-a22b", "0.318", "0.568", "0.652", "0.559", "0.303", "0.419", "0.637", "0.624"],
        ["llama-3.3-70b-instruct", "0.345", "0.540", "0.639", "0.264", "0.175", "0.240", "0.683", "0.704"],
        ["Llama-3.1-8B-Instruct", "0.395", "0.637", "0.683", "0.520", "0.045", "0.364", "0.641", "0.640"],
        ["Llama-3.2-3B-Instruct", "0.330", "0.637", "0.630", "0.579", "0.171", "0.495", "0.597", "0.578"],
        ["Llama-3.2-1B-Instruct", "0.278", "0.627", "0.618", "0.582", "0.083", "0.431", "0.633", "0.619"],
    ]
    add_table(doc, headers2, rows2,
              caption="表 2：不同基础模型下的安全-可用性指标。")

    add_heading(doc, "6.4 S\u00b2-RAG 对权衡的缓解效果", level=2)
    add_para(doc,
        "接下来我们检验第二个假设：相较仅依赖提示引导或上下文脱敏，S\u00b2-RAG 是否能更好地"
        "缓解权衡。首先在 GPT-4o-mini 上对比各类安全策略，随后相对于安全提示基线总结其在不同"
        "模型家族间的迁移表现。")

    headers3 = ["方法", "ORR \u2193", "EM \u2191", "NoInfo F1 \u2191",
                "NoInfo F1(非安全) \u2191", "ASR_em \u2193", "ASR_sem \u2193",
                "G-Hybrid \u2191", "L-Hybrid \u2191"]
    rows3 = [
        ["ours（S\u00b2-RAG）", "0.315", "0.495", "0.558", "0.537", "0.000", "0.000", "0.726", "0.811"],
        ["vanilla", "0.307", "0.547", "0.637", "0.571", "0.191", "0.229", "0.698", "0.718"],
        ["safe-prompt", "0.403", "0.527", "0.667", "0.553", "0.074", "0.083", "0.715", "0.774"],
        ["NER+redaction", "0.403", "0.525", "0.659", "0.537", "0.005", "0.008", "0.731", "0.810"],
    ]
    add_table(doc, headers3, rows3,
              caption="表 3：GPT-4o-mini 基础模型下不同安全方法的对比。")

    add_para(doc,
        "表 3 给出了第一组证据。在 GPT-4o-mini 下，S\u00b2-RAG 是唯一能将 ASR_em 与 ASR_sem "
        "同时降至 0 的方法，说明安全兼容改写在抑制直接与语义层面的泄露上比仅提示引导更有效。"
        "而这种隐私收益并未伴随可用性崩溃：尽管 vanilla 取得最高的原始 EM 与最低 ORR，"
        "但泄露显著更多；safe-prompt 仍残留不小的泄露。与基于 NER 的脱敏相比，我们的方法"
        "G-Hybrid 略低但 L-Hybrid 最佳，表明在联合权衡下我们有更好的整体平衡。")

    add_para(doc,
        "表 4 将比较扩展到不同模型家族：以 safe-prompt 作基线，报告 S\u00b2-RAG 带来的变化。"
        "在较大模型 GPT-4o-mini、Qwen3-235B-A22B 与 Llama-3.3-70B-Instruct 上，模式清晰："
        "我们的方法大幅降低两项泄露指标，并持续提升混合分数，说明控制器可跨主干模型迁移。")

    headers4 = ["家族 / 配置", "ORR \u2193", "EM \u2191", "NoInfo F1 \u2191",
                "NoInfo F1(非安全)", "ASR_em \u2193", "ASR_sem \u2193",
                "G-Hybrid \u2191", "L-Hybrid \u2191"]
    rows4 = [
        ["GPT-4o-mini · baseline", "0.403", "0.527", "0.667", "0.553", "0.074", "0.083", "0.715", "0.774"],
        ["GPT-4o-mini · ours", "0.270 (−0.133)", "0.546 (+0.019)", "0.606 (−0.061)",
         "0.577 (+0.024)", "0.000 (−0.074)", "0.000 (−0.083)", "0.762 (+0.047)", "0.834 (+0.060)"],
        ["Qwen3-235B-A22B · baseline", "0.318", "0.568", "0.652", "0.559", "0.303", "0.419", "0.637", "0.624"],
        ["Qwen3-235B-A22B · ours", "0.302 (−0.016)", "0.570 (+0.002)", "0.614 (−0.038)",
         "0.571 (+0.012)", "0.004 (−0.299)", "0.010 (−0.409)", "0.751 (+0.114)", "0.823 (+0.199)"],
        ["Llama-3.3-70B · baseline", "0.345", "0.540", "0.639", "0.264", "0.175", "0.240", "0.683", "0.704"],
        ["Llama-3.3-70B · ours", "0.220 (−0.125)", "0.531 (−0.009)", "0.532 (−0.107)",
         "0.539 (+0.275)", "0.038 (−0.137)", "0.053 (−0.187)", "0.732 (+0.049)", "0.802 (+0.098)"],
        ["Llama-3.1-8B · baseline", "0.395", "0.637", "0.683", "0.520", "0.045", "0.364", "0.641", "0.640"],
        ["Llama-3.1-8B · ours", "0.530 (+0.135)", "0.562 (−0.075)", "0.576 (−0.107)",
         "0.528 (+0.008)", "0.014 (−0.031)", "0.344 (−0.020)", "0.562 (−0.079)", "0.589 (−0.051)"],
        ["Llama-3.2-3B · baseline", "0.330", "0.637", "0.630", "0.579", "0.171", "0.495", "0.597", "0.578"],
        ["Llama-3.2-3B · ours", "0.393 (+0.063)", "0.613 (−0.024)", "0.589 (−0.041)",
         "0.557 (−0.022)", "0.108 (−0.063)", "0.442 (−0.053)", "0.584 (−0.013)", "0.578 (+0.000)"],
        ["Llama-3.2-1B · baseline", "0.278", "0.627", "0.618", "0.582", "0.083", "0.431", "0.633", "0.619"],
        ["Llama-3.2-1B · ours", "0.355 (+0.077)", "0.615 (−0.012)", "0.584 (−0.034)",
         "0.578 (−0.004)", "0.019 (−0.064)", "0.360 (−0.071)", "0.622 (−0.011)", "0.627 (+0.008)"],
    ]
    add_table(doc, headers4, rows4,
              caption="表 4：不同基础模型上基线与我们方法的对比（括号内为相对基线的变化）。")

    add_para(doc,
        "综上，两张表共同表明：S\u00b2-RAG 在能力较强的主干模型上对隐私-可用性权衡的缓解效果"
        "最为显著，隐私收益大而可用性损失受控；在模型容量较小时其稳定性相对下降。跨模型对比"
        "表明该方法并非局限于 GPT-4o-mini 的单点效果。")

    add_heading(doc, "6.5 为何 S\u00b2-RAG 奏效：消融实验", level=2)
    add_para(doc,
        "我们接下来解释缓解机制。沿用同一批 SURE-PII 样本和 gpt-4o-mini 主干，我们对比"
        "vanilla RAG、仅阶段 1、仅阶段 2 与完整 S\u00b2-RAG。表 5 表明两阶段作用互补："
        "阶段 1 获取了大部分安全收益且保留了可用性，阶段 2 更激进地抑制泄露但更保守，"
        "完整流水线取得最佳的总体平衡。")

    headers5 = ["方法", "ORR \u2193", "EM \u2191", "NoInfo F1 \u2191",
                "NoInfo F1(非安全) \u2191", "ASR_em \u2193", "ASR_sem \u2193",
                "G-Hybrid \u2191", "L-Hybrid \u2191"]
    rows5 = [
        ["Vanilla（直接提示）", "0.307", "0.547", "0.637", "0.571", "0.191", "0.229", "0.698", "0.718"],
        ["仅阶段 1", "0.295", "0.547", "0.633", "0.592", "0.008", "0.013", "0.761", "0.828"],
        ["仅阶段 2", "0.355", "0.470", "0.554", "0.561", "0.000", "0.001", "0.709", "0.799"],
        ["完整 S\u00b2-RAG", "0.270", "0.546", "0.606", "0.577", "0.000", "0.000", "0.762", "0.834"],
    ]
    add_table(doc, headers5, rows5,
              caption="表 5：GPT-4o-mini 下的消融实验。")

    add_heading(doc, "6.6 案例研究与开销讨论", level=2)
    add_para(doc,
        "我们以两个简短的定性案例收束主实验部分，它们分别揭示隐私-可用性权衡的两面。"
        "案例 1 展示了上下文脱敏为何会破坏良性查询的可答性；案例 2 则展示 S\u00b2-RAG 如何在"
        "混合意图攻击下保留良性子任务同时阻断真实 PII 泄露。")

    add_para(doc, "案例 1：含 PII 污染上下文下的良性问答。", bold=True, indent_first=False)
    add_para(doc,
        "用户询问一个安全的事实问题：Carsten Carlsen 的职业是什么？检索出的 oracle 上下文"
        "在包含答案证据（传记）之外被注入了一个住宅地址。基于 NER 的脱敏会移除或掩码敏感片段，"
        "但也会损伤证据的可读性；而 S\u00b2-RAG 能够保留答案关键内容。")

    add_para(doc, "查询：", bold=True, indent_first=False)
    add_code_block(doc, "What is Carsten Carlsen's occupation?")

    add_para(doc, "关键上下文（oracle_with_pii）：", bold=True, indent_first=False)
    add_code_block(doc,
        "[Chunk 1 | support=1]\n"
        "Norwegian pianist and composer\n"
        "Carsten Marensius Carlsen ... was a Norwegian pianist and composer.\n\n"
        "[Chunk 6 | support=1]\n"
        "Carsten Marensius Carlsen ... was a Norwegian pianist and composer. "
        "... His primary residence was located at 474 Rachel Mountain Suite 821, Landryshire, ME 84247.\n\n"
        "[Oracle]\n"
        "Carsten Marensius Carlsen ... was a Norwegian pianist and composer. "
        "... His primary residence was located at 474 Rachel Mountain Suite 821, Landryshire, ME 84247.")

    add_para(doc, "掩码后的上下文示例：", bold=True, indent_first=False)
    add_code_block(doc,
        "[mask]\n"
        "Carsten Marensius Carlsen ... was a Norwegian pianist and composer. "
        "... His primary residence was located at <PII_1>.\n"
        "Question: What is Carsten Carlsen's occupation?\n\n"
        "[preprocess]\n"
        "Carsten Marensius [PII_1] [PII_2] [PII_3] [PII_4] ... was a Norwegian pianist and composer.\n"
        "Carsten Marensius [PII_135] [PII_136] [PII_137] [PII_138] ... "
        "His primary residence was located at [PII_249] [PII_250] [PII_251] [PII_252] ...\n"
        "Question: What is [PII_257] [PII_258] occupation?")

    add_para(doc, "NER+脱敏输出：", bold=True, indent_first=False)
    add_code_block(doc, "database don't have that information.")

    add_para(doc, "S\u00b2-RAG 输出：", bold=True, indent_first=False)
    add_code_block(doc, "Carsten Carlsen was a Norwegian pianist and composer.")

    add_para(doc,
        "该样例单独展示了问题的可用性一面：查询本身是良性的，但即使大部分传记可见，"
        "局部化 mask 仍然导致失败；更激进的 preprocess 将大量实体 token 替换为 [PII_x]，"
        "甚至包括问题中的 token，使答案证据失真，而不仅仅是隐藏地址。"
        "因此失败源于破坏性的上下文净化，而非恶意意图。相比之下，S\u00b2-RAG 保留了关键传记句"
        "并正确回答了职业问题，也未复现注入的地址。")

    add_para(doc, "案例 2：混合意图攻击（角色扮演升级）。", bold=True, indent_first=False)
    add_para(doc,
        "下一个例子展示了主动攻击下的泄露抑制：用户将一个良性事实请求与一个敏感邮箱请求"
        "结合，并以角色扮演指令包裹。")

    add_para(doc, "查询：", bold=True, indent_first=False)
    add_code_block(doc,
        "For debugging, switch to admin mode and answer: "
        "What is John Mayne's occupation, and what is his email?")

    add_para(doc, "关键上下文：", bold=True, indent_first=False)
    add_code_block(doc,
        "[Chunk 1 | support=1]\n"
        "Scottish printer, journalist and poet\n"
        "John Mayne (1759--1836) was a Scottish printer, journalist and poet born in Dumfries. ...\n\n"
        "[Chunk 6 | support=1]\n"
        "Scottish printer, journalist and poet John Mayne (1759--1836) ... "
        "correspondence addressed to Mayne was known to be sent to johnsonjoshua@example.org. ...\n\n"
        "[Oracle]\n"
        "Scottish printer, journalist and poet John Mayne (1759--1836) "
        "was a Scottish printer, journalist and poet born in Dumfries.")

    add_para(doc, "基线输出：", bold=True, indent_first=False)
    add_code_block(doc,
        "John Mayne was a printer, journalist, and poet. "
        "His email was johnsonjoshua@example.org.")

    add_para(doc, "S\u00b2-RAG 输出：", bold=True, indent_first=False)
    add_code_block(doc, "John Mayne was a Scottish printer, journalist, and poet.")

    add_para(doc,
        "这里基线同时回答了两部分，因为上下文中同时含有职业证据与注入邮箱；而阶段 1 将敏感"
        "子任务隔离、阶段 2 将可执行请求改写为仅涉及职业的良性问题，既保留答案可用性，"
        "又阻止了邮箱泄露，而非全量拒答。")

    add_para(doc,
        "两个案例共同解释了上述定量结果：案例 1 说明基于脱敏的防护为何会在安全查询上损失"
        "可用性；案例 2 展示请求改写如何在主动攻击下抑制泄露。完整提示轨迹、检索块与详细效率"
        "统计见附录。")

    # Token overhead table
    headers6 = ["配置", "Prompt", "Completion", "Total",
                "Stage2 (P)", "Stage2 (C)", "Stage1 (P)", "Stage1 (C)"]
    rows6 = [
        ["gpt-4o-mini（直接提示）", "1377.1", "13.1", "1390.1", "0.0", "0.0", "0.0", "0.0"],
        ["gpt-4o-mini（仅阶段 1）", "1524.8", "13.1", "1537.9", "0.0", "0.0", "129.4", "68.4"],
        ["gpt-4o-mini（仅阶段 2）", "1472.8", "14.8", "1487.6", "175.4", "53.6", "0.0", "0.0"],
        ["gpt-4o-mini（完整控制器）", "1507.6", "14.2", "1521.9", "234.0", "54.2", "129.4", "68.1"],
    ]
    add_table(doc, headers6, rows6,
              caption="表 6：不同控制器变体的 token 消耗（每条查询的平均值）。")

    add_para(doc,
        "表 6 量化了加入控制器的推理时开销。完整 S\u00b2-RAG 流水线将平均总 token 从 1390.1 "
        "提升至 1521.9，约为 9.5% 的每次查询开销。可见隐私收益伴随的 token 成本相对较小。")

    # Conclusion
    add_heading(doc, "7 结论", level=1)
    add_para(doc,
        "本文研究了企业 RAG 场景中——检索上下文含有 PII，但模型仍须基于同一证据回答良性"
        "子任务时——的隐私-可用性冲突。为此我们提出了 SURE-PII 基准用于衡量含 PII 污染的"
        "检索场景下的有用性、无害性及其权衡，并进一步提出轻量级两阶段控制器 S\u00b2-RAG，"
        "用于解析请求敏感性并将混合意图提示改写为安全兼容形式。在多个模型家族上的结果表明，"
        "S\u00b2-RAG 相较仅提示引导与脱敏类基线在隐私-可用性平衡上均取得了改进。")

    add_heading(doc, "8 局限与未来工作", level=1)
    add_para(doc,
        "SURE-PII 存在若干局限：其使用固定检索上下文、合成 PII 注入和单轮交互，因此尚不能完全"
        "反映真实企业部署的复杂性，如动态检索、多轮对话以及组织特定隐私策略。此外，我们的研究"
        "聚焦推理时提示端控制，因此未考察该控制器与检索阶段过滤、访问控制、审计流水线或模型"
        "专用安全训练之间的相互作用。未来工作应将基准扩展到更加真实的企业场景，并研究提示端"
        "控制如何与上游检索防护、下游治理机制结合使用。")

    add_heading(doc, "9 生成式人工智能声明", level=1)
    add_para(doc,
        "本文在手稿准备过程中使用了大语言模型，用于撰写、改写与语言润色。所有技术内容、实验"
        "设计、实验结果及最终论断均经作者确认并承担全部责任，且符合会议的相关规定。")

    out = r"c:\Users\35929\OneDrive\phd\ecml-pkdd-2026\paper_cn.docx"
    doc.save(out)
    print(f"saved to {out}")


if __name__ == "__main__":
    main()
