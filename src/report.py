# -*- coding: utf-8 -*-
"""生成 Word 总结报告（学术论文体例）。"""
from __future__ import annotations

from pathlib import Path

import numpy as np
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from scipy.stats import chi2_contingency, mannwhitneyu

from .data_pipeline import MAJOR3, MAJOR_ORDER, OUT, Q_ORDER
from .docx_utils import (
    add_bullet, add_caption, add_cover, add_figure, add_h, add_page_number_footer,
    add_para, add_rich_para, add_table, add_toc, setup_document,
)

FIG = OUT / "figures"


def f1(x) -> str:
    return f"{float(x):.1f}"


def f2(x) -> str:
    return f"{float(x):.2f}"


def f3(x) -> str:
    return f"{float(x):.3f}"


def pfmt(p: float) -> str:
    return "<0.001" if p < 0.001 else f"{p:.3f}"


def build_report(S: dict, out_path: Path | None = None) -> Path:
    out_path = out_path or (OUT / "期末大作业_报告.docx")
    s1 = S["s1_major"]
    s2 = S["s2_major"]
    juan = S["juan"]
    jraw = S["juan_raw"]
    ab = S["ability"]
    cet = S["cet"]
    q_counts = S["q_counts"]
    q_row = S["q_rowpct"]
    q_col = S["q_colpct"]
    qr = S["q_ranges"]
    sem2 = S["sem2"]
    sem1 = S["sem1"]
    cleaning = S["cleaning"]

    ct = q_counts[MAJOR_ORDER]
    chi2, chi_p, dof, _ = chi2_contingency(ct.values)
    n_total = int(ct.values.sum())
    cramer_v = float(np.sqrt(chi2 / (n_total * (min(ct.shape) - 1))))
    cs_ai_p = mannwhitneyu(
        sem1.loc[sem1.major == "计算机科学与技术", "sem1_avg"],
        sem1.loc[sem1.major == "人工智能", "sem1_avg"],
        alternative="two-sided",
    ).pvalue
    improved_all = int((sem2["pct_change"] > 0).sum())
    improved_all_rate = improved_all / len(sem2) * 100
    slope, intercept = np.polyfit(sem2["sem1_gpa"], sem2["sem2_gpa"], 1)
    r_sem = float(np.corrcoef(sem2["sem1_gpa"], sem2["sem2_gpa"])[0, 1])
    overall_gpa = sem2["sem2_gpa"].mean()
    overall_med = sem2["sem2_gpa"].median()

    doc = setup_document()
    add_page_number_footer(doc)
    add_cover(doc)

    # ==================================================================
    # 摘要
    # ==================================================================
    add_h(doc, "摘要", 1)
    add_para(
        doc,
        f"本文以 2025 级计算机大类 {cleaning['raw_assign']} 名学生的专业分流结果与大一学年绩点数据为样本，"
        "构建了数据清洗、跨表关联、指标设计与统计检验的分析流程。针对分流排名表缺少一卡通号的问题，"
        "利用参考可视化文件中保留的学号—绩点—排名映射恢复关联，并通过逐条绩点比对与分流比例复现进行校验，"
        f"最终得到 {cleaning['sem1_final']} 名非港澳台学生的大一上数据与 {cleaning['sem2_final']} 名三专业学生的大一下数据。"
        "分析结果表明：首修平均分分层与分流专业显著相关（Cramér's V=0.402），Q1 层 80.9% 进入网络空间安全，"
        "Q4 层 50.5% 进入计算机科学与技术；四专业平均分呈三档结构，网络空间安全组内极差 39.76 分；"
        "大一下三专业绩点为计算机 3.658、人工智能 3.575、软件工程 3.129，计算机与人工智能差异不显著（p=0.375），"
        "软件工程显著偏低（p<0.001）；竞争强度呈结构分化，计算机以绩点与 CET-4 为主，人工智能以 CET-6 与低挂科率为主，"
        "软件工程各维度均较低。本文最后讨论了分流结构、专业差异与数据局限。",
    )
    add_para(doc, "关键词：专业分流；成绩分层；绩点；竞争强度；数据可视化", indent=False, bold=True)

    doc.add_page_break()
    add_h(doc, "目录", 1)
    add_toc(doc)
    doc.add_page_break()

    # ==================================================================
    # 1 引言
    # ==================================================================
    add_h(doc, "1 引言", 1)
    add_h(doc, "1.1 研究背景", 2)
    add_para(
        doc,
        "大类招生与专业分流是高校本科培养的常见制度。学生依据大一学年综合成绩、志愿与名额进入专业，"
        "分流结果同时反映学业水平与专业偏好。现有讨论多集中于专业热度与录取分数，对分流前后的成绩结构"
        "缺乏系统的定量描述。本文以 2025 级计算机大类为对象，分析分流入口的成绩分层、四专业的成绩分布，"
        "以及大一下三专业的绩点与竞争强度差异。",
    )
    add_para(
        doc,
        "本文不涉及分流政策的规范评价，仅作描述性与关联性分析。分析单元为学生个体，统计层级为专业；"
        "数据覆盖大一上结束时的分流结果与首修成绩，以及大一学年结束时的累计绩点、平均分、CET-4/6 与不及格门数。",
    )

    add_h(doc, "1.2 研究问题", 2)
    add_para(doc, "本文关注三个问题：", indent=True)
    add_bullet(doc, "大一上成绩分层与分流专业之间是否存在稳定关联？")
    add_bullet(doc, "四专业的成绩分布（均值、极值、离散度）有何差异？")
    add_bullet(doc, "大一下三专业的绩点与竞争强度如何分化？")

    add_h(doc, "1.3 技术路线", 2)
    add_para(
        doc,
        "数据读取使用 openpyxl，清洗与统计使用 pandas、numpy 与 scipy，静态图使用 matplotlib，"
        "交互图使用 Plotly，报告由 python-docx 生成。全部流程封装于 analysis.py，可按 README 的说明一键复现。",
    )

    # ==================================================================
    # 2 数据
    # ==================================================================
    add_h(doc, "2 数据来源与统计口径", 1)
    add_h(doc, "2.1 数据文件", 2)
    add_para(
        doc,
        "数据包括分流公示表、分流综合排名表与三个专业的大一学年累计绩点表，规模与字段见表 1。",
    )
    add_table(
        doc,
        ["文件", "记录数", "关键字段", "用途"],
        [
            ["JS专业分流情况公示.xlsx", "377", "序号、一卡通号、录取院系、录取专业", "专业标签（四专业）"],
            ["JS 分流综合排名参考.xlsx", "373 + 4", "总排名、综合测评成绩、首修总平均绩点、总学分、首修总平均分", "大一上成绩与分层"],
            ["2025级计算机累计绩点.xlsx", "113", "一卡通号、学年绩点、平均分、CET4/6、不及格门数", "大一下（计算机）"],
            ["25级 人工智能 绩点.xlsx", "101", "同上", "大一下（人工智能）"],
            ["25级 软件 绩点.xlsx", "95", "同上", "大一下（软件工程）"],
        ],
        widths=[4.6, 1.8, 6.4, 3.6],
        caption="表 1  数据文件与用途",
        font_size=8.3,
        first_col_left=True,
    )

    add_h(doc, "2.2 字段与口径", 2)
    add_para(
        doc,
        "绩点为 5.0 制，平均分为百分制；CET 成绩为 0 表示缺考或未报考；不及格门数按计划课程口径统计；"
        "成绩类指标统一取首修口径，以降低重修刷分的影响。",
    )
    add_para(
        doc,
        "学分口径是反推单学期成绩的基础：大一上总学分 23.75，大一学年累计学分 48，故大一下单学期学分为 "
        "48 − 23.75 = 24.25。三张专业表的首修总绩点和均按 48 学分计，可与大一上 23.75 学分逐人相减。",
    )
    add_para(
        doc,
        "分层以大一上首修平均分为基准，按等人数四分位划分 Q1–Q4，Q1 为最低 25%，Q4 为最高 25%。"
        "选择平均分而非综合测评成绩，是因为平均分连续可比，且参考图的分层区间（52.3–94.8）与平均分一致。",
    )

    # ==================================================================
    # 3 清洗
    # ==================================================================
    add_h(doc, "3 数据清洗与关联", 1)
    add_h(doc, "3.1 学号—成绩关联", 2)
    add_para(
        doc,
        "分流表含学号与专业但不含成绩，排名表含成绩但不含学号，二者无法按行号直接拼接。"
        "本文从参考可视化 gpa_3d.html 的 Plotly 数据中解析出 372 条（学号, 大一上绩点, 绩点排名, 专业）记录，"
        "按绩点降序与排名表逐条比对：372 个绩点值完全一致（最大误差小于 1e-4），专业字段与分流表一致。"
        "参考图遗漏综合排名第 1 的学生 213253756（绩点 4.4463，平均分 94.7578），补回后得到 373 人的完整关联表。",
    )
    add_para(
        doc,
        "关联结果可用分流比例交叉验证：恢复后的数据中，Q4 层进入计算机的比例为 47/93 = 50.5%，"
        "Q1 层进入网络空间安全的比例为 76/94 = 80.9%，与参考图的 50.5% 和 81.7% 一致（后者差异来自参考图 371 人的样本量）。"
        "参考图仅用于建立关联与结果校验，所有统计量均由原始 Excel 重新计算。",
    )

    add_h(doc, "3.2 转专业识别", 2)
    add_para(
        doc,
        f"大一下三表共 {cleaning['sem2_raw']} 条有效记录。与分流名单按一卡通号匹配后，{cleaning['transfer']} 人不在 2025 级分流名单中，"
        f"按转专业或外专业进入剔除。该群体中 {cleaning['transfer_fail5']} 人未通过计划课程数达到 5 门及以上（最多 15 门），"
        "与“未通过门数过多者为转专业”的说明一致；其余人虽挂科较少，但同样不属于本级分流，仍按名单口径剔除。",
    )
    add_para(
        doc,
        "保留的 255 名本级学生中，253 人未通过课程数为 0，2 人为 1 门，无人达到 5 门及以上。"
        "按名单剔除与按未通过门数剔除在本数据上结果一致：挂科较多者集中于转专业群体，本级学生中不存在该情形，"
        "故 2 名挂 1 门的学生予以保留。",
    )
    add_para(
        doc,
        "另剔除港澳台学生 4 人（单独招生，无综合排名；其中 2 人见于大一下表）、计算学分为 23.75 的 1 人"
        "（未完成大一下，无法反推单学期成绩）、以及软件表中 1 名 24 级学号学生（213240179，非本级）。",
    )

    add_h(doc, "3.3 缺失、重复与异常", 2)
    add_para(
        doc,
        "人工智能表尾部存在一行重复表头，按一卡通号必须为纯数字过滤；各表末尾空行同法处理。"
        "计算机专业 CET4 有 3 人为 0 分（缺考），CET6 整列为 0（数据未提供），均按缺失处理，不纳入均分与通过率。"
        "清洗后绩点与平均分无缺失。",
    )
    add_para(
        doc,
        "上述处理遵循“无法确认含义的 0 值按缺失处理、无法确认归属的记录直接剔除”的原则，避免不同口径混用。",
    )

    add_h(doc, "3.4 清洗结果", 2)
    add_table(
        doc,
        ["步骤", "规则", "处理", "人数", "剩余"],
        [
            ["原始分流", "公示名单", "保留", "377", "377"],
            ["港澳台", "无综合排名", "剔除", "4", "373"],
            ["大一上关联", "参考 HTML + 排名表校验", "保留", "373", "373"],
            ["大一下原始", "三专业累计绩点表", "保留", str(cleaning["sem2_raw"]), str(cleaning["sem2_raw"])],
            ["转专业/外专业", "不在分流名单", "剔除", str(cleaning["transfer"]), "255"],
            ["港澳台（大一下）", "无大一上成绩", "剔除", "2", "253"],
            ["未完成学期", "计算学分=23.75", "剔除", "1", "252"],
            ["最终样本", "—", "—", "—", f"{cleaning['sem1_final']} / {cleaning['sem2_final']}"],
        ],
        widths=[3.2, 5.6, 1.8, 2.4, 3.0],
        caption="表 2  清洗流程与样本量",
        font_size=8.4,
        first_col_left=True,
    )

    # ==================================================================
    # 4 指标
    # ==================================================================
    add_h(doc, "4 指标构建", 1)
    add_h(doc, "4.1 单学期绩点的反推", 2)
    add_para(doc, "三张专业表提供的是大一学年累计值，需按学分加权反推大一下单学期成绩：", indent=True)
    add_para(
        doc,
        "GPA_大一下 = (GPA_学年 × 48 − GPA_大一上 × 23.75) ÷ 24.25",
        indent=False, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    add_para(
        doc,
        f"平均分同式。反推值域为 1.31–4.51，均值 {f2(overall_gpa)}，中位数 {f2(overall_med)}，未出现越界值；"
        "反推值与学年累计绩点的相关系数为 0.968。该式假设两学期学分严格按 23.75/24.25 划分、绩点按学分线性加权，"
        "缓考、重修或学分替代会引入偏差，因此后文比较以专业间的相对差异为主，不追求小数点后的绝对精度。",
    )

    add_h(doc, "4.2 能力指数", 2)
    add_para(doc, "能力指数定义为三个分项的加权百分位：", indent=True)
    add_para(
        doc,
        "Ability = 0.60 × Pct(GPA_大一下) + 0.20 × Pct(Avg_大一下) + 0.20 × Pct(CET4)",
        indent=False, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    add_para(
        doc,
        "其中 Pct 为在 252 人样本内的百分位（0–100）。绩点与平均分的相关系数为 0.996，故绩点权重较高；"
        "CET4 提供英语维度的独立信息。CET6 因计算机专业整列缺失，不进入主指数，避免系统性低估。"
        "CET4 缺考的 3 名计算机学生按样本中位数填补后再计算百分位。",
    )

    add_h(doc, "4.3 竞争强度指数", 2)
    add_para(
        doc,
        "本文将“卷”操作化为竞争强度，并区分绩点维度与综合维度：",
    )
    add_bullet(doc, "绩点卷度 = 0.40 × 绩点水平 + 0.30 × 高绩点密度 + 0.30 × 低分反向；")
    add_bullet(doc, "综合卷度 = 0.30 × 绩点水平 + 0.20 × 高绩点密度 + 0.15 × 低分反向 + 0.20 × 英语水平 + 0.15 × 挂科反向。")
    add_para(
        doc,
        "各分项按绝对锚点归一化到 0–100：绩点水平以 3.0 为 0、4.0 为 100；高绩点密度以 0% 为 0、40% 为 100；"
        "低分反向以 50% 为 0、0% 为 100；英语水平以 CET4 500 分为 0、650 分为 100；挂科反向以 20% 为 0、0% 为 100。"
        "采用绝对锚点而非三专业 min–max，可避免端点被强制为 0 与 100 的机械结果。",
    )
    add_para(
        doc,
        "该指数为探索性构造，权重带有主观性。等权（各 20%）敏感性检验下三专业排序不变（68.2、66.8、28.8），"
        "说明排序结论不依赖特定权重。",
    )

    add_h(doc, "4.4 成绩分层", 2)
    add_para(
        doc,
        f"按大一上平均分等人数四分得到 Q1–Q4，人数分别为 94、93、93、93。区间为："
        f"Q1 {qr['Q1（低）'][0]:.1f}–{qr['Q1（低）'][1]:.1f}；Q2 {qr['Q2'][0]:.1f}–{qr['Q2'][1]:.1f}；"
        f"Q3 {qr['Q3'][0]:.1f}–{qr['Q3'][1]:.1f}；Q4 {qr['Q4（高）'][0]:.1f}–{qr['Q4（高）'][1]:.1f}。"
        "分层边界与参考图的 81.7/85.8/89.1 基本一致，差异来自样本量（373 与 371）与四舍五入。",
    )

    # ==================================================================
    # 5 大一上
    # ==================================================================
    add_h(doc, "5 大一上：成绩分层与专业分流", 1)
    add_h(doc, "5.1 四专业成绩分布", 2)
    add_para(
        doc,
        f"表 3 报告四专业首修平均分的描述统计。计算机为 {f2(s1.loc['计算机科学与技术','mean_avg'])}、"
        f"人工智能 {f2(s1.loc['人工智能','mean_avg'])}、软件工程 {f2(s1.loc['软件工程','mean_avg'])}、"
        f"网络空间安全 {f2(s1.loc['网络空间安全','mean_avg'])}。计算机与人工智能的均值差为 "
        f"{f2(s1.loc['计算机科学与技术','mean_avg'] - s1.loc['人工智能','mean_avg'])} 分，"
        f"Mann–Whitney U 检验 p={pfmt(cs_ai_p)}，差异不显著；软件工程与网络空间安全依次低于前两者。"
        "四专业呈三档结构：计算机/人工智能、软件工程、网络空间安全。",
    )
    add_table(
        doc,
        ["专业", "人数", "均值", "中位数", "标准差", "最低", "最高", "极差"],
        [
            [
                m,
                int(s1.loc[m, "n"]),
                f2(s1.loc[m, "mean_avg"]),
                f2(s1.loc[m, "median_avg"]),
                f2(s1.loc[m, "std_avg"]),
                f2(s1.loc[m, "min_avg"]),
                f2(s1.loc[m, "max_avg"]),
                f2(s1.loc[m, "range_avg"]),
            ]
            for m in MAJOR_ORDER
        ],
        widths=[3.6, 1.4, 1.9, 1.9, 1.9, 1.9, 1.9, 1.9],
        caption="表 3  四专业首修平均分统计（n=373）",
        font_size=8.4,
        first_col_left=True,
    )
    add_para(
        doc,
        f"极值方面，计算机最高 {f2(s1.loc['计算机科学与技术','max_avg'])}、最低 {f2(s1.loc['计算机科学与技术','min_avg'])}，"
        f"极差 {f2(s1.loc['计算机科学与技术','range_avg'])}；人工智能 "
        f"{f2(s1.loc['人工智能','max_avg'])}/{f2(s1.loc['人工智能','min_avg'])}，极差 {f2(s1.loc['人工智能','range_avg'])}；"
        f"软件工程 {f2(s1.loc['软件工程','max_avg'])}/{f2(s1.loc['软件工程','min_avg'])}，极差 {f2(s1.loc['软件工程','range_avg'])}；"
        f"网络空间安全 {f2(s1.loc['网络空间安全','max_avg'])}/{f2(s1.loc['网络空间安全','min_avg'])}，"
        f"极差 {f2(s1.loc['网络空间安全','range_avg'])}，为计算机的 3.7 倍。"
        "网络空间安全的最高分与计算机仅差 2.75 分，最低分低 31.69 分，组内异质性显著高于其他专业。",
    )
    add_figure(doc, FIG / "fig2_box_sem1.png", 14.0, "图 1  四专业首修平均分分布（n=373）")
    add_figure(doc, FIG / "fig4_extremes.png", 15.6, "图 2  四专业首修平均分与三专业大一下绩点的极值区间")

    add_h(doc, "5.2 分层与专业流向", 2)
    add_para(
        doc,
        f"图 3 与表 4 给出分层到专业的流向。四层人数为 94/93/93/93，四专业人数为 97/74/82/120，合计 {n_total} 人。"
        "整体呈上层向右上、下层向右下的分布：Q4 主要流向计算机与人工智能，Q1 主要流向网络空间安全与软件工程。",
    )
    add_figure(doc, FIG / "fig1_sankey_sem1.png", 15.8, "图 3  首修平均分分层与专业流向（n=373）")
    add_table(
        doc,
        ["分层（区间）", "计算机", "人工智能", "软件工程", "网络空间安全", "合计"],
        [
            [
                f"{q}\n{qr[q][0]:.1f}–{qr[q][1]:.1f}",
                f"{int(q_counts.loc[q,'计算机科学与技术'])}\n({f1(q_row.loc[q,'计算机科学与技术'])}%)",
                f"{int(q_counts.loc[q,'人工智能'])}\n({f1(q_row.loc[q,'人工智能'])}%)",
                f"{int(q_counts.loc[q,'软件工程'])}\n({f1(q_row.loc[q,'软件工程'])}%)",
                f"{int(q_counts.loc[q,'网络空间安全'])}\n({f1(q_row.loc[q,'网络空间安全'])}%)",
                int(q_counts.loc[q, "合计"]),
            ]
            for q in Q_ORDER
        ]
        + [
            [
                "合计",
                int(q_counts["计算机科学与技术"].sum()),
                int(q_counts["人工智能"].sum()),
                int(q_counts["软件工程"].sum()),
                int(q_counts["网络空间安全"].sum()),
                n_total,
            ]
        ],
        widths=[3.4, 2.6, 2.6, 2.6, 3.0, 2.0],
        caption="表 4  分层 × 专业交叉表（人数 / 层内占比）",
        font_size=8.3,
        first_col_left=True,
    )
    add_para(
        doc,
        "Q1 的 94 人中，76 人（80.9%）进入网络空间安全、18 人（19.1%）进入软件工程，计算机与人工智能为 0 人。"
        "Q2 中软件工程 28 人（30.1%）最多，计算机 21、人工智能 20、网络空间安全 24。"
        "Q3 中计算机 29 人（31.2%）、人工智能 25（26.9%）、软件工程 25（26.9%）、网络空间安全 14（15.1%）。"
        "Q4 中计算机 47 人（50.5%）、人工智能 29（31.2%），两者合计 81.7%；网络空间安全 6 人（6.5%）。",
    )
    add_para(
        doc,
        "列百分比显示，计算机 48.5% 来自 Q4、29.9% 来自 Q3、21.6% 来自 Q2、0% 来自 Q1；"
        "人工智能为 39.2%/33.8%/27.0%/0%；软件工程为 13.4%/30.5%/34.1%/22.0%；"
        "网络空间安全为 5.0%/11.7%/20.0%/63.3%。",
    )
    add_para(
        doc,
        f"卡方检验：χ²={chi2:.1f}，df={dof}，p={pfmt(chi_p)}，Cramér's V={cramer_v:.3f}。"
        "分层与专业并非弱相关，成绩分层越低，进入网络空间安全的概率越高；分层越高，进入计算机与人工智能的概率越高。",
    )
    add_figure(doc, FIG / "fig10_q_heatmap.png", 12.0, "图 4  分层 × 专业的层内占比矩阵")

    add_h(doc, "5.3 分层的制度解释与边界", 2)
    add_para(
        doc,
        "分流由综合测评成绩、志愿与名额共同决定。综合测评以学业成绩为主体，因此成绩分层会向分流结果传导；"
        "计算机与人工智能报名热度高、名额有限，形成事实上的进入门槛；网络空间安全名额较多、热度较低，"
        "承接了较大比例的中低分层学生。",
    )
    add_para(
        doc,
        "网络空间安全的最高分并不低而最低分很低，说明该专业同时接收了主动选择的高分学生与竞争中落选的中低分学生。"
        "其较高的组内方差源于入口结构，而非教学质量。",
    )
    add_para(
        doc,
        "需注意两点。其一，本文仅识别相关关系：综合测评中的其他加分、志愿顺序与名额配置均可能影响结果，"
        "不能据此作单变量因果解释。其二，专业均值受入口结构影响，不宜以均值对专业作整体评价；"
        "网络空间安全的头部学生平均分达 92.01，均值主要被左尾拉低。",
    )

    # ==================================================================
    # 6 大一下
    # ==================================================================
    add_h(doc, "6 大一下：三专业绩点与竞争强度", 1)
    add_h(doc, "6.1 总体变化与向均值回归", 2)
    add_para(
        doc,
        f"252 名学生大一下单学期绩点均值为 {f3(overall_gpa)}、中位数为 {f3(overall_med)}。"
        f"与大一上相比，三专业均下降：计算机 −{abs(s2.loc['计算机科学与技术','mean_d_gpa']):.3f}、"
        f"人工智能 −{abs(s2.loc['人工智能','mean_d_gpa']):.3f}、软件工程 −{abs(s2.loc['软件工程','mean_d_gpa']):.3f}。"
        "跨学期的绝对分数受课程难度与给分尺度影响，解释时应以相对位置为主。",
    )
    add_para(
        doc,
        f"图 5 给出两学期绩点的联合分布。相关系数 r={r_sem:.3f}，回归方程为 y = {slope:.2f}x {intercept:+.2f}；"
        "斜率大于 1、截距为负，表明低分段下降更多、高分段下降较少，呈向均值回归。"
        f"252 人中有 {improved_all} 人（{improved_all_rate:.1f}%）的大一下百分位高于大一上，"
        "绝对绩点下降与相对排名上升可以同时发生。",
    )
    add_figure(doc, FIG / "fig5_sem1_sem2_scatter.png", 11.5, "图 5  大一上与大一下绩点的联合分布")

    add_h(doc, "6.2 三专业绩点比较", 2)
    add_para(
        doc,
        f"表 5 报告三专业大一下单学期绩点。计算机均值 {f3(s2.loc['计算机科学与技术','mean_gpa'])}、"
        f"人工智能 {f3(s2.loc['人工智能','mean_gpa'])}、软件工程 {f3(s2.loc['软件工程','mean_gpa'])}。"
        f"Kruskal–Wallis 检验 H={S['tests'][1]['stat']:.2f}，p={pfmt(S['tests'][1]['p'])}。"
        "两两比较（Bonferroni 校正）显示：计算机与人工智能 p=0.375，差异不显著；计算机与软件工程 p<0.001；"
        "人工智能与软件工程 p<0.001。三专业实际分为两档：计算机/人工智能、软件工程。",
    )
    add_table(
        doc,
        ["专业", "人数", "均值", "中位数", "标准差", "最低", "最高", "极差"],
        [
            [
                m,
                int(s2.loc[m, "n"]),
                f3(s2.loc[m, "mean_gpa"]),
                f3(s2.loc[m, "median_gpa"]),
                f3(s2.loc[m, "std_gpa"]),
                f3(s2.loc[m, "min_gpa"]),
                f3(s2.loc[m, "max_gpa"]),
                f2(s2.loc[m, "range_gpa"]),
            ]
            for m in MAJOR3
        ],
        widths=[3.6, 1.4, 1.9, 1.9, 1.9, 1.9, 1.9, 1.9],
        caption="表 5  三专业大一下单学期绩点统计（n=252）",
        font_size=8.4,
        first_col_left=True,
    )
    add_para(
        doc,
        f"分布形态的差异大于均值差异。高绩点率（≥4.0）：计算机 {f1(s2.loc['计算机科学与技术','top_rate'])}%、"
        f"人工智能 {f1(s2.loc['人工智能','top_rate'])}%、软件工程 {f1(s2.loc['软件工程','top_rate'])}%；"
        f"低绩点率（<3.0）：计算机 {f1(s2.loc['计算机科学与技术','low_rate'])}%、"
        f"人工智能 {f1(s2.loc['人工智能','low_rate'])}%、软件工程 {f1(s2.loc['软件工程','low_rate'])}%。"
        f"软件工程最高分 {f3(s2.loc['软件工程','max_gpa'])} 与计算机 {f3(s2.loc['计算机科学与技术','max_gpa'])} 接近，"
        f"最低分 {f3(s2.loc['软件工程','min_gpa'])}，极差 {f2(s2.loc['软件工程','range_gpa'])} 为三专业最大。"
        "其低均值主要来自左尾，而非头部缺失。",
    )
    add_figure(doc, FIG / "fig3_box_sem2.png", 13.5, "图 6  三专业大一下单学期绩点分布（n=252）")
    add_para(
        doc,
        "上述结果与入口结构一致：计算机与人工智能在 Q3/Q4 集中，软件工程接收较多 Q1/Q2 学生，网络空间安全为 Q1 的主要承接者。"
        "入口结构在大一下得到延续，但个体层面仍存在向上流动，软件工程的最高分与计算机接近即为证据。",
    )

    add_h(doc, "6.3 竞争强度的多维结构", 2)
    add_para(
        doc,
        f"表 6 与图 7 报告竞争强度。绩点卷度：计算机 {f1(juan.loc['计算机科学与技术','绩点卷度'])}、"
        f"人工智能 {f1(juan.loc['人工智能','绩点卷度'])}、软件工程 {f1(juan.loc['软件工程','绩点卷度'])}；"
        f"综合卷度：{f1(juan.loc['计算机科学与技术','综合卷度'])}、{f1(juan.loc['人工智能','综合卷度'])}、"
        f"{f1(juan.loc['软件工程','综合卷度'])}。计算机与人工智能的综合得分仅差 2.6 分，但构成不同："
        "计算机在绩点水平、高绩点密度与 CET4 上占优；人工智能在 CET6 覆盖、CET6 均分与挂科率上占优；"
        "软件工程各维度均低。",
    )
    add_table(
        doc,
        ["专业", "平均绩点", "高绩点率", "低绩点率", "CET4均分", "挂科率", "绩点卷度", "综合卷度"],
        [
            [
                m,
                f3(jraw.loc[m, "平均绩点"]),
                f"{f1(jraw.loc[m, '高绩点率(≥4.0)'])}%",
                f"{f1(jraw.loc[m, '低绩点率(<3.0)'])}%",
                f1(jraw.loc[m, "CET4均分"]),
                f"{f1(jraw.loc[m, '挂科率'])}%",
                f1(juan.loc[m, "绩点卷度"]),
                f1(juan.loc[m, "综合卷度"]),
            ]
            for m in MAJOR3
        ],
        widths=[3.3, 1.9, 1.9, 1.9, 1.9, 1.7, 1.9, 1.9],
        caption="表 6  三专业竞争强度指标与综合得分",
        font_size=8.2,
        first_col_left=True,
    )
    add_figure(doc, FIG / "fig7_juan_radar.png", 9.6, "图 7  三专业竞争强度分项雷达图")
    add_para(
        doc,
        "因此，单一竞争强度排名不足以描述专业差异。计算机为绩点驱动型竞争，人工智能为英语与低挂科驱动型，"
        "软件工程则表现为低均值、高分化与较高挂科率的组合。三种形态对应不同的学生体验与支持策略。",
    )

    add_h(doc, "6.4 能力与英语", 2)
    add_para(
        doc,
        f"能力指数均值：计算机 {f2(ab.loc['计算机科学与技术','mean'])}、人工智能 {f2(ab.loc['人工智能','mean'])}、"
        f"软件工程 {f2(ab.loc['软件工程','mean'])}；能力指数≥80 的比例分别为 "
        f"{f1(ab.loc['计算机科学与技术','top20_rate'])}%、{f1(ab.loc['人工智能','top20_rate'])}%、"
        f"{f1(ab.loc['软件工程','top20_rate'])}%。计算机与人工智能接近，软件工程的差距主要来自头部厚度。",
    )
    add_table(
        doc,
        ["专业", "人数", "能力均值", "中位数", "标准差", "≥80 人数", "≥80 占比"],
        [
            [
                m,
                int(ab.loc[m, "n"]),
                f2(ab.loc[m, "mean"]),
                f2(ab.loc[m, "median"]),
                f2(ab.loc[m, "std"]),
                int(ab.loc[m, "top20"]),
                f"{f1(ab.loc[m, 'top20_rate'])}%",
            ]
            for m in MAJOR3
        ],
        widths=[3.8, 1.4, 2.2, 2.1, 2.1, 2.2, 2.6],
        caption="表 7  三专业能力指数统计",
        font_size=8.4,
        first_col_left=True,
    )
    add_figure(doc, FIG / "fig8_ability.png", 14.8, "图 8  三专业能力指数经验分布与高能力占比")
    add_para(
        doc,
        f"CET4 均分（有成绩者）：计算机 {f1(cet.loc['计算机科学与技术','cet4_mean'])}、"
        f"人工智能 {f1(cet.loc['人工智能','cet4_mean'])}、软件工程 {f1(cet.loc['软件工程','cet4_mean'])}，"
        "425 分通过率均为 100%。CET6 的差异更明显：人工智能 74.3%（55 人）有成绩，均分 525.2，通过率 94.5%；"
        "软件工程 82.9%（68 人），均分 495.5，通过率 88.2%；计算机数据缺失。"
        "软件工程 CET6 覆盖率最高，但均分与通过率最低，覆盖率与成绩水平不一致。",
    )
    add_table(
        doc,
        ["专业", "CET4均分", "CET4≥425", "CET6有成绩", "CET6均分", "CET6≥425", "挂科率"],
        [
            [
                m,
                f1(cet.loc[m, "cet4_mean"]),
                f"{f1(cet.loc[m, 'cet4_pass'])}%",
                "—" if m == "计算机科学与技术" else f"{f1(cet.loc[m, 'cet6_rate'])}%",
                "—" if m == "计算机科学与技术" else f1(cet.loc[m, "cet6_mean"]),
                "—" if m == "计算机科学与技术" else f"{f1(cet.loc[m, 'cet6_pass'])}%",
                f"{f1(s2.loc[m, 'fail_rate'])}%",
            ]
            for m in MAJOR3
        ],
        widths=[3.2, 2.0, 2.0, 2.3, 2.0, 2.1, 2.2],
        caption="表 8  三专业英语与挂科情况（CET4 均分仅统计有成绩者）",
        font_size=8.2,
        first_col_left=True,
    )
    add_figure(doc, FIG / "fig6_cet.png", 15.6, "图 9  CET-4 成绩分布与 CET-6 成绩覆盖")

    add_h(doc, "6.5 相对排名变动", 2)
    add_para(
        doc,
        f"以 252 人样本内百分位计，平均变化为计算机 {f2(S['rank_change'].loc['计算机科学与技术','mean_pct_change'])}、"
        f"人工智能 {f2(S['rank_change'].loc['人工智能','mean_pct_change'])}、软件工程 "
        f"{f2(S['rank_change'].loc['软件工程','mean_pct_change'])}；相对进步比例分别为 "
        f"{f1(S['rank_change'].loc['计算机科学与技术','improved_rate'])}%、"
        f"{f1(S['rank_change'].loc['人工智能','improved_rate'])}%、"
        f"{f1(S['rank_change'].loc['软件工程','improved_rate'])}%。"
        "软件工程相对位次上升，但绝对绩点与低绩点率仍最差，相对进步不等于绝对追赶。",
    )
    add_table(
        doc,
        ["专业", "平均百分位变化", "中位数变化", "相对进步比例", "Top10 人数"],
        [
            [
                m,
                f"{S['rank_change'].loc[m,'mean_pct_change']:+.2f}",
                f"{S['rank_change'].loc[m,'median_pct_change']:+.2f}",
                f"{f1(S['rank_change'].loc[m,'improved_rate'])}%",
                int(S["rank_change"].loc[m, "top10"]),
            ]
            for m in MAJOR3
        ],
        widths=[4.2, 3.2, 3.0, 3.2, 2.8],
        caption="表 9  三专业大一下相对排名变化",
        font_size=8.4,
        first_col_left=True,
    )
    add_para(
        doc,
        "计算机相对位次下降与其高分段密度有关：同伴越强，维持位次的难度越大；软件工程同伴分布更分散，"
        "个体位次上升的概率更高。讨论竞争强度时需同时报告绝对水平与相对位置。",
    )

    # ==================================================================
    # 7 讨论
    # ==================================================================
    add_h(doc, "7 讨论", 1)
    add_h(doc, "7.1 分流结构与可逆性", 2)
    add_para(
        doc,
        "成绩分层与专业选择高度匹配，降低了学生与专业之间的错配；但 Q1 层无人进入计算机与人工智能，"
        "网络空间安全承接 63.3% 的 Q1 学生，若结构长期固化，可能强化“低分—低期待—低投入”的循环。"
        "分流制度的关键不是取消分层，而是保持通道可逆：转专业、辅修、微专业、课程重修与考研方向调整。",
    )
    add_para(
        doc,
        "从数据结构看，当前分流结果与成绩分层高度一致，说明综合测评在分流中起主导作用；"
        "志愿与名额的独立影响需要更细的填报数据才能识别。",
    )

    add_h(doc, "7.2 竞争强度的结构差异", 2)
    add_para(
        doc,
        "竞争强度不是单维度的。计算机的竞争集中在绩点与 CET4，人工智能集中在 CET6 与挂科控制，"
        "软件工程表现为低均值、高分化与较高挂科率。以单一“卷度排行榜”评价专业会掩盖上述结构差异。",
    )
    add_para(
        doc,
        "对学生而言，能力指数将绩点、平均分与 CET4 放在同一尺度，可用于定位相对位置；"
        "但科研、竞赛、项目与实习同样是能力信号，绩点并非唯一标准。",
    )

    add_h(doc, "7.3 建议", 2)
    add_bullet(doc, "网络空间安全：对 Q1 来源学生建立学业预警与基础补强机制，同时保障头部学生的发展空间。")
    add_bullet(doc, "软件工程：针对 42.7% 的低绩点率与 9.8% 的挂科率，提供课程辅导、学习小组与阶段性反馈。")
    add_bullet(doc, "计算机与人工智能：在保持学术标准的同时关注过度竞争与心理健康，探索项目、科研、竞赛等多元评价。")
    add_bullet(doc, "分流宣传：以数据说明各专业的成绩分布与课程特点，减少唯热度填报。")
    add_bullet(doc, "学生个体：尽早准备 CET4/6，兼顾绩点、英语与项目；关注相对排名，但不以其为唯一目标。")

    # ==================================================================
    # 8 结论与局限
    # ==================================================================
    add_h(doc, "8 结论与局限", 1)
    add_h(doc, "8.1 主要结论", 2)
    add_bullet(doc, f"成绩分层与分流专业显著相关（Cramér's V={cramer_v:.2f}）：Q1 层 80.9% 进入网络空间安全，Q4 层 50.5% 进入计算机；计算机与人工智能在 Q1 层为 0。")
    add_bullet(doc, f"四专业平均分呈三档结构：计算机 {f2(s1.loc['计算机科学与技术','mean_avg'])}、人工智能 {f2(s1.loc['人工智能','mean_avg'])}、软件工程 {f2(s1.loc['软件工程','mean_avg'])}、网络空间安全 {f2(s1.loc['网络空间安全','mean_avg'])}；网络空间安全极差 {f2(s1.loc['网络空间安全','range_avg'])} 分，组内分化最大。")
    add_bullet(doc, f"大一下三专业绩点为计算机 {f3(s2.loc['计算机科学与技术','mean_gpa'])}、人工智能 {f3(s2.loc['人工智能','mean_gpa'])}、软件工程 {f3(s2.loc['软件工程','mean_gpa'])}；计算机与人工智能差异不显著，软件工程显著偏低。")
    add_bullet(doc, f"竞争强度呈结构分化：计算机为绩点驱动型（{f1(juan.loc['计算机科学与技术','绩点卷度'])}/{f1(juan.loc['计算机科学与技术','综合卷度'])}），人工智能为英语与低挂科驱动型（{f1(juan.loc['人工智能','绩点卷度'])}/{f1(juan.loc['人工智能','综合卷度'])}），软件工程各维度均低（{f1(juan.loc['软件工程','绩点卷度'])}/{f1(juan.loc['软件工程','综合卷度'])}）。")
    add_bullet(doc, f"能力指数为计算机 {f2(ab.loc['计算机科学与技术','mean'])}、人工智能 {f2(ab.loc['人工智能','mean'])}、软件工程 {f2(ab.loc['软件工程','mean'])}；高能力学生比例 19.8%/18.9%/3.7%，软件工程的差距主要在头部厚度。")

    add_h(doc, "8.2 局限与改进", 2)
    add_bullet(doc, "关联依赖参考 HTML：官方排名表不含一卡通号，若参考文件缺失，需向教务获取带学号的原始排名表。")
    add_bullet(doc, "单学期绩点为反推值：假设学分严格按 23.75/24.25 划分、绩点线性加权；缓考、重修、学分替代会引入偏差。")
    add_bullet(doc, "专业覆盖不完整：仅计算机、人工智能、软件工程有大一下数据，网络空间安全缺失，无法进行四专业的大一下对比。")
    add_bullet(doc, "CET 数据不完整：计算机 CET6 整列为 0，CET4 有 3 人缺考；英语结论仅适用于有成绩者。")
    add_bullet(doc, "竞争强度权重带有主观性：等权敏感性检验保持排序，但该指数仍属探索性构造，不宜作为唯一评价标准。")
    add_bullet(doc, "观察性研究：成绩与分流、绩点与专业之间的关系不能解释为因果；后续可结合志愿填报、名额与课程难度数据做更严格的识别。")

    # ==================================================================
    # 附录
    # ==================================================================
    doc.add_page_break()
    add_h(doc, "附录 A  代码结构与运行方式", 1)
    add_para(doc, "项目目录如下：", indent=False)
    for line in [
        "python大作业/",
        "├─ 数据/                        原始 Excel（4 个）",
        "├─ src/",
        "│  ├─ data_pipeline.py          清洗、关联、指标、统计",
        "│  ├─ charts_static.py          matplotlib 静态图",
        "│  ├─ charts_html.py            Plotly 交互图",
        "│  ├─ docx_utils.py             Word 排版工具",
        "│  └─ report.py                 报告正文生成",
        "├─ analysis.py                  一键运行入口",
        "├─ requirements.txt             依赖",
        "└─ output/",
        "   ├─ students_sem2_clean.csv  清洗后的学生级数据集",
        "   ├─ table_*.csv              统计表",
        "   ├─ figures/*.png            报告插图",
        "   ├─ sankey_sem1.html         交互桑基图",
        "   ├─ gpa_3d.html              交互 3D 绩点图",
        "   └─ 期末大作业_报告.docx      本报告",
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(line)
        r.font.name = "Consolas"
        r.font.size = Pt(8.5)
        r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")

    add_para(doc, "运行方式：", indent=False, bold=True, space_before=6)
    add_para(doc, "pip install -r requirements.txt", indent=False)
    add_para(doc, "python analysis.py", indent=False)
    add_para(
        doc,
        "脚本自动读取“数据/”下的 Excel，生成清洗数据、统计表、静态图、交互 HTML 与 Word 报告。"
        "若参考 HTML（gpa_3d.html）不在默认路径，可修改 src/data_pipeline.py 中的 REF_HTML，"
        "或直接使用已生成的 output/sem1_link.csv 缓存。",
    )

    add_h(doc, "附录 B  交互图表", 1)
    add_bullet(doc, "sankey_sem1.html：悬停查看分层到专业的人数与占比；点击图例可隐藏或显示专业；右上角可导出 PNG。")
    add_bullet(doc, "gpa_3d.html：拖动旋转、滚轮缩放；悬停查看一卡通号、绩点变化、CET4/6 与不及格门数；可切换视角观察三专业分布。")

    doc.save(str(out_path))
    return out_path


if __name__ == "__main__":
    from .data_pipeline import build_all

    S = build_all(verbose=False)
    print(build_report(S))
