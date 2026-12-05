# -*- coding: utf-8 -*-
"""
data_pipeline.py
================
数据清洗、关联、指标构建与统计分析。

输入：数据/ 下的 4 个 Excel，以及参考可视化 gpa_3d.html（仅用于恢复
      “一卡通号—大一上成绩”关联；若文件不存在则使用 output/sem1_link.csv 缓存）。
输出：output/*.csv、output/analysis_summary.{json,txt}

关联说明：官方《JS 分流综合排名参考.xlsx》没有一卡通号，参考 HTML 的
Plotly 数据中保留了 (一卡通号, 大一上绩点, 绩点排名, 专业)。本模块从 HTML
恢复关联，并与官方排名表逐条校验（绩点完全一致），补回参考图遗漏的
213253756（综合第 1）后得到 373 人的完整大一上数据。
"""
from __future__ import annotations

import base64
import json
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import openpyxl
from scipy import stats as sp_stats

# --------------------------------------------------------------------------
# 路径与常量
# --------------------------------------------------------------------------
BASE = Path(__file__).resolve().parent.parent
RAW = BASE / "数据"
OUT = BASE / "output"
FIG = OUT / "figures"
OUT.mkdir(exist_ok=True)
FIG.mkdir(exist_ok=True)

REF_HTML = Path(r"C:\Users\jing1\Downloads\gpa_3d.html")
SEM1_LINK_CACHE = OUT / "sem1_link.csv"

MAJOR_ORDER = ["计算机科学与技术", "人工智能", "软件工程", "网络空间安全"]
MAJOR3 = ["计算机科学与技术", "人工智能", "软件工程"]
COLORS = {
    "计算机科学与技术": "#2F5DA8",
    "人工智能": "#A23B8F",
    "软件工程": "#D64545",
    "网络空间安全": "#6FA83C",
}
Q_ORDER = ["Q1（低）", "Q2", "Q3", "Q4（高）"]

CREDITS_SEM1 = 23.75
CREDITS_YEAR = 48.0
CREDITS_SEM2 = CREDITS_YEAR - CREDITS_SEM1
HK_IDS = {"213254071", "213254085", "213254056", "213254100"}


# --------------------------------------------------------------------------
# 1. 关联大一上成绩与专业
# --------------------------------------------------------------------------
def _decode_plotly_array(obj: dict) -> np.ndarray:
    return np.frombuffer(base64.b64decode(obj["bdata"]), dtype=obj["dtype"]).copy()


def extract_reference_rows(html_path: Path) -> pd.DataFrame:
    """从 gpa_3d.html 的 Plotly.newPlot 调用中提取 372 名学生数据。"""
    text = html_path.read_text(encoding="utf-8")
    i = text.rfind("Plotly.newPlot(")
    if i < 0:
        raise ValueError("参考 HTML 中未找到 Plotly.newPlot")
    j = text.index("[", i)
    depth, in_str, esc, end = 0, False, False, None
    for k in range(j, len(text)):
        ch = text[k]
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
        else:
            if ch == '"':
                in_str = True
            elif ch == "[":
                depth += 1
            elif ch == "]":
                depth -= 1
                if depth == 0:
                    end = k + 1
                    break
    if end is None:
        raise ValueError("Plotly 数据括号不匹配")

    traces = json.loads(text[j:end])
    rows = []
    for tr in traces:
        x = _decode_plotly_array(tr["x"])
        y = _decode_plotly_array(tr["y"])
        z = _decode_plotly_array(tr["z"])
        for gpa, rank, change, cd in zip(x, y, z, tr["customdata"]):
            rows.append(
                dict(
                    id=str(cd[0]).strip(),
                    major_ref=tr["name"],
                    sem1_gpa=float(gpa),
                    gpa_rank=int(rank),
                    rank_change_ref=float(change),
                    overall_pct=float(cd[1]),
                    major_rank=int(cd[2]),
                    major_pct=float(cd[3]),
                )
            )
    return pd.DataFrame(rows)


def load_ranking() -> pd.DataFrame:
    path = RAW / "大一上（分流）" / "JS 分流综合排名参考.xlsx"
    ws = openpyxl.load_workbook(path, data_only=True)["总排名（不含港澳台）"]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            continue
        rows.append(
            dict(
                comp_rank=int(r[0]),
                comp_score=float(r[1]),
                sem1_gpa=float(r[2]),
                credits=float(r[3]),
                sem1_avg=float(r[4]),
            )
        )
    return pd.DataFrame(rows)


def load_assignment() -> pd.DataFrame:
    path = RAW / "大一上（分流）" / "JS专业分流情况公示.xlsx"
    ws = openpyxl.load_workbook(path, data_only=True).active
    rows = []
    for r in ws.iter_rows(min_row=3, values_only=True):
        if r[1] is None:
            continue
        rows.append(dict(id=str(r[1]).strip(), major=r[3], college=r[2]))
    return pd.DataFrame(rows)


def build_sem1() -> pd.DataFrame:
    """构建 373 人大一上关联表。"""
    if SEM1_LINK_CACHE.exists():
        df = pd.read_csv(SEM1_LINK_CACHE, dtype={"id": str})
        return _add_quartiles(df)
    if not REF_HTML.exists():
        raise FileNotFoundError(
            f"缺少 {REF_HTML}，且缓存 {SEM1_LINK_CACHE} 不存在；"
            "请将 gpa_3d.html 放到 Downloads 或先提供缓存。"
        )

    ref = extract_reference_rows(REF_HTML)
    rank = load_ranking()
    if len(ref) != 372 or len(rank) != 373:
        raise ValueError(f"数据规模异常：参考图 {len(ref)}，排名表 {len(rank)}")

    excluded = rank[
        (rank.sem1_gpa.round(4) == 4.4463) & (rank.sem1_avg.round(4) == 94.7578)
    ]
    if len(excluded) != 1:
        raise ValueError("未能唯一定位参考图遗漏学生")
    ex = excluded.iloc[0]

    rs = rank.sort_values("sem1_gpa", ascending=False, kind="mergesort").reset_index(drop=True)
    mask = ~((rs.sem1_gpa.round(4) == 4.4463) & (rs.sem1_avg.round(4) == 94.7578))
    rs_plot = rs[mask].reset_index(drop=True)

    ref = ref.sort_values("gpa_rank").reset_index(drop=True)
    if not np.allclose(rs_plot.sem1_gpa.values, ref.sem1_gpa.values, atol=1e-4):
        raise ValueError("参考图绩点序列与官方排名表不一致")

    ref["sem1_avg"] = rs_plot.sem1_avg.values
    ref["comp_rank"] = rs_plot.comp_rank.values
    ref["comp_score"] = rs_plot.comp_score.values

    add = pd.DataFrame(
        [
            dict(
                id="213253756",
                major_ref="计算机科学与技术",
                sem1_gpa=float(ex.sem1_gpa),
                gpa_rank=3,
                rank_change_ref=np.nan,
                overall_pct=np.nan,
                major_rank=np.nan,
                major_pct=np.nan,
                sem1_avg=float(ex.sem1_avg),
                comp_rank=int(ex.comp_rank),
                comp_score=float(ex.comp_score),
            )
        ]
    )
    ref = pd.concat([ref, add], ignore_index=True)
    is_add = ref["id"] == "213253756"
    ref.loc[~is_add, "gpa_rank"] = ref.loc[~is_add, "gpa_rank"].apply(
        lambda k: k + 1 if k >= 3 else k
    )

    assign = load_assignment()
    ref = ref.merge(assign[["id", "major", "college"]], on="id", how="left")
    if ref["major"].isna().any():
        raise ValueError(f"未匹配专业：{ref.loc[ref.major.isna(), 'id'].tolist()}")
    if (ref["major"] != ref["major_ref"]).any():
        raise ValueError("专业与参考图不一致")

    ref = _add_quartiles(ref)
    ref.to_csv(SEM1_LINK_CACHE, index=False, encoding="utf-8-sig")
    return ref


def _add_quartiles(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if "Q" in df.columns:
        df["Q"] = pd.Categorical(df["Q"], categories=Q_ORDER, ordered=True)
        return df
    qs = df["sem1_avg"].quantile([0, 0.25, 0.5, 0.75, 1.0]).values
    df["Q"] = pd.cut(
        df["sem1_avg"],
        bins=[-np.inf, qs[1], qs[2], qs[3], np.inf],
        labels=Q_ORDER,
    )
    df["sem1_avg_rank"] = df["sem1_avg"].rank(ascending=False, method="min").astype(int)
    df["sem1_gpa_rank_all"] = df["sem1_gpa"].rank(ascending=False, method="min").astype(int)
    return df


# --------------------------------------------------------------------------
# 2. 读取并清洗大一下（大一学年累计）
# --------------------------------------------------------------------------
SEM2_FILES = {
    "计算机科学与技术": "2025级计算机累计绩点 - 副本.xlsx",
    "人工智能": "25级 人工智能 25-26-学年绩点 - 公示.xlsx",
    "软件工程": "25级 软件 25-26-学年绩点 - 公示.xlsx",
}


def load_sem2_raw() -> pd.DataFrame:
    rows = []
    for major, fname in SEM2_FILES.items():
        ws = openpyxl.load_workbook(RAW / "大一下" / fname, data_only=True).active
        for r in ws.iter_rows(min_row=5, values_only=True):
            sid = str(r[1]).strip() if r[1] is not None else ""
            if not sid.isdigit():
                continue
            rows.append(
                dict(
                    major_file=major,
                    id=sid,
                    year_gpa=r[2],
                    credits=r[3],
                    year_gp_sum=r[4],
                    year_avg=r[5],
                    total_gpa=r[6],
                    cet4=r[7],
                    cet6=r[8],
                    fail_gp_cnt=r[9],
                    fail_gp_num=r[10],
                    unpass_gp=r[11],
                    fail_plan_cnt=r[12],
                    fail_num=r[13],
                    unpass_plan=r[14],
                )
            )
    df = pd.DataFrame(rows)
    for c in [
        "year_gpa", "credits", "year_gp_sum", "year_avg", "total_gpa",
        "cet4", "cet6", "fail_gp_cnt", "fail_gp_num", "unpass_gp",
        "fail_plan_cnt", "fail_num", "unpass_plan",
    ]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def build_sem2(sem1: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    清洗规则：
    - 不在分流名单（54 人）→ 转专业/外专业进入，剔除；
    - 港澳台（2 人在大一下表中）→ 无大一上综合排名，剔除；
    - 计算学分 23.75（未完成大一下，1 人）→ 剔除；
    - 保留有 1 门挂科的 2 名学生（未达到“未通过门数过多”）。
    最终 252 人。
    """
    raw = load_sem2_raw()
    assign = load_assignment()
    df = raw.merge(assign[["id", "major"]], on="id", how="left")
    df["in_assign"] = df["major"].notna()
    df["is_transfer"] = ~df["in_assign"]
    df["is_hk"] = df["id"].isin(HK_IDS)

    df = df.merge(
        sem1[["id", "sem1_gpa", "sem1_avg", "gpa_rank", "comp_rank", "Q"]],
        on="id", how="left",
    )
    df["sem2_gpa"] = (
        df["year_gpa"] * CREDITS_YEAR - df["sem1_gpa"] * CREDITS_SEM1
    ) / CREDITS_SEM2
    df["sem2_avg"] = (
        df["year_avg"] * CREDITS_YEAR - df["sem1_avg"] * CREDITS_SEM1
    ) / CREDITS_SEM2

    df["keep"] = (
        (~df["is_transfer"])
        & (~df["is_hk"])
        & (df["credits"] == CREDITS_YEAR)
        & df["sem1_gpa"].notna()
        & df["sem2_gpa"].between(0, 5)
        & df["sem2_avg"].between(0, 100)
    )
    valid = add_student_metrics(df[df["keep"]].copy().reset_index(drop=True))

    df.to_csv(OUT / "students_sem2_all.csv", index=False, encoding="utf-8-sig")
    valid.to_csv(OUT / "students_sem2_clean.csv", index=False, encoding="utf-8-sig")
    return df, valid


def add_student_metrics(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["d_gpa"] = df["sem2_gpa"] - df["sem1_gpa"]
    df["d_avg"] = df["sem2_avg"] - df["sem1_avg"]

    df["pct_sem1"] = df["sem1_gpa"].rank(pct=True) * 100
    df["pct_sem2"] = df["sem2_gpa"].rank(pct=True) * 100
    df["pct_change"] = df["pct_sem2"] - df["pct_sem1"]
    df["pct_avg"] = df["sem2_avg"].rank(pct=True) * 100

    # CET4 的 0 分表示缺考/未报考，按缺失处理；3 名计算机学生属于此类
    df["cet4_score"] = df["cet4"].where(df["cet4"] > 0, np.nan)
    df["cet4_filled"] = df["cet4_score"].fillna(df["cet4_score"].median())
    df["pct_cet4"] = df["cet4_filled"].rank(pct=True) * 100

    # 能力指数：绩点 60% + 平均分 20% + CET4 20%
    df["ability"] = 0.60 * df["pct_sem2"] + 0.20 * df["pct_avg"] + 0.20 * df["pct_cet4"]

    df["cet6_reported"] = df["cet6"].fillna(0) > 0
    df["cet6_score"] = df["cet6"].where(df["cet6_reported"], np.nan)
    df["has_fail"] = df["fail_num"].fillna(0) > 0
    df["is_top10"] = df["pct_sem2"] >= 90
    return df


# --------------------------------------------------------------------------
# 3. 统计分析与指标
# --------------------------------------------------------------------------
def make_stats(sem1: pd.DataFrame, sem2_all: pd.DataFrame, sem2: pd.DataFrame) -> dict[str, Any]:
    S: dict[str, Any] = {}

    S["cleaning"] = {
        "raw_assign": int(len(load_assignment())),
        "hk": int(sem2_all["is_hk"].sum()),
        "sem2_raw": int(len(sem2_all)),
        "transfer": int(sem2_all["is_transfer"].sum()),
        "transfer_fail5": int(
            (sem2_all["is_transfer"] & (sem2_all["unpass_plan"].fillna(0) >= 5)).sum()
        ),
        "incomplete": int(
            ((~sem2_all["is_transfer"]) & (~sem2_all["is_hk"]) & (sem2_all["credits"] != CREDITS_YEAR)).sum()
        ),
        "sem2_final": int(len(sem2)),
        "sem1_final": int(len(sem1)),
        "sem1_q": {str(k): int(v) for k, v in sem1["Q"].value_counts().sort_index().items()},
    }

    # 3.1 大一上四专业
    g1 = sem1.groupby("major", sort=False)
    s1 = g1.agg(
        n=("id", "size"),
        mean_avg=("sem1_avg", "mean"),
        median_avg=("sem1_avg", "median"),
        std_avg=("sem1_avg", "std"),
        min_avg=("sem1_avg", "min"),
        max_avg=("sem1_avg", "max"),
        q1_avg=("sem1_avg", lambda x: x.quantile(0.25)),
        q3_avg=("sem1_avg", lambda x: x.quantile(0.75)),
        mean_gpa=("sem1_gpa", "mean"),
        min_gpa=("sem1_gpa", "min"),
        max_gpa=("sem1_gpa", "max"),
    ).reindex(MAJOR_ORDER)
    s1["range_avg"] = s1["max_avg"] - s1["min_avg"]
    s1["share"] = s1["n"] / s1["n"].sum() * 100
    S["s1_major"] = s1

    # 3.2 分层 × 专业
    ct = pd.crosstab(sem1["Q"], sem1["major"]).reindex(
        index=Q_ORDER, columns=MAJOR_ORDER, fill_value=0
    )
    ct["合计"] = ct.sum(axis=1)
    S["q_counts"] = ct
    S["q_rowpct"] = ct[MAJOR_ORDER].div(ct["合计"], axis=0) * 100
    S["q_colpct"] = ct[MAJOR_ORDER].div(ct[MAJOR_ORDER].sum(axis=0), axis=1) * 100

    S["q_ranges"] = {}
    for q in Q_ORDER:
        sub = sem1[sem1["Q"] == q]
        S["q_ranges"][q] = (float(sub.sem1_avg.min()), float(sub.sem1_avg.max()), int(len(sub)))

    # 3.3 大一下三专业
    g2 = sem2.groupby("major", sort=False)
    s2 = g2.agg(
        n=("id", "size"),
        mean_gpa=("sem2_gpa", "mean"),
        median_gpa=("sem2_gpa", "median"),
        std_gpa=("sem2_gpa", "std"),
        min_gpa=("sem2_gpa", "min"),
        max_gpa=("sem2_gpa", "max"),
        q1_gpa=("sem2_gpa", lambda x: x.quantile(0.25)),
        q3_gpa=("sem2_gpa", lambda x: x.quantile(0.75)),
        mean_avg=("sem2_avg", "mean"),
        min_avg=("sem2_avg", "min"),
        max_avg=("sem2_avg", "max"),
        top_rate=("sem2_gpa", lambda x: (x >= 4.0).mean() * 100),
        low_rate=("sem2_gpa", lambda x: (x < 3.0).mean() * 100),
        fail_rate=("has_fail", lambda x: x.mean() * 100),
        cet4_mean=("cet4_score", "mean"),
        cet4_pass=("cet4_score", lambda x: (x >= 425).sum() / max(x.notna().sum(), 1) * 100),
        cet6_report=("cet6_reported", lambda x: x.mean() * 100),
        cet6_mean=("cet6_score", "mean"),
        mean_ability=("ability", "mean"),
        mean_d_gpa=("d_gpa", "mean"),
        mean_pct_change=("pct_change", "mean"),
    ).reindex(MAJOR3)
    s2["range_gpa"] = s2["max_gpa"] - s2["min_gpa"]
    s2["share"] = s2["n"] / s2["n"].sum() * 100
    S["s2_major"] = s2

    # 3.4 极值
    S["extremes"] = pd.DataFrame(
        {
            "大一上平均分最高": s1["max_avg"],
            "大一上平均分最低": s1["min_avg"],
            "大一上极差": s1["range_avg"],
            "大一下绩点最高": s2["max_gpa"].reindex(MAJOR_ORDER),
            "大一下绩点最低": s2["min_gpa"].reindex(MAJOR_ORDER),
            "大一下极差": s2["range_gpa"].reindex(MAJOR_ORDER),
        }
    )

    # 3.5 卷度
    juan = pd.DataFrame(index=MAJOR3)
    juan["平均绩点"] = s2["mean_gpa"]
    juan["绩点中位数"] = s2["median_gpa"]
    juan["高绩点率(≥4.0)"] = s2["top_rate"]
    juan["低绩点率(<3.0)"] = s2["low_rate"]
    juan["挂科率"] = s2["fail_rate"]
    juan["CET4均分"] = s2["cet4_mean"]
    juan["绩点标准差"] = s2["std_gpa"]
    juan["绩点极差"] = s2["range_gpa"]

    norm = pd.DataFrame(index=MAJOR3)
    norm["绩点水平"] = ((juan["平均绩点"] - 3.0) / 1.0 * 100).clip(0, 100)
    norm["高绩点密度"] = (juan["高绩点率(≥4.0)"] / 40 * 100).clip(0, 100)
    norm["低分反向"] = ((50 - juan["低绩点率(<3.0)"]) / 50 * 100).clip(0, 100)
    norm["英语水平"] = ((juan["CET4均分"] - 500) / 150 * 100).clip(0, 100)
    norm["挂科反向"] = ((20 - juan["挂科率"]) / 20 * 100).clip(0, 100)

    juan["绩点卷度"] = 0.40 * norm["绩点水平"] + 0.30 * norm["高绩点密度"] + 0.30 * norm["低分反向"]
    juan["综合卷度"] = (
        0.30 * norm["绩点水平"] + 0.20 * norm["高绩点密度"]
        + 0.15 * norm["低分反向"] + 0.20 * norm["英语水平"] + 0.15 * norm["挂科反向"]
    )
    S["juan_raw"] = juan
    S["juan_norm"] = norm
    S["juan"] = juan[["绩点卷度", "综合卷度"]].round(1)

    # 3.6 能力
    S["ability"] = g2.agg(
        n=("id", "size"),
        mean=("ability", "mean"),
        median=("ability", "median"),
        std=("ability", "std"),
        top20=("ability", lambda x: int((x >= 80).sum())),
        top20_rate=("ability", lambda x: (x >= 80).mean() * 100),
    ).reindex(MAJOR3)

    # 3.7 CET
    S["cet"] = g2.agg(
        cet4_mean=("cet4_score", "mean"),
        cet4_median=("cet4_score", "median"),
        cet4_min=("cet4_score", "min"),
        cet4_max=("cet4_score", "max"),
        cet4_pass=("cet4_score", lambda x: (x >= 425).sum() / max(x.notna().sum(), 1) * 100),
        cet6_n=("cet6_reported", "sum"),
        cet6_rate=("cet6_reported", lambda x: x.mean() * 100),
        cet6_mean=("cet6_score", "mean"),
        cet6_pass=("cet6_score", lambda x: (x >= 425).sum() / max(x.notna().sum(), 1) * 100),
    ).reindex(MAJOR3)

    # 3.8 显著性
    tests = []
    h1, p1 = sp_stats.kruskal(*[g.sem1_avg.values for _, g in sem1.groupby("major")])
    tests.append(dict(test="Kruskal–Wallis", scope="大一上平均分（四专业）", stat=float(h1), p=float(p1), note="***"))
    h2, p2 = sp_stats.kruskal(*[g.sem2_gpa.values for _, g in sem2.groupby("major")])
    tests.append(dict(test="Kruskal–Wallis", scope="大一下绩点（三专业）", stat=float(h2), p=float(p2), note="***"))
    S["tests"] = tests

    pairs = []
    for i in range(len(MAJOR3)):
        for j in range(i + 1, len(MAJOR3)):
            a, b = MAJOR3[i], MAJOR3[j]
            ga = sem2.loc[sem2.major == a, "sem2_gpa"]
            gb = sem2.loc[sem2.major == b, "sem2_gpa"]
            u, p = sp_stats.mannwhitneyu(ga, gb, alternative="two-sided")
            pairs.append(dict(pair=f"{a} vs {b}", U=float(u), p=float(p), p_bonf=float(min(p * 3, 1.0))))
    S["pairwise"] = pd.DataFrame(pairs)

    # 3.9 相关与排名变化
    S["corr"] = sem2[["sem1_gpa", "sem2_gpa", "sem2_avg", "cet4", "fail_num"]].corr()
    S["rank_change"] = g2.agg(
        mean_pct_change=("pct_change", "mean"),
        median_pct_change=("pct_change", "median"),
        improved=("pct_change", lambda x: int((x > 0).sum())),
        improved_rate=("pct_change", lambda x: (x > 0).mean() * 100),
        top10=("is_top10", "sum"),
    ).reindex(MAJOR3)

    # 3.10 桑基数据
    links = []
    for q in Q_ORDER:
        for m in MAJOR_ORDER:
            v = int(ct.loc[q, m])
            if v > 0:
                links.append(dict(source=q, target=m, value=v))
    S["sankey_links"] = links
    S["sankey_nodes"] = {
        "q": {q: int(ct.loc[q, "合计"]) for q in Q_ORDER},
        "m": {m: int(ct[m].sum()) for m in MAJOR_ORDER},
    }

    S["sem1"] = sem1
    S["sem2"] = sem2
    return S


def format_summary(S: dict[str, Any]) -> str:
    out = []
    out.append("=" * 78)
    out.append("清洗计数")
    out.append("=" * 78)
    for k, v in S["cleaning"].items():
        out.append(f"  {k}: {v}")
    out.append("\n大一上四专业成绩画像（n=373）")
    out.append(S["s1_major"].round(2).to_string())
    out.append("\n分层 × 专业（人数）")
    out.append(S["q_counts"].to_string())
    out.append("\n行百分比（每个 Q 内部）")
    out.append(S["q_rowpct"].round(1).to_string())
    out.append("\n大一下三专业画像（n=252）")
    out.append(S["s2_major"].round(2).to_string())
    out.append("\n卷度指标")
    out.append(S["juan_raw"].round(2).to_string())
    out.append("\n卷度得分")
    out.append(S["juan"].to_string())
    out.append("\n能力指数")
    out.append(S["ability"].round(2).to_string())
    out.append("\n显著性检验")
    for t in S["tests"]:
        out.append(f"  {t['scope']}: H={t['stat']:.3f}, p={t['p']:.3e} {t['note']}")
    out.append(S["pairwise"].round(4).to_string(index=False))
    out.append("\n排名变化")
    out.append(S["rank_change"].round(2).to_string())
    return "\n".join(out)


# --------------------------------------------------------------------------
# 4. 一键构建
# --------------------------------------------------------------------------
def build_all(verbose: bool = True) -> dict[str, Any]:
    sem1 = build_sem1()
    sem2_all, sem2 = build_sem2(sem1)
    S = make_stats(sem1, sem2_all, sem2)

    S["s1_major"].round(4).to_csv(OUT / "table_sem1_major.csv", encoding="utf-8-sig")
    S["s2_major"].round(4).to_csv(OUT / "table_sem2_major.csv", encoding="utf-8-sig")
    S["q_counts"].to_csv(OUT / "table_q_major_counts.csv", encoding="utf-8-sig")
    S["q_rowpct"].round(2).to_csv(OUT / "table_q_major_rowpct.csv", encoding="utf-8-sig")
    S["juan_raw"].round(3).to_csv(OUT / "table_juan_raw.csv", encoding="utf-8-sig")
    S["juan"].to_csv(OUT / "table_juan_score.csv", encoding="utf-8-sig")
    S["ability"].round(3).to_csv(OUT / "table_ability.csv", encoding="utf-8-sig")
    S["cet"].round(3).to_csv(OUT / "table_cet.csv", encoding="utf-8-sig")
    S["extremes"].round(3).to_csv(OUT / "table_extremes.csv", encoding="utf-8-sig")
    S["pairwise"].to_csv(OUT / "table_pairwise.csv", index=False, encoding="utf-8-sig")

    summary = {
        "cleaning": S["cleaning"],
        "q_ranges": {q: {"min": round(v[0], 2), "max": round(v[1], 2), "n": v[2]} for q, v in S["q_ranges"].items()},
        "s1_major": json.loads(S["s1_major"].round(3).to_json(force_ascii=False)),
        "s2_major": json.loads(S["s2_major"].round(3).to_json(force_ascii=False)),
        "q_counts": json.loads(S["q_counts"].to_json(force_ascii=False)),
        "q_rowpct": json.loads(S["q_rowpct"].round(1).to_json(force_ascii=False)),
        "juan": json.loads(S["juan"].to_json(force_ascii=False)),
        "ability": json.loads(S["ability"].round(2).to_json(force_ascii=False)),
        "cet": json.loads(S["cet"].round(1).to_json(force_ascii=False)),
        "tests": S["tests"],
        "pairwise": json.loads(S["pairwise"].to_json(force_ascii=False, orient="records")),
        "rank_change": json.loads(S["rank_change"].round(2).to_json(force_ascii=False)),
    }
    (OUT / "analysis_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT / "analysis_summary.txt").write_text(format_summary(S), encoding="utf-8")
    if verbose:
        print(format_summary(S))
        print(f"\n输出目录：{OUT}")
    return S


if __name__ == "__main__":
    build_all()
