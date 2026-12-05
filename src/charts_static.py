# -*- coding: utf-8 -*-
"""静态图表（matplotlib）。图幅按期刊插图规范设置：衬线字体、低饱和配色、
无图内标题、标注最小化，说明文字统一交由 Word 图注承担。"""
from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import Rectangle
from matplotlib.ticker import MultipleLocator

# --------------------------------------------------------------------------
# 全局部版
# --------------------------------------------------------------------------
plt.rcParams.update({
    "font.family": "serif",
    # SimSun 同时含拉丁与中文字形，优先使用可保证中西文风格统一
    "font.serif": ["SimSun", "Times New Roman", "DejaVu Serif"],
    "mathtext.fontset": "dejavuserif",
    "font.size": 9,
    "axes.labelsize": 9,
    "axes.titlesize": 9.5,
    "xtick.labelsize": 8.5,
    "ytick.labelsize": 8.5,
    "legend.fontsize": 8,
    "axes.linewidth": 0.7,
    "axes.edgecolor": "#333333",
    "axes.labelcolor": "#222222",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "xtick.direction": "in",
    "ytick.direction": "in",
    "xtick.major.width": 0.7,
    "ytick.major.width": 0.7,
    "xtick.minor.width": 0.5,
    "ytick.minor.width": 0.5,
    "xtick.minor.visible": True,
    "ytick.minor.visible": True,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "legend.frameon": False,
    "legend.handlelength": 1.4,
    "legend.borderpad": 0.2,
    "legend.labelspacing": 0.35,
    "axes.unicode_minus": False,
    "savefig.dpi": 400,
    "figure.dpi": 200,
    "hatch.linewidth": 0.45,
})

# 低饱和配色：在灰度打印下仍可区分
PALETTE = {
    "计算机科学与技术": "#1f3b57",
    "人工智能": "#7a2e2e",
    "软件工程": "#2f5d4a",
    "网络空间安全": "#5f5a4e",
}
SHORT = {
    "计算机科学与技术": "计算机",
    "人工智能": "人工智能",
    "软件工程": "软件工程",
    "网络空间安全": "网络空间安全",
}
MARKERS = {
    "计算机科学与技术": "o",
    "人工智能": "s",
    "软件工程": "^",
    "网络空间安全": "D",
}
GRID = dict(color="#d9d9d9", linewidth=0.5, linestyle="-")


def _save(fig, path: Path, tight: bool = True):
    fig.savefig(path, dpi=400, bbox_inches="tight" if tight else None,
                facecolor="white", pad_inches=0.02)
    plt.close(fig)
    return path


def _panel_label(ax, text: str = "(a)", dx: float = -0.14, dy: float = 1.06):
    ax.text(dx, dy, text, transform=ax.transAxes, ha="left", va="bottom",
            fontsize=9.5, color="#111111")


def _clean(ax, grid_axis: str | None = "y"):
    if grid_axis:
        ax.grid(axis=grid_axis, **GRID)
        ax.set_axisbelow(True)


# --------------------------------------------------------------------------
# 图 1  分层—专业流向图（冲积图）
# --------------------------------------------------------------------------
def plot_alluvial(S: dict, path: Path) -> Path:
    sem1: pd.DataFrame = S["sem1"]
    from .data_pipeline import MAJOR_ORDER, Q_ORDER

    ct = pd.crosstab(sem1["Q"], sem1["major"]).reindex(
        index=Q_ORDER, columns=MAJOR_ORDER, fill_value=0)
    q_ranges = S["q_ranges"]
    total = int(ct.values.sum())
    q_counts = ct.sum(axis=1)
    m_counts = ct.sum(axis=0)

    gap = total * 0.030
    top = gap * 1.2
    x0, w, x1 = 0.10, 0.011, 0.90

    def stack(order, counts):
        pos, y = {}, top
        for k in order:
            h = float(counts[k])
            pos[k] = (y, h)
            y += h + gap
        return pos, y - gap

    left, l_end = stack(list(reversed(Q_ORDER)), q_counts)
    right, r_end = stack(MAJOR_ORDER, m_counts)
    ymax = max(l_end, r_end) + gap * 1.6

    fig, ax = plt.subplots(figsize=(6.9, 4.55))
    ax.set_xlim(0, 1)
    ax.set_ylim(ymax, 0)
    ax.axis("off")

    t = np.linspace(0, 1, 120)
    sm = (1 - np.cos(np.pi * t)) / 2
    xc = x0 + w + (x1 - x0 - w) * t
    lc = {q: left[q][0] for q in Q_ORDER}
    rc = {m: right[m][0] for m in MAJOR_ORDER}
    for q in reversed(Q_ORDER):
        for m in MAJOR_ORDER:
            v = float(ct.loc[q, m])
            if v <= 0:
                continue
            y0l, y0r = lc[q], rc[m]
            lc[q] += v
            rc[m] += v
            yt = y0l + (y0r - y0l) * sm
            yb = (y0l + v) + ((y0r + v) - (y0l + v)) * sm
            ax.fill(np.r_[xc, xc[::-1]], np.r_[yt, yb[::-1]],
                    color=PALETTE[m], alpha=0.45, linewidth=0, zorder=1)

    for q in Q_ORDER:
        y, h = left[q]
        ax.add_patch(Rectangle((x0, y), w, h, facecolor="#4d4d4d",
                               edgecolor="none", zorder=3))
        lo, hi, n = q_ranges[q]
        ax.text(x0 + w + 0.014, y + h / 2,
                f"{q.replace('（低）', '').replace('（高）', '')}  [{lo:.1f}, {hi:.1f}]  ({n})",
                ha="left", va="center", fontsize=8.6, color="#222222")

    for m in MAJOR_ORDER:
        y, h = right[m]
        ax.add_patch(Rectangle((x1, y), w, h, facecolor=PALETTE[m],
                               edgecolor="none", zorder=3))
        ax.text(x1 - 0.014, y + h / 2, f"{m}  ({int(m_counts[m])})",
                ha="right", va="center", fontsize=8.6, color="#222222")

    ax.text(x0, top - gap * 0.55, "首修平均分分层", ha="left", va="bottom",
            fontsize=8.6, color="#555555", style="italic")
    ax.text(x1 + w, top - gap * 0.55, "分流专业", ha="right", va="bottom",
            fontsize=8.6, color="#555555", style="italic")

    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 2  四专业首修平均分分布
# --------------------------------------------------------------------------
def plot_box_sem1(S: dict, path: Path) -> Path:
    df = S["sem1"]
    order = df.groupby("major")["sem1_avg"].mean().sort_values(ascending=False).index.tolist()
    fig, ax = plt.subplots(figsize=(5.6, 3.5))
    rng = np.random.default_rng(0)

    for i, m in enumerate(order, start=1):
        v = df.loc[df["major"] == m, "sem1_avg"].values
        ax.boxplot([v], positions=[i], widths=0.34, patch_artist=True,
                   showfliers=False, whis=1.5,
                   boxprops=dict(facecolor="white", edgecolor=PALETTE[m], linewidth=0.9),
                   medianprops=dict(color=PALETTE[m], linewidth=1.2),
                   whiskerprops=dict(color="#555555", linewidth=0.7),
                   capprops=dict(color="#555555", linewidth=0.7))
        ax.scatter(i + rng.normal(0, 0.045, len(v)), v, s=3.2,
                   facecolor=PALETTE[m], edgecolor="none", alpha=0.30, zorder=2)
        ax.scatter([i], [v.mean()], marker="o", s=26, facecolor="white",
                   edgecolor=PALETTE[m], linewidth=0.9, zorder=4)
        ax.text(i, ax.get_ylim()[1] * 0 + 96.0, f"n={len(v)}", ha="center",
                va="bottom", fontsize=7.6, color="#555555")

    ax.set_xticks(range(1, len(order) + 1))
    ax.set_xticklabels([SHORT[m] for m in order], fontsize=8.6)
    ax.set_ylim(50, 96)
    ax.set_ylabel("首修平均分")
    ax.yaxis.set_major_locator(MultipleLocator(10))
    _clean(ax)
    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 3  三专业大一下绩点分布
# --------------------------------------------------------------------------
def plot_box_sem2(S: dict, path: Path) -> Path:
    df = S["sem2"]
    order = df.groupby("major")["sem2_gpa"].mean().sort_values(ascending=False).index.tolist()
    fig, ax = plt.subplots(figsize=(5.0, 3.5))
    rng = np.random.default_rng(1)

    for i, m in enumerate(order, start=1):
        v = df.loc[df["major"] == m, "sem2_gpa"].values
        ax.boxplot([v], positions=[i], widths=0.33, patch_artist=True,
                   showfliers=False, whis=1.5,
                   boxprops=dict(facecolor="white", edgecolor=PALETTE[m], linewidth=0.9),
                   medianprops=dict(color=PALETTE[m], linewidth=1.2),
                   whiskerprops=dict(color="#555555", linewidth=0.7),
                   capprops=dict(color="#555555", linewidth=0.7))
        ax.scatter(i + rng.normal(0, 0.045, len(v)), v, s=3.4,
                   facecolor=PALETTE[m], edgecolor="none", alpha=0.30, zorder=2)
        ax.scatter([i], [v.mean()], marker="o", s=26, facecolor="white",
                   edgecolor=PALETTE[m], linewidth=0.9, zorder=4)
        ax.text(i, 4.72, f"n={len(v)}", ha="center", va="bottom",
                fontsize=7.6, color="#555555")

    ax.axhline(4.0, color="#777777", linewidth=0.6, linestyle=(0, (4, 3)))
    ax.text(len(order) + 0.42, 4.02, "4.0", fontsize=7.4, color="#666666",
            ha="right", va="bottom")
    ax.set_xticks(range(1, len(order) + 1))
    ax.set_xticklabels([SHORT[m] for m in order], fontsize=8.6)
    ax.set_xlim(0.5, len(order) + 0.5)
    ax.set_ylim(1.0, 4.9)
    ax.set_ylabel("大一下单学期绩点")
    ax.yaxis.set_major_locator(MultipleLocator(0.5))
    _clean(ax)
    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 4  极值区间对比
# --------------------------------------------------------------------------
def plot_extremes(S: dict, path: Path) -> Path:
    s1, s2 = S["s1_major"], S["s2_major"]
    fig, axes = plt.subplots(1, 2, figsize=(7.2, 2.9),
                             gridspec_kw={"wspace": 0.42, "width_ratios": [1.1, 1]})

    ax = axes[0]
    order = s1["mean_avg"].sort_values().index.tolist()
    for i, m in enumerate(order):
        r = s1.loc[m]
        ax.hlines(i, r["min_avg"], r["max_avg"], color=PALETTE[m],
                  linewidth=3.2, alpha=0.30)
        ax.plot([r["min_avg"], r["max_avg"]], [i, i], color=PALETTE[m],
                linewidth=0.6, zorder=2)
        ax.plot([r["min_avg"]], [i], marker="|", markersize=7,
                color=PALETTE[m], markeredgewidth=0.9, zorder=3)
        ax.plot([r["max_avg"]], [i], marker="|", markersize=7,
                color=PALETTE[m], markeredgewidth=0.9, zorder=3)
        ax.plot([r["mean_avg"]], [i], marker="o", markersize=4.2,
                markerfacecolor="white", markeredgecolor=PALETTE[m],
                markeredgewidth=0.9, zorder=4)
    ax.set_yticks(range(len(order)))
    ax.set_yticklabels([SHORT[m] for m in order], fontsize=8.4)
    ax.set_xlabel("首修平均分")
    ax.set_xlim(50, 96)
    ax.xaxis.set_major_locator(MultipleLocator(10))
    _clean(ax, "x")
    _panel_label(ax, "(a)")

    ax = axes[1]
    order = s2["mean_gpa"].sort_values().index.tolist()
    for i, m in enumerate(order):
        r = s2.loc[m]
        ax.hlines(i, r["min_gpa"], r["max_gpa"], color=PALETTE[m],
                  linewidth=3.2, alpha=0.30)
        ax.plot([r["min_gpa"], r["max_gpa"]], [i, i], color=PALETTE[m],
                linewidth=0.6, zorder=2)
        ax.plot([r["min_gpa"]], [i], marker="|", markersize=7,
                color=PALETTE[m], markeredgewidth=0.9, zorder=3)
        ax.plot([r["max_gpa"]], [i], marker="|", markersize=7,
                color=PALETTE[m], markeredgewidth=0.9, zorder=3)
        ax.plot([r["mean_gpa"]], [i], marker="o", markersize=4.2,
                markerfacecolor="white", markeredgecolor=PALETTE[m],
                markeredgewidth=0.9, zorder=4)
    ax.set_yticks(range(len(order)))
    ax.set_yticklabels([SHORT[m] for m in order], fontsize=8.4)
    ax.set_xlabel("大一下单学期绩点")
    ax.set_xlim(1.0, 4.8)
    ax.xaxis.set_major_locator(MultipleLocator(0.5))
    _clean(ax, "x")
    _panel_label(ax, "(b)")

    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 5  两学期绩点散点
# --------------------------------------------------------------------------
def plot_scatter_sem1_sem2(S: dict, path: Path) -> Path:
    df = S["sem2"]
    fig, ax = plt.subplots(figsize=(4.6, 4.1))
    lo, hi = 0.9, 4.7
    for m in df["major"].unique():
        sub = df[df["major"] == m]
        ax.scatter(sub["sem1_gpa"], sub["sem2_gpa"], s=9,
                   marker=MARKERS[m], facecolor=PALETTE[m], edgecolor="none",
                   alpha=0.55, label=SHORT[m], zorder=3)
    ax.plot([lo, hi], [lo, hi], color="#888888", linewidth=0.6,
            linestyle=(0, (4, 3)), zorder=1)
    k, b = np.polyfit(df["sem1_gpa"], df["sem2_gpa"], 1)
    xs = np.linspace(lo, hi, 50)
    ax.plot(xs, k * xs + b, color="#111111", linewidth=1.0, zorder=4)
    r = np.corrcoef(df["sem1_gpa"], df["sem2_gpa"])[0, 1]
    ax.text(0.04, 0.95, f"$y={k:.2f}x{b:+.2f}$\n$r={r:.3f}$", transform=ax.transAxes,
            ha="left", va="top", fontsize=8.2, linespacing=1.5)
    ax.set_xlim(lo, hi)
    ax.set_ylim(1.0, 4.8)
    ax.set_xlabel("大一上绩点")
    ax.set_ylabel("大一下单学期绩点")
    ax.xaxis.set_major_locator(MultipleLocator(0.5))
    ax.yaxis.set_major_locator(MultipleLocator(0.5))
    ax.legend(loc="lower right", fontsize=7.4, markerscale=1.7, handletextpad=0.3)
    _clean(ax, "both")
    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 6  英语成绩
# --------------------------------------------------------------------------
def plot_cet(S: dict, path: Path) -> Path:
    df = S["sem2"]
    order = ["计算机科学与技术", "人工智能", "软件工程"]
    fig, axes = plt.subplots(1, 2, figsize=(7.2, 2.9),
                             gridspec_kw={"wspace": 0.34, "width_ratios": [1.25, 1]})
    rng = np.random.default_rng(2)

    ax = axes[0]
    for i, m in enumerate(order, start=1):
        v = df.loc[df["major"] == m, "cet4_score"].dropna().values
        ax.boxplot([v], positions=[i], widths=0.32, patch_artist=True,
                   showfliers=False, whis=1.5,
                   boxprops=dict(facecolor="white", edgecolor=PALETTE[m], linewidth=0.9),
                   medianprops=dict(color=PALETTE[m], linewidth=1.2),
                   whiskerprops=dict(color="#555555", linewidth=0.7),
                   capprops=dict(color="#555555", linewidth=0.7))
        ax.scatter(i + rng.normal(0, 0.04, len(v)), v, s=3.0,
                   facecolor=PALETTE[m], edgecolor="none", alpha=0.28, zorder=2)
    ax.axhline(425, color="#666666", linewidth=0.6, linestyle=(0, (4, 3)))
    ax.text(3.44, 432, "425", fontsize=7.4, color="#555555", ha="right")
    ax.set_xticks(range(1, 4))
    ax.set_xticklabels([SHORT[m] for m in order], fontsize=8.2)
    ax.set_ylim(420, 700)
    ax.set_ylabel("CET-4 成绩")
    ax.yaxis.set_major_locator(MultipleLocator(50))
    _clean(ax)
    _panel_label(ax, "(a)")

    ax = axes[1]
    cet = S["cet"]
    xs = np.arange(3)
    vals = [cet.loc[m, "cet6_rate"] for m in order]
    cols = ["#d9d9d9" if m == "计算机科学与技术" else PALETTE[m] for m in order]
    ax.bar(xs, vals, width=0.5, color=cols, edgecolor="#333333", linewidth=0.5)
    for i, m in enumerate(order):
        if m == "计算机科学与技术":
            ax.text(i, 3, "n/a", ha="center", va="bottom", fontsize=7.6, color="#555555")
        else:
            ax.text(i, vals[i] + 2.5, f"{vals[i]:.0f}", ha="center",
                    va="bottom", fontsize=7.6, color="#333333")
    ax.set_xticks(xs)
    ax.set_xticklabels([SHORT[m] for m in order], fontsize=8.2)
    ax.set_ylim(0, 100)
    ax.set_ylabel("CET-6 有成绩比例 / %")
    ax.yaxis.set_major_locator(MultipleLocator(20))
    _clean(ax)
    _panel_label(ax, "(b)")

    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 7  卷度结构
# --------------------------------------------------------------------------
def plot_radar(S: dict, path: Path) -> Path:
    from .data_pipeline import MAJOR3
    norm = S["juan_norm"]
    labels = ["绩点水平", "高绩点密度", "低分反向", "英语水平", "挂科反向"]
    ang = np.linspace(0, 2 * np.pi, len(labels), endpoint=False).tolist()
    ang += ang[:1]

    fig, ax = plt.subplots(figsize=(4.2, 3.9), subplot_kw=dict(polar=True))
    for m in MAJOR3:
        v = [float(norm.loc[m, k]) for k in labels]
        v += v[:1]
        ax.plot(ang, v, color=PALETTE[m], linewidth=1.1, label=SHORT[m],
                marker=MARKERS[m], markersize=3.2)
        ax.fill(ang, v, color=PALETTE[m], alpha=0.06)

    ax.set_xticks(ang[:-1])
    ax.set_xticklabels(labels, fontsize=8.2)
    ax.set_ylim(0, 100)
    ax.set_yticks([25, 50, 75, 100])
    ax.set_yticklabels(["25", "50", "75", "100"], fontsize=7.0, color="#777777")
    ax.grid(color="#e0e0e0", linewidth=0.6)
    ax.spines["polar"].set_color("#cccccc")
    ax.spines["polar"].set_linewidth(0.6)
    ax.tick_params(pad=1.5)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=3,
              fontsize=7.6, handlelength=1.2, columnspacing=1.0)
    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 8  能力指数经验分布
# --------------------------------------------------------------------------
def plot_ability(S: dict, path: Path) -> Path:
    from .data_pipeline import MAJOR3
    df = S["sem2"]
    fig, axes = plt.subplots(1, 2, figsize=(7.2, 2.9),
                             gridspec_kw={"wspace": 0.3, "width_ratios": [1.35, 1]})

    ax = axes[0]
    for m in MAJOR3:
        v = np.sort(df.loc[df["major"] == m, "ability"].values)
        y = np.arange(1, len(v) + 1) / len(v)
        ax.step(v, y, where="post", color=PALETTE[m], linewidth=1.0,
                label=SHORT[m])
    ax.axhline(0.8, color="#777777", linewidth=0.55, linestyle=(0, (4, 3)))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 1.0)
    ax.set_xlabel("能力指数")
    ax.set_ylabel("累积比例 $F(x)$")
    ax.xaxis.set_major_locator(MultipleLocator(20))
    ax.yaxis.set_major_locator(MultipleLocator(0.2))
    ax.legend(loc="upper left", fontsize=7.4)
    _clean(ax, "both")
    _panel_label(ax, "(a)")

    ax = axes[1]
    ab = S["ability"]
    vals = [ab.loc[m, "top20_rate"] for m in MAJOR3]
    ax.barh(np.arange(3), vals, height=0.5, color=[PALETTE[m] for m in MAJOR3],
            edgecolor="#333333", linewidth=0.5)
    for i, v in enumerate(vals):
        ax.text(v + 0.7, i, f"{v:.1f}", va="center", fontsize=7.6, color="#333333")
    ax.set_yticks(np.arange(3))
    ax.set_yticklabels([SHORT[m] for m in MAJOR3], fontsize=8.2)
    ax.invert_yaxis()
    ax.set_xlim(0, 26)
    ax.set_xlabel("能力指数 $\\geq 80$ 占比 / %")
    ax.xaxis.set_major_locator(MultipleLocator(10))
    _clean(ax, "x")
    _panel_label(ax, "(b)")

    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 9  三维分布
# --------------------------------------------------------------------------
def plot_3d(S: dict, path: Path) -> Path:
    from .data_pipeline import MAJOR3
    df = S["sem2"]
    fig = plt.figure(figsize=(5.6, 4.9))
    ax = fig.add_subplot(111, projection="3d")
    for m in MAJOR3:
        sub = df[df["major"] == m]
        ax.scatter(sub["sem2_gpa"], sub["sem1_gpa"], sub["d_gpa"], s=6,
                   marker=MARKERS[m], color=PALETTE[m], alpha=0.55,
                   depthshade=False, edgecolors="none", label=SHORT[m])
    ax.set_xlabel("大一下绩点", labelpad=2)
    ax.set_ylabel("大一上绩点", labelpad=2)
    ax.set_zlabel("$\\Delta$绩点", labelpad=2)
    ax.view_init(elev=16, azim=-58)
    ax.set_xlim(1.0, 4.7)
    ax.set_ylim(0.8, 4.7)
    ax.set_zlim(-1.6, 1.0)
    for axis in (ax.xaxis, ax.yaxis, ax.zaxis):
        axis.pane.set_facecolor((1.0, 1.0, 1.0, 0.0))
        axis.pane.set_edgecolor("#cccccc")
        axis._axinfo["grid"].update({"color": "#e2e2e2", "linewidth": 0.5})
    ax.tick_params(labelsize=7.4, pad=0)
    ax.legend(loc="upper left", fontsize=7.4, markerscale=1.6, bbox_to_anchor=(-0.02, 0.98))
    fig.subplots_adjust(left=0.02, right=0.88, top=0.94, bottom=0.06)
    return _save(fig, path)


# --------------------------------------------------------------------------
# 图 10  分层—专业矩阵
# --------------------------------------------------------------------------
def plot_heatmap(S: dict, path: Path) -> Path:
    from .data_pipeline import MAJOR_ORDER, Q_ORDER
    row = S["q_rowpct"]
    cnt = S["q_counts"]
    data = row.values.astype(float)

    fig, ax = plt.subplots(figsize=(4.6, 2.9))
    im = ax.imshow(data, cmap="Blues", vmin=0, vmax=100, aspect="auto")
    ax.set_xticks(range(len(MAJOR_ORDER)))
    ax.set_xticklabels([SHORT[m] for m in MAJOR_ORDER], fontsize=8.2, rotation=0)
    ax.set_yticks(range(len(Q_ORDER)))
    ax.set_yticklabels([q.replace("（低）", "").replace("（高）", "") for q in Q_ORDER],
                       fontsize=8.4)
    ax.set_xlabel("分流专业")
    ax.set_ylabel("平均分分层")

    for i in range(data.shape[0]):
        for j in range(data.shape[1]):
            v = data[i, j]
            ax.text(j, i, f"{v:.1f}" if v > 0 else "—", ha="center", va="center",
                    fontsize=8.0, color="white" if v > 55 else "#222222")
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(length=0)
    cb = fig.colorbar(im, ax=ax, fraction=0.032, pad=0.02)
    cb.set_label("层内占比 / %", fontsize=7.8)
    cb.ax.tick_params(labelsize=7.2, width=0.5)
    cb.outline.set_linewidth(0.5)
    return _save(fig, path)


# --------------------------------------------------------------------------
def generate_static(S: dict, out_dir: Path) -> dict[str, Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    files = {
        "sankey": out_dir / "fig1_sankey_sem1.png",
        "box_sem1": out_dir / "fig2_box_sem1.png",
        "box_sem2": out_dir / "fig3_box_sem2.png",
        "extremes": out_dir / "fig4_extremes.png",
        "scatter": out_dir / "fig5_sem1_sem2_scatter.png",
        "cet": out_dir / "fig6_cet.png",
        "radar": out_dir / "fig7_juan_radar.png",
        "ability": out_dir / "fig8_ability.png",
        "3d": out_dir / "fig9_gpa_3d.png",
        "heatmap": out_dir / "fig10_q_heatmap.png",
    }
    plot_alluvial(S, files["sankey"])
    plot_box_sem1(S, files["box_sem1"])
    plot_box_sem2(S, files["box_sem2"])
    plot_extremes(S, files["extremes"])
    plot_scatter_sem1_sem2(S, files["scatter"])
    plot_cet(S, files["cet"])
    plot_radar(S, files["radar"])
    plot_ability(S, files["ability"])
    plot_3d(S, files["3d"])
    plot_heatmap(S, files["heatmap"])
    return files
