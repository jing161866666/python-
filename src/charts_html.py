# -*- coding: utf-8 -*-
"""交互式图表（Plotly）——生成可离线打开的独立 HTML。"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
import plotly.graph_objects as go

from .data_pipeline import COLORS, MAJOR3, MAJOR_ORDER, Q_ORDER

PLOTLY_CONFIG = {
    "displayModeBar": True,
    "displaylogo": False,
    "responsive": True,
    "modeBarButtonsToRemove": ["lasso3d", "select2d", "lasso2d"],
}
FONT = "Microsoft YaHei, PingFang SC, Noto Sans CJK SC, Arial"


def _rgba(hex_color: str, alpha: float) -> str:
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return f"rgba({r},{g},{b},{alpha})"


# --------------------------------------------------------------------------
# 图 1：分流桑基图（交互）
# --------------------------------------------------------------------------
def build_sankey_html(S: dict, path: Path) -> Path:
    ct = S["q_counts"]
    rowpct = S["q_rowpct"]
    q_ranges = S["q_ranges"]
    total = int(ct[MAJOR_ORDER].values.sum())

    # 节点顺序：Q4→Q1，专业按 计算机/人工智能/软件/网安
    q_order = ["Q4（高）", "Q3", "Q2", "Q1（低）"]
    q_labels, q_counts = [], []
    for q in q_order:
        lo, hi, n = q_ranges[q]
        q_labels.append(f"{q}  {lo:.1f}–{hi:.1f}<br>{n}人（{n / total * 100:.1f}%）")
        q_counts.append(n)
    m_labels = []
    for m in MAJOR_ORDER:
        n = int(ct[m].sum())
        m_labels.append(f"{m}<br>{n}人（{n / total * 100:.1f}%）")

    labels = q_labels + m_labels
    node_colors = ["#9E9E9E"] * 4 + [COLORS[m] for m in MAJOR_ORDER]

    source, target, value, link_colors, customdata = [], [], [], [], []
    for i, q in enumerate(q_order):
        for j, m in enumerate(MAJOR_ORDER):
            v = int(ct.loc[q, m])
            if v <= 0:
                continue
            source.append(i)
            target.append(4 + j)
            value.append(v)
            link_colors.append(_rgba(COLORS[m], 0.45))
            customdata.append(
                [
                    q.replace("（高）", "").replace("（低）", ""),
                    m,
                    round(v / q_counts[i] * 100, 1),
                    round(v / total * 100, 1),
                ]
            )

    # 手算节点纵坐标（Plotly fixed 布局中 y 为节点中心，总高度按人数缩放）
    def centers(counts, gap=0.018):
        total_h = sum(counts)
        scale = (1 - gap * (len(counts) - 1)) / total_h
        out, y = [], 0.0
        for c in counts:
            h = c * scale
            out.append(y + h / 2)
            y += h + gap
        return out

    ys_q = centers([int(ct.loc[q].sum()) for q in q_order])
    ys_m = centers([int(ct[m].sum()) for m in MAJOR_ORDER])

    fig = go.Figure(
        go.Sankey(
            arrangement="fixed",
            node=dict(
                pad=26,
                thickness=18,
                line=dict(color="white", width=0),
                label=labels,
                color=node_colors,
                x=[0.01] * 4 + [0.99] * 4,
                y=ys_q + ys_m,
                hovertemplate="%{label}<br>共 %{value} 人<extra></extra>",
            ),
            link=dict(
                source=source,
                target=target,
                value=value,
                color=link_colors,
                customdata=customdata,
                hovertemplate=(
                    "%{customdata[0]} → %{customdata[1]}<br>"
                    "%{value} 人（占该层 %{customdata[2]:.1f}%，占全样本 %{customdata[3]:.1f}%）"
                    "<extra></extra>"
                ),
            ),
        )
    )
    fig.update_layout(
        font=dict(family=FONT, size=14, color="#333333"),
        paper_bgcolor="white",
        plot_bgcolor="white",
        height=700,
        margin=dict(l=10, r=10, t=10, b=10),
        hoverlabel=dict(font=dict(family=FONT, size=13)),
    )

    # 交叉表
    rows = []
    for q in Q_ORDER:
        lo, hi, n = q_ranges[q]
        cells = [f"<td class='qcell'><b>{q}</b><br><span class='muted'>{lo:.1f}–{hi:.1f}</span></td>"]
        for m in MAJOR_ORDER:
            v = int(ct.loc[q, m])
            p = rowpct.loc[q, m]
            cells.append(f"<td>{v}<br><span class='muted'>{p:.1f}%</span></td>")
        cells.append(f"<td><b>{n}</b></td>")
        rows.append("<tr>" + "".join(cells) + "</tr>")
    rows.append(
        "<tr class='total'><td><b>合计</b></td>"
        + "".join(f"<td><b>{int(ct[m].sum())}</b></td>" for m in MAJOR_ORDER)
        + f"<td><b>{total}</b></td></tr>"
    )
    table_html = f"""
    <table>
      <thead><tr><th>成绩分层 / 分数区间</th>
      {''.join(f'<th>{m}</th>' for m in MAJOR_ORDER)}<th>合计</th></tr></thead>
      <tbody>{''.join(rows)}</tbody>
    </table>
    <p class="note">单元格上行为人数，下行为该层内部占比；合计行为各专业总人数。Q1 为最低 25%，Q4 为最高 25%。</p>
    """
    legend = "".join(
        f"<span class='legend-item'><i style='background:{COLORS[m]}'></i>{m}</span>"
        for m in MAJOR_ORDER
    )

    plot_html = fig.to_html(
        include_plotlyjs="inline",
        full_html=False,
        div_id="sankey",
        config=PLOTLY_CONFIG,
    )
    template = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>大一上成绩分层与专业分流</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; padding: 32px 20px 48px; background: #F4F5F7;
         font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif; color: #222; }
  .card { max-width: 1240px; margin: 0 auto; background: #fff; border-radius: 14px;
          box-shadow: 0 8px 30px rgba(0,0,0,0.07); padding: 30px 38px 34px; }
  h1 { margin: 0 0 8px; font-size: 30px; letter-spacing: 1px; }
  .sub { margin: 0; color: #777; font-size: 15px; }
  .legend { margin: 18px 0 4px; display: flex; flex-wrap: wrap; gap: 22px; font-size: 14px; color: #444; }
  .legend-item i { display: inline-block; width: 14px; height: 14px; border-radius: 3px;
                   margin-right: 7px; vertical-align: -2px; }
  #sankey { width: 100%; }
  table { width: 100%; border-collapse: collapse; margin-top: 20px; font-size: 14px; }
  th, td { border-bottom: 1px solid #ECECEC; padding: 10px 8px; text-align: center; }
  th { background: #F7F8FA; font-weight: 600; color: #444; }
  td.qcell { text-align: left; padding-left: 14px; }
  .muted { color: #999; font-size: 12px; }
  tr.total td { border-top: 2px solid #DDD; background: #FAFAFA; }
  .note { color: #8A8A8A; font-size: 13px; line-height: 1.8; margin-top: 12px; }
  .hint { color: #999; font-size: 13px; margin: 0 0 4px; }
  @media (max-width: 900px) {
    .card { padding: 20px 14px; }
    h1 { font-size: 23px; }
  }
</style>
</head>
<body>
<div class="card">
  <h1>大一上成绩分层与专业分流</h1>
  <p class="sub">2025 级计算机大类 · n=373 · 按大一上首修平均分等人数四分 · 流带宽度=人数</p>
  <div class="legend">__LEGEND__</div>
  <p class="hint">鼠标悬停查看人数与占比；点击图例可显示/隐藏专业；右上角可下载 PNG。</p>
  __PLOT__
  __TABLE__
</div>
</body>
</html>
"""
    path.write_text(
        template.replace("__LEGEND__", legend).replace("__PLOT__", plot_html).replace("__TABLE__", table_html),
        encoding="utf-8",
    )
    return path


# --------------------------------------------------------------------------
# 图 2：三专业绩点 3D 散点（交互）
# --------------------------------------------------------------------------
def build_3d_html(S: dict, path: Path) -> Path:
    df: pd.DataFrame = S["sem2"].copy()
    fig = go.Figure()
    for m in MAJOR3:
        sub = df[df["major"] == m]
        customdata = []
        for _, r in sub.iterrows():
            cet6 = "未提供/未报考" if pd.isna(r["cet6_score"]) else int(r["cet6_score"])
            cet4 = "未提供/缺考" if pd.isna(r["cet4_score"]) else int(r["cet4_score"])
            customdata.append(
                [
                    str(r["id"]),
                    round(float(r["sem1_gpa"]), 4),
                    round(float(r["sem2_gpa"]), 4),
                    round(float(r["d_gpa"]), 4),
                    cet4,
                    cet6,
                    int(r["fail_num"]) if pd.notna(r["fail_num"]) else 0,
                ]
            )
        fig.add_trace(
            go.Scatter3d(
                x=sub["sem2_gpa"].round(4),
                y=sub["sem1_gpa"].round(4),
                z=sub["d_gpa"].round(4),
                mode="markers",
                name=m,
                marker=dict(size=4, color=COLORS[m], opacity=0.75, line=dict(width=0)),
                customdata=customdata,
                hovertemplate=(
                    "<b>" + m + "</b>　%{customdata[0]}<br>"
                    "大一上绩点：%{customdata[1]:.4f}<br>"
                    "大一下绩点：%{customdata[2]:.4f}<br>"
                    "绩点变化：%{customdata[3]:+.4f}<br>"
                    "CET4：%{customdata[4]}　CET6：%{customdata[5]}<br>"
                    "不及格门数：%{customdata[6]}<extra></extra>"
                ),
            )
        )

    fig.update_layout(
        font=dict(family=FONT, size=13, color="#333333"),
        paper_bgcolor="white",
        height=760,
        margin=dict(l=0, r=0, t=30, b=0),
        legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="center", x=0.5,
                    bgcolor="rgba(255,255,255,0.8)", font=dict(size=14)),
        scene=dict(
            xaxis=dict(title="大一下绩点", range=[1.0, 4.7], gridcolor="#E6E6E6",
                       backgroundcolor="#FAFAFA", showbackground=True, zerolinecolor="#CCCCCC"),
            yaxis=dict(title="大一上绩点", range=[0.8, 4.7], gridcolor="#E6E6E6",
                       backgroundcolor="#FAFAFA", showbackground=True, zerolinecolor="#CCCCCC"),
            zaxis=dict(title="绩点变化", range=[-1.6, 1.0], gridcolor="#E6E6E6",
                       backgroundcolor="#FAFAFA", showbackground=True, zerolinecolor="#CCCCCC"),
            camera=dict(eye=dict(x=1.75, y=-1.75, z=1.15)),
            aspectmode="manual",
            aspectratio=dict(x=1.0, y=1.0, z=0.72),
        ),
        hoverlabel=dict(font=dict(family=FONT, size=13)),
    )
    plot_html = fig.to_html(
        include_plotlyjs="inline",
        full_html=False,
        div_id="gpa3d",
        config=PLOTLY_CONFIG,
    )
    template = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>大一下三专业绩点 3D 对比</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; padding: 30px 18px 40px; background: #F4F5F7;
         font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif; color: #222; }
  .card { max-width: 1180px; margin: 0 auto; background: #fff; border-radius: 14px;
          box-shadow: 0 8px 30px rgba(0,0,0,0.07); padding: 26px 30px 28px; }
  h1 { margin: 0 0 8px; font-size: 28px; letter-spacing: 1px; }
  .sub { margin: 0; color: #777; font-size: 15px; line-height: 1.7; }
  #gpa3d { width: 100%; }
  .hint { color: #888; font-size: 13px; margin: 4px 0; }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 10px; background: #EEF2F8;
           color: #4A6FA5; font-size: 12px; margin-right: 6px; }
  @media (max-width: 900px) { h1 { font-size: 22px; } }
</style>
</head>
<body>
<div class="card">
  <h1>大一下三专业绩点 3D 对比</h1>
  <p class="sub">n=252 · x=大一下单学期绩点 · y=大一上绩点 · z=绩点变化<br>
  颜色区分专业；点越靠上表示大一下相对大一上进步越多，越靠下表示退步越多。</p>
  <p class="hint"><span class="badge">拖动旋转</span><span class="badge">滚轮缩放</span>鼠标悬停查看一卡通号、CET、挂科等明细。</p>
  __PLOT__
  <p class="hint">注：大一下绩点由“大一学年累计绩点×48 − 大一上绩点×23.75”除以 24.25 反推；计算机专业 CET6 整列为 0，按“未提供”处理。</p>
</div>
</body>
</html>
"""
    path.write_text(template.replace("__PLOT__", plot_html), encoding="utf-8")
    return path


def generate_html(S: dict, out_dir: Path) -> dict[str, Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    return {
        "sankey_html": build_sankey_html(S, out_dir / "sankey_sem1.html"),
        "3d_html": build_3d_html(S, out_dir / "gpa_3d.html"),
    }
