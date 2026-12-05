# -*- coding: utf-8 -*-
"""
analysis.py
===========
《Python语言与数据科学》期末大作业一键运行入口。

用法：
    python analysis.py

依次完成：
    1. 数据清洗、关联、指标与统计  -> output/*.csv, analysis_summary.*
    2. 静态图（matplotlib）          -> output/figures/*.png
    3. 交互图（Plotly）              -> output/sankey_sem1.html, output/gpa_3d.html
    4. Word 总结报告                 -> output/期末大作业_报告.docx
"""
from __future__ import annotations

import sys
import time
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from src.charts_html import generate_html  # noqa: E402
from src.charts_static import generate_static  # noqa: E402
from src.data_pipeline import FIG, OUT, build_all  # noqa: E402
from src.report import build_report  # noqa: E402


def main():
    t0 = time.time()
    print("=" * 70)
    print("《Python语言与数据科学》期末大作业")
    print("从分流到分层：2025 级计算机大类成绩结构与专业选择")
    print("=" * 70)

    print("\n[1/4] 数据清洗、关联与统计分析 ...")
    S = build_all(verbose=True)

    print("\n[2/4] 生成静态图表 ...")
    figs = generate_static(S, FIG)
    for k, v in figs.items():
        print(f"    ✓ {v.name}  ({v.stat().st_size / 1024:.0f} KB)")

    print("\n[3/4] 生成交互式 HTML ...")
    htmls = generate_html(S, OUT)
    for k, v in htmls.items():
        print(f"    ✓ {v.name}  ({v.stat().st_size / 1024 / 1024:.1f} MB)")

    print("\n[4/4] 生成 Word 报告 ...")
    report = build_report(S)
    print(f"    ✓ {report.name}  ({report.stat().st_size / 1024:.0f} KB)")

    print("\n完成，用时 %.1f 秒。" % (time.time() - t0))
    print(f"输出目录：{OUT}")
    print("  - 报告：output/期末大作业_报告.docx")
    print("  - 交互：output/sankey_sem1.html, output/gpa_3d.html")
    print("  - 数据：output/students_sem2_clean.csv")


if __name__ == "__main__":
    main()
