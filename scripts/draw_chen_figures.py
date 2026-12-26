# -*- coding: utf-8 -*-
"""
生成第二部分（传统机器学习、数据与评估比较，3 分钟精简版 4 页）答辩 PPT 所需配图：
    figures/chen_cross_event_collapse.png   (第 1 页：早期蠕虫时间片分类跨事件泛化崩塌)
    figures/chen_dfoh_ares_benchmark.png    (第 2 页：DFOH 采样消融与 Ares/DFOH 路径劫持对比)
    figures/chen_eval_discrepancy.png       (第 3 页：Ares 实网告警构成与 DFOH 跨基准落差)

运行方式（在仓库根目录执行）：
    python3 scripts/draw_chen_figures.py
"""

import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Heiti SC", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

THU_PURPLE = "#660874"
SLATE_BLUE = "#3B6998"
TEAL = "#2A7B6F"
CORAL = "#C0392B"
AMBER = "#D4822A"
GRAY_DARK = "#333333"
GRAY_MID = "#666666"
GRAY_LIGHT = "#A8B0BA"
GRID_COLOR = "#E4E6EC"


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CCCCCC")
    ax.spines["bottom"].set_color("#CCCCCC")
    ax.tick_params(colors=GRAY_DARK, labelsize=9.4)


def make_fig_slide1(out_path):
    """第 1 页：早期时间片分类跨事件留出测试的性能落差（HPSR'12, ICMLC'12, SMC'14）。"""
    fig, ax = plt.subplots(figsize=(6.45, 3.72), dpi=300)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    labels = [
        "SVM\n(HPSR'12, F1)",
        "Naive Bayes\n(ICMLC'12, F1)",
        "C5 决策树\n(SMC'14, Acc)",
        "ELM-37\n(SMC'14, Acc)",
    ]
    best_vals = [86.1, 69.7, 78.8, 80.0]
    worst_vals = [22.2, 32.1, 23.8, 21.7]
    best_notes = ["Slammer", "Slammer", "Code Red", "Code Red"]
    worst_notes = ["Nimda", "Nimda", "Slammer", "Slammer"]

    x = np.arange(len(labels))
    w = 0.36

    bars1 = ax.bar(x - w / 2, best_vals, width=w, color=THU_PURPLE, edgecolor="none",
                   label="最佳留出事件", zorder=3)
    bars2 = ax.bar(x + w / 2, worst_vals, width=w, color=CORAL, alpha=0.88, edgecolor="none",
                   label="最差留出事件", zorder=3)

    ax.set_ylim(0, 120)
    ax.set_yticks([0, 20, 40, 60, 80, 100])
    ax.set_ylabel("指标值（%）", fontsize=9.8, fontweight="bold", color=GRAY_DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9.1, color=GRAY_DARK)
    ax.yaxis.grid(True, linestyle="--", linewidth=0.7, color=GRID_COLOR, zorder=0)
    ax.set_axisbelow(True)
    style_axes(ax)

    for b, val, note in zip(bars1, best_vals, best_notes):
        cx = b.get_x() + b.get_width() / 2
        ax.text(cx, val + 2.2, f"{val:.1f}%",
                ha="center", va="bottom", fontsize=9.3, fontweight="bold", color=THU_PURPLE)
        ax.text(cx, val * 0.48, f"测\n{note}",
                ha="center", va="center", fontsize=7.5, color="white", linespacing=1.12)

    for b, val, note in zip(bars2, worst_vals, worst_notes):
        cx = b.get_x() + b.get_width() / 2
        ax.text(cx, val + 2.2, f"{val:.1f}%",
                ha="center", va="bottom", fontsize=9.3, fontweight="bold", color=CORAL)
        ax.text(cx, val * 0.48, f"测\n{note}",
                ha="center", va="center", fontsize=7.3, color="white", linespacing=1.10)

    ax.set_title("早期时间片分类跨蠕虫留出测试的性能崩塌",
                 fontsize=11.0, fontweight="bold", color=THU_PURPLE, pad=20, loc="left")
    ax.legend(frameon=False, loc="upper right", fontsize=8.8, ncol=2, bbox_to_anchor=(1.0, 1.09))

    ax.text(
        0.50, 0.92,
        "全正常 BCNET 流量上，HPSR'12 SVM 误报高达 20.8%–41.5%",
        transform=ax.transAxes, ha="center", va="center", fontsize=8.2, color="#7A3E10",
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#FCF5EE", edgecolor="#E6CAAA", lw=1.0),
    )

    plt.tight_layout(pad=0.45)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"GENERATED_OK: {out_path}")


def make_fig_slide2(out_path):
    """第 2 页：左图 DFOH 采样消融与 SEAL 对比；右图 Ares/DFOH/BEAM 在 Type-1 与 Type-U 上的召回率。"""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 2.84), dpi=300,
                                   gridspec_kw={"width_ratios": [1.0, 1.20], "wspace": 0.25})
    fig.patch.set_facecolor("white")

    ax1.set_facecolor("white")
    methods_a = ["SEAL\n(GNN 随机采样)", "r-DFOH\n(RF 随机采样)", "b-SEAL\n(GNN 均衡采样)", "DFOH\n(RF 均衡采样)"]
    tprs_a = [19.3, 49.1, 80.6, 90.9]
    fprs_a = [5.5, 0.2, 30.8, 1.9]
    colors_a = [GRAY_LIGHT, AMBER, SLATE_BLUE, THU_PURPLE]

    y = np.arange(len(methods_a))
    bars_a = ax1.barh(y, tprs_a, height=0.56, color=colors_a, zorder=3)
    ax1.set_yticks(y)
    ax1.set_yticklabels(methods_a, fontsize=9.1, color=GRAY_DARK)
    ax1.set_xlim(0, 126)
    ax1.set_xticks([0, 20, 40, 60, 80, 100])
    ax1.set_xlabel("均衡测试集检出率 TPR（%）", fontsize=9.4, fontweight="bold", color=GRAY_DARK)
    ax1.xaxis.grid(True, linestyle="--", linewidth=0.7, color=GRID_COLOR, zorder=0)
    ax1.set_axisbelow(True)
    style_axes(ax1)
    ax1.set_title("(a) 拓扑均衡采样对新链路检测的决定性作用（DFOH §7.4）",
                  fontsize=10.3, fontweight="bold", color=THU_PURPLE, pad=10, loc="left")

    for b, tpr, fpr in zip(bars_a, tprs_a, fprs_a):
        fpr_color = CORAL if fpr > 10 else GRAY_MID
        ax1.text(tpr + 1.8, b.get_y() + b.get_height() / 2,
                 f"{tpr:.1f}%", va="center", ha="left", fontsize=9.2,
                 fontweight="bold", color=THU_PURPLE if tpr > 90 else GRAY_DARK)
        ax1.text(tpr + 15.8, b.get_y() + b.get_height() / 2,
                 f"(FPR {fpr:.1f}%)", va="center", ha="left", fontsize=8.2,
                 color=fpr_color, fontweight="bold" if fpr > 10 else "normal")

    ax2.set_facecolor("white")
    groups = ["Type-1 新伪造边\n(目标: Tier-1)", "Type-1 新伪造边\n(目标: Content)",
              "Type-U 复用既有边\n(目标: Tier-1)", "Type-U 复用既有边\n(目标: Content)"]
    ares_r = [82.0, 89.3, 96.5, 83.9]
    dfoh_r = [57.5, 46.9, 0.0, 0.0]
    beam_r = [5.8, 2.4, 8.4, 1.4]

    x2 = np.arange(len(groups))
    w2 = 0.25
    b1 = ax2.bar(x2 - w2, ares_r, width=w2, color=THU_PURPLE, label="Ares (路由树)", zorder=3)
    b2 = ax2.bar(x2, dfoh_r, width=w2, color=SLATE_BLUE, label="DFOH (新链路)", zorder=3)
    b3 = ax2.bar(x2 + w2, beam_r, width=w2, color=GRAY_LIGHT, label="BEAM-auto", zorder=3)

    ax2.set_ylim(0, 124)
    ax2.set_yticks([0, 20, 40, 60, 80, 100])
    ax2.set_xticks(x2)
    ax2.set_xticklabels(groups, fontsize=8.7, color=GRAY_DARK)
    ax2.set_ylabel("精确前缀召回率（%）", fontsize=9.4, fontweight="bold", color=GRAY_DARK)
    ax2.yaxis.grid(True, linestyle="--", linewidth=0.7, color=GRID_COLOR, zorder=0)
    ax2.set_axisbelow(True)
    style_axes(ax2)
    ax2.set_title("(b) 路径劫持仿真召回对比：有新边 vs 无新边（Ares 表 5–6）",
                  fontsize=10.3, fontweight="bold", color=THU_PURPLE, pad=10, loc="left")
    ax2.legend(frameon=False, loc="upper center", fontsize=8.6, ncol=3, bbox_to_anchor=(0.50, 1.01))

    for bar in b1:
        v = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width() / 2, v + 2.0, f"{v:.1f}",
                 ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=THU_PURPLE)
    for bar in b2:
        v = bar.get_height()
        lbl = "0%" if v == 0 else f"{v:.1f}"
        ax2.text(bar.get_x() + bar.get_width() / 2, v + 2.0, lbl,
                 ha="center", va="bottom", fontsize=8.3,
                 fontweight="bold" if v == 0 else "normal",
                 color=CORAL if v == 0 else SLATE_BLUE)
    for bar in b3:
        v = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width() / 2, v + 2.0, f"{v:.1f}",
                 ha="center", va="bottom", fontsize=7.9, color=GRAY_MID)

    ax2.axvline(1.5, color="#D5BDDC", linestyle=":", linewidth=1.3, zorder=2)

    plt.subplots_adjust(left=0.145, right=0.985, top=0.85, bottom=0.19, wspace=0.25)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"GENERATED_OK: {out_path}")


def make_fig_slide3(out_path):
    """第 3 页：左图 Ares 30 天实网 1,666 条告警构成；右图同一系统 DFOH 在不同基准下的召回率落差。"""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 2.95), dpi=300,
                                   gridspec_kw={"width_ratios": [1.14, 1.0], "wspace": 0.25})
    fig.patch.set_facecolor("white")

    ax1.set_facecolor("white")
    cats = [
        "Anti-DDoS 清洗保护 [计TP]",
        "未确认告警 [剔除统计]",
        "新链路/备份链路 [误报]",
        "疑似路由泄漏 [计TP]",
        "外部库缺失/误判 [误报]",
        "疑似路径劫持 [计TP]",
        "配置错误/实验 [17 TP+7 剔除]",
    ]
    counts = [553, 467, 293, 161, 148, 20, 24]
    bar_colors = [AMBER, GRAY_LIGHT, CORAL, THU_PURPLE, "#E07B70", TEAL, "#8F8F99"]

    y1 = np.arange(len(cats))[::-1]
    bars1 = ax1.barh(y1, counts, height=0.62, color=bar_colors, zorder=3)
    ax1.set_yticks(y1)
    ax1.set_yticklabels(cats, fontsize=8.5, color=GRAY_DARK)
    ax1.set_xlim(0, 720)
    ax1.set_xticks([0, 100, 200, 300, 400, 500, 600])
    ax1.set_xlabel("30 天告警条数（总计 1,666 条，rrc03）", fontsize=9.2, fontweight="bold", color=GRAY_DARK)
    ax1.xaxis.grid(True, linestyle="--", linewidth=0.7, color=GRID_COLOR, zorder=0)
    ax1.set_axisbelow(True)
    style_axes(ax1)
    ax1.set_title("(a) 实网“真阳性”口径差异：Ares 表 10 人工复核拆解",
                  fontsize=10.2, fontweight="bold", color=THU_PURPLE, pad=9, loc="left")

    for b, c in zip(bars1, counts):
        extra = " (占TP 73.6%!)" if c == 553 else ""
        ax1.text(c + 9, b.get_y() + b.get_height() / 2, f"{c}{extra}",
                 va="center", ha="left", fontsize=8.3,
                 fontweight="bold" if c in (553, 20, 161) else "normal",
                 color="#9E5600" if c == 553 else GRAY_DARK)

    ax2.set_facecolor("white")
    benches = [
        "r-DFOH\n随机集",
        "DFOH\n均衡集",
        "r-DFOH\n均衡集",
        "DFOH\nAres T1",
        "DFOH\nAres TU",
    ]
    vals2 = [97.3, 90.9, 49.1, 46.9, 0.0]
    cols2 = [GRAY_LIGHT, THU_PURPLE, AMBER, SLATE_BLUE, CORAL]

    x2 = np.arange(len(benches))
    bars2 = ax2.bar(x2, vals2, width=0.50, color=cols2, zorder=3)
    ax2.set_ylim(0, 118)
    ax2.set_yticks([0, 20, 40, 60, 80, 100])
    ax2.set_xticks(x2)
    ax2.set_xticklabels(benches, fontsize=8.5, color=GRAY_DARK)
    ax2.set_ylabel("检出率 / 召回率（%）", fontsize=9.2, fontweight="bold", color=GRAY_DARK)
    ax2.yaxis.grid(True, linestyle="--", linewidth=0.7, color=GRID_COLOR, zorder=0)
    ax2.set_axisbelow(True)
    style_axes(ax2)
    ax2.set_title("(b) 同一系统 (DFOH) 在不同基准下的召回率落差",
                  fontsize=10.2, fontweight="bold", color=THU_PURPLE, pad=9, loc="left")

    for b, v in zip(bars2, vals2):
        lbl = "0.0%" if v == 0 else f"{v:.1f}%"
        ax2.text(b.get_x() + b.get_width() / 2, v + 2.5, lbl,
                 ha="center", va="bottom", fontsize=9.0, fontweight="bold",
                 color=CORAL if v == 0 else (THU_PURPLE if v == 90.9 else GRAY_DARK))

    ax2.annotate(
        "换基准/攻击类型\n落差超 40–90pp",
        xy=(3.0, 59.5), xytext=(3.15, 92.0),
        ha="center", va="center", fontsize=8.4, fontweight="bold", color=CORAL,
        arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.3),
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#FDEDEC", edgecolor="#E6B0AA", lw=0.9),
    )

    plt.subplots_adjust(left=0.192, right=0.985, top=0.86, bottom=0.19, wspace=0.23)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"GENERATED_OK: {out_path}")


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    fig_dir = os.path.join(base_dir, "figures")
    make_fig_slide1(os.path.join(fig_dir, "chen_cross_event_collapse.png"))
    make_fig_slide2(os.path.join(fig_dir, "chen_dfoh_ares_benchmark.png"))
    make_fig_slide3(os.path.join(fig_dir, "chen_eval_discrepancy.png"))
