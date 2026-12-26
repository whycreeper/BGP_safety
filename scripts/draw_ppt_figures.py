# -*- coding: utf-8 -*-
"""
生成 PPT 第 1 页的三类 BGP 控制平面异常拓扑示意图（figures/bgp_three_anomalies_ppt.png）。
运行方式（在仓库根目录执行）：
    python scripts/draw_ppt_figures.py
"""

import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Circle, FancyArrowPatch

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

THU_PURPLE = "#660874"
NORMAL_AS_BG = "#EEF4FA"
NORMAL_AS_BD = "#3B6998"
VICTIM_BG = "#E8F5E9"
VICTIM_BD = "#2E7D32"
ATTACK_BG = "#FDEDEC"
ATTACK_BD = "#C0392B"
SLATE = "#222222"


def draw_node(ax, x, y, label, sublabel="", bg=NORMAL_AS_BG, bd=NORMAL_AS_BD, r=0.45):
    c = Circle((x, y), r, facecolor=bg, edgecolor=bd, linewidth=2.4, zorder=4)
    ax.add_patch(c)
    ax.text(x, y + (0.10 if sublabel else 0.0), label, fontsize=12.5, fontweight="bold",
            color=SLATE, ha="center", va="center", zorder=5)
    if sublabel:
        ax.text(x, y - 0.16, sublabel, fontsize=9.2, color=bd, fontweight="bold",
                ha="center", va="center", zorder=5)


def draw_edge(ax, p1, p2, color="#4A607A", style="-", lw=2.3, arrow=True, label="", lpos=(0, 0)):
    arr_style = "-|>,head_length=6.2,head_width=3.6" if arrow else "-"
    patch = FancyArrowPatch(
        p1, p2,
        arrowstyle=arr_style,
        linestyle=style,
        linewidth=lw,
        color=color,
        shrinkA=25, shrinkB=25,
        zorder=3
    )
    ax.add_patch(patch)
    if label:
        ax.text(lpos[0], lpos[1], label, fontsize=9.8, color=color, fontweight="bold",
                ha="center", va="center",
                bbox=dict(boxstyle="round,pad=0.22", facecolor="white", edgecolor=color, alpha=0.96, lw=1.1),
                zorder=6)


def make_ppt_anomalies(out_path):
    fig, axes = plt.subplots(1, 3, figsize=(12.6, 3.60), dpi=300)
    fig.patch.set_facecolor("white")

    titles = [
        "(a) 起源劫持",
        "(b) 路由泄漏",
        "(c) 路径操纵",
    ]

    for idx, ax in enumerate(axes):
        ax.set_xlim(0, 4.4)
        ax.set_ylim(0.35, 3.75)
        ax.set_aspect("equal")
        ax.axis("off")

        card = FancyBboxPatch(
            (0.08, 0.42), 4.24, 3.25,
            boxstyle="round,pad=0.04,rounding_size=0.12",
            facecolor="#F8F7FA", edgecolor="#DCD6E2", linewidth=1.4, zorder=1
        )
        ax.add_patch(card)
        ax.text(2.20, 3.38, titles[idx], fontsize=14.5, fontweight="bold",
                color=THU_PURPLE, ha="center", va="center")

    # (a) Origin Hijack
    ax = axes[0]
    draw_node(ax, 0.75, 1.05, "AS A", "合法起源", bg=VICTIM_BG, bd=VICTIM_BD)
    draw_node(ax, 1.42, 2.52, "AS B", "上游网络")
    draw_node(ax, 2.98, 2.52, "AS D", "受害观测域")
    draw_node(ax, 3.65, 1.05, "AS X", "劫持者", bg=ATTACK_BG, bd=ATTACK_BD)

    draw_edge(ax, (0.75, 1.05), (1.42, 2.52), color="#2E7D32", lw=2.3,
              label="Path: [A]", lpos=(0.74, 1.88))
    draw_edge(ax, (1.42, 2.52), (2.98, 2.52), color="#2E7D32", lw=2.3,
              label="Path: [B, A]", lpos=(2.20, 2.90))
    draw_edge(ax, (3.65, 1.05), (2.98, 2.52), color="#C0392B", lw=2.5, style="--",
              label="冒充起源\nPath: [X]", lpos=(3.54, 1.88))

    # (b) Route Leak
    ax = axes[1]
    draw_node(ax, 0.70, 1.05, "AS A", "合法起源", bg=VICTIM_BG, bd=VICTIM_BD)
    draw_node(ax, 1.45, 2.52, "AS P1", "提供商 1")
    draw_node(ax, 3.05, 2.52, "AS P2", "提供商 2")
    draw_node(ax, 2.25, 1.05, "AS L", "泄漏方", bg=ATTACK_BG, bd=ATTACK_BD)

    draw_edge(ax, (0.70, 1.05), (1.45, 2.52), color="#2E7D32", lw=2.3,
              label="C2P 上报", lpos=(0.74, 1.88))
    draw_edge(ax, (1.45, 2.52), (2.25, 1.05), color="#3B6998", lw=2.3,
              label="P2C 路由", lpos=(1.60, 1.76))
    draw_edge(ax, (2.25, 1.05), (3.05, 2.52), color="#C0392B", lw=2.5, style="--",
              label="违背无谷导出\n[L, P1, A]", lpos=(3.34, 1.82))

    # (c) Path Manipulation
    ax = axes[2]
    draw_node(ax, 0.75, 1.05, "AS A", "合法起源", bg=VICTIM_BG, bd=VICTIM_BD)
    draw_node(ax, 1.45, 2.52, "AS B", "提供商")
    draw_node(ax, 2.98, 2.52, "AS D", "开启 ROV")
    draw_node(ax, 3.65, 1.05, "AS X", "攻击者", bg=ATTACK_BG, bd=ATTACK_BD)

    draw_edge(ax, (0.75, 1.05), (1.45, 2.52), color="#2E7D32", lw=2.2)
    draw_edge(ax, (1.45, 2.52), (2.98, 2.52), color="#2E7D32", lw=2.2,
              label="合法长路径", lpos=(2.20, 2.90))
    draw_edge(ax, (0.75, 1.05), (3.65, 1.05), color="#C0392B", lw=2.1, style=":",
              arrow=False, label="× 伪造邻接边 (X-A)", lpos=(2.20, 0.72))
    draw_edge(ax, (3.65, 1.05), (2.98, 2.52), color="#C0392B", lw=2.5, style="--",
              label="绕过 ROV\nPath: [X, A]", lpos=(3.54, 1.88))

    plt.subplots_adjust(left=0.008, right=0.992, top=0.98, bottom=0.02, wspace=0.04)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    plt.savefig(out_path, dpi=300)
    plt.close(fig)
    print(f"GENERATED_OK: {out_path}")


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    make_ppt_anomalies(os.path.join(base_dir, "figures", "bgp_three_anomalies_ppt.png"))
