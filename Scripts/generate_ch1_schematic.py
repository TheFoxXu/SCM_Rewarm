#!/usr/bin/env python3
"""Generate Chapter 1 schematic figure: Two-stage warm-helium forced-convection rewarming and control-volume model."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch

WARMUP_DIR = Path("/Users/caijinpeng/Desktop/Database/课题/SCM-Warmup")
FIG_DIR = WARMUP_DIR / "Figures"
OUT_LATEX_DIR = WARMUP_DIR / "LaTeX" / "Img"

MM_TO_INCH = 1.0 / 25.4
FIG_WIDTH_IN = 183.0 * MM_TO_INCH
FIG_HEIGHT_IN = 82.0 * MM_TO_INCH


def add_box(ax, x, y, w, h, *, fc="white", ec="#1D4ED8", lw=1.1, ls="-", radius=0.06, zorder=2):
    box = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle=f"round,pad=0.0,rounding_size={radius}",
        facecolor=fc,
        edgecolor=ec,
        linewidth=lw,
        linestyle=ls,
        zorder=zorder,
    )
    ax.add_patch(box)
    return box


def main() -> None:
    plt.rcParams.update(
        {
            "font.family": "serif",
            "font.serif": ["Songti SC", "Times New Roman", "Arial", "DejaVu Sans"],
            "mathtext.fontset": "stix",
            "pdf.fonttype": 42,
            "ps.fonttype": 42,
            "svg.fonttype": "none",
            "axes.unicode_minus": False,
        }
    )

    NAVY = "#163A5F"
    BLUE = "#1D4ED8"
    TEAL = "#0F766E"
    RED = "#D62728"
    AMBER = "#B45309"
    SLATE = "#475569"
    TEXT_DARK = "#111827"
    TEXT_MUTED = "#4B5563"

    fig = plt.figure(figsize=(FIG_WIDTH_IN, FIG_HEIGHT_IN), facecolor="white")
    ax = fig.add_axes([0.01, 0.02, 0.98, 0.96])
    ax.set_xlim(0.0, 10.0)
    ax.set_ylim(0.0, 4.5)
    ax.axis("off")

    # Panel labels matching Zong-style (a) and (b)
    ax.text(0.12, 4.26, "a", fontsize=10.5, fontweight="bold", fontfamily="Times New Roman", ha="left", va="bottom", color="black")
    ax.text(0.40, 4.26, "两阶段热氦强制复温工艺拆解", fontsize=8.8, fontweight="bold", ha="left", va="bottom", color=NAVY)

    ax.text(5.16, 4.26, "b", fontsize=10.5, fontweight="bold", fontfamily="Times New Roman", ha="left", va="bottom", color="black")
    ax.text(5.44, 4.26, "单相热氦吹扫开口控制体模型", fontsize=8.8, fontweight="bold", ha="left", va="bottom", color=NAVY)

    # Vertical subtle separator
    ax.plot([4.96, 4.96], [0.20, 4.22], color="#CBD5E1", lw=0.9, ls=":")

    # =========================================================================
    # Panel (a): Two-stage process timeline (Stage 1 -> Stage 2 -> Pinch end)
    # =========================================================================
    # Stage 0 / Prep pill
    add_box(ax, 0.14, 3.38, 4.66, 0.60, fc="#F8FAFC", ec="#94A3B8", lw=0.9, radius=0.06)
    ax.text(2.47, 3.76, "前置准备：磁体失超泄能 / 退磁与重力或压差主排液", ha="center", va="center",
            fontsize=7.3, fontweight="bold", color=SLATE)
    ax.text(2.47, 3.51, "残留液氦质量 $m_{\\mathrm{LHe}}$，冷质量初温 $T_c$（$1.9$–$4.5\\ \\mathrm{K}$）",
            ha="center", va="center", fontsize=6.9, color=TEXT_MUTED)

    # Arrow down
    ax.annotate("", xy=(2.47, 3.06), xytext=(2.47, 3.37),
                arrowprops=dict(arrowstyle="-|>,head_width=0.22,head_length=0.30", color=SLATE, lw=1.2))

    # Stage 1 box
    add_box(ax, 0.14, 2.04, 4.66, 1.00, fc="#ECFDF5", ec=TEAL, lw=1.2, radius=0.07)
    ax.text(0.26, 2.83, "阶段一：残余液氦定压汽化（$\\Upsilon = m_{\\mathrm{GHe},1}/m_{\\mathrm{LHe}}$）",
            ha="left", va="center", fontsize=7.5, fontweight="bold", color=TEAL)
    ax.text(0.26, 2.54, "• 吸热负荷：$\\lambda + \\Delta h_{\\mathrm{sub}}(T_c)$（常压 $T_s=4.2238\\ \\mathrm{K}$，$\\lambda=20.564\\ \\mathrm{kJ/kg}$）",
            ha="left", va="center", fontsize=6.55, color=TEXT_DARK)
    ax.text(0.26, 2.26, "• 热氦显热高达潜热约 $75$ 倍，理论耗氦占全过程 $<0.3\\%$",
            ha="left", va="center", fontsize=6.55, color=TEXT_DARK)

    # Arrow down
    ax.annotate("", xy=(2.47, 1.72), xytext=(2.47, 2.03),
                arrowprops=dict(arrowstyle="-|>,head_width=0.22,head_length=0.30", color=TEAL, lw=1.2))

    # Stage 2 box
    add_box(ax, 0.14, 0.22, 4.66, 1.48, fc="#EFF6FF", ec=BLUE, lw=1.2, radius=0.07)
    ax.text(0.26, 1.49, "阶段二：干态复合冷质量升温（$\\sigma = m_{\\mathrm{GHe},2}/m_e$）",
            ha="left", va="center", fontsize=7.5, fontweight="bold", color=BLUE)
    ax.text(0.26, 1.21, "• 温区跨度：$T_s \\to 300\\ \\mathrm{K}$，复合比热 $c_e(T_e)=\\sum w_k c_{e,k}(T_e)$",
            ha="left", va="center", fontsize=6.55, color=TEXT_DARK)
    ax.text(0.26, 0.93, "• 显热分布：$<50\\ \\mathrm{K}$ 仅 $1.1\\%$–$1.7\\%$，$50$–$300\\ \\mathrm{K}$ 占逾 $98\\%$（高温主导）",
            ha="left", va="center", fontsize=6.55, color=TEXT_DARK)
    ax.text(0.26, 0.65, "• 工程约束：结构温差 $\\Delta T_{\\max}$（如 LHC $\\leq 75\\ \\mathrm{K}$）与热端夹点 $T_{\\mathrm{in}}>300\\ \\mathrm{K}$",
            ha="left", va="center", fontsize=6.55, color=TEXT_DARK)
    ax.text(0.26, 0.37, "• 收尾策略：升温进气（$305$–$350\\ \\mathrm{K}$）、电加热或近室温受控破真空",
            ha="left", va="center", fontsize=6.55, color=AMBER)

    # =========================================================================
    # Panel (b): Open Control Volume Schematic
    # =========================================================================
    # Outer cryostat adiabatic dashed boundary
    add_box(ax, 5.20, 1.15, 4.64, 2.46, fc="#F8FAFC", ec=SLATE, lw=1.25, ls="--", radius=0.10, zorder=1)
    ax.text(7.80, 3.36, "绝热控制体边界（暂忽略寄生漏热 $\\dot{Q}_{\\mathrm{hl}}$，偏保守）",
            ha="center", va="center", fontsize=6.9, color=TEXT_MUTED, zorder=3)

    # Composite cold mass block inside cryostat
    add_box(ax, 5.54, 1.38, 3.96, 1.72, fc="white", ec=NAVY, lw=1.4, radius=0.07, zorder=2)

    strata = [
        (5.68, 2.60, 3.68, 0.38, "#DBEAFE", "超导绕组与高纯铜稳定体（NbTi/Cu、Nb$_3$Sn/Cu）"),
        (5.68, 2.16, 3.68, 0.38, "#DCFCE7", "奥氏体不锈钢氦容器与结构套环（SS 304/316）"),
        (5.68, 1.72, 3.68, 0.38, "#FEF3C7", "$\\alpha$-铁磁轭 / 钨屏蔽配重 / 玻纤环氧 G10 绝缘"),
    ]
    for sx, sy, sw, sh, fc, lbl in strata:
        ax.add_patch(mpatches.Rectangle((sx, sy), sw, sh, fc=fc, ec="#94A3B8", lw=0.55, zorder=3))
        ax.text(sx + sw / 2, sy + sh / 2, lbl, ha="center", va="center", fontsize=6.85, color=TEXT_DARK, zorder=4)

    ax.text(7.52, 1.54, "冷质量 $m_e$，瞬时温度 $T_e$，等效比热容 $c_e(T_e)$",
            ha="center", va="center", fontsize=7.0, fontweight="bold", color=NAVY, zorder=4)

    # Inlet warm helium arrow (routed cleanly at x = 5.76, clear of the dashed-box title)
    ax.plot([5.12, 5.76], [3.88, 3.88], color=RED, lw=2.0, zorder=5)
    ax.annotate("", xy=(5.76, 3.10), xytext=(5.76, 3.88),
                arrowprops=dict(arrowstyle="-|>,head_width=0.25,head_length=0.35", color=RED, lw=2.0), zorder=5)
    ax.text(5.90, 3.89, "温热氦气进口：微元质量 $\\mathrm{d}m_f$，进气温度 $T_{\\mathrm{in}}$，比焓 $h_G(T_{\\mathrm{in}})$",
            ha="left", va="center", fontsize=7.1, fontweight="bold", color=RED)

    # Outlet cold helium arrow (bottom right)
    ax.plot([9.04, 9.04], [1.40, 0.90], color=BLUE, lw=2.0, zorder=5)
    ax.annotate("", xy=(9.84, 0.90), xytext=(9.04, 0.90),
                arrowprops=dict(arrowstyle="-|>,head_width=0.25,head_length=0.35", color=BLUE, lw=2.0), zorder=5)
    ax.text(8.92, 0.90, "放热排出冷氦气：出口温度 $T_O$，比焓 $h_G(T_O)$",
            ha="right", va="center", fontsize=7.3, fontweight="bold", color=BLUE)

    # Bottom Second-Law constraint summary box
    add_box(ax, 5.26, 0.24, 4.52, 0.50, fc="#FEF3C7", ec=AMBER, lw=1.0, radius=0.06, zorder=2)
    ax.text(7.52, 0.57, "微元能量守恒与热力学第二定律温度序（式 2-1）",
            ha="center", va="center", fontsize=7.2, fontweight="bold", color=AMBER, zorder=3)
    ax.text(7.52, 0.35, "$m_e c_e(T_e)\\,\\mathrm{d}T_e = \\mathrm{d}m_f\\,[h_G(T_{\\mathrm{in}})-h_G(T_O)],\\qquad T_c \\leq T_e \\leq T_O < T_{\\mathrm{in}}$",
            ha="center", va="center", fontsize=7.4, color=TEXT_DARK, zorder=3)

    FIG_DIR.mkdir(parents=True, exist_ok=True)
    OUT_LATEX_DIR.mkdir(parents=True, exist_ok=True)

    fig.savefig(FIG_DIR / "fig1_1_warmup_schematic.png", dpi=600)
    fig.savefig(FIG_DIR / "fig1_1_warmup_schematic.pdf", format="pdf")
    fig.savefig(FIG_DIR / "fig1_1_warmup_schematic.svg", format="svg")
    fig.savefig(OUT_LATEX_DIR / "fig1_1_warmup_schematic.png", dpi=600)
    plt.close(fig)
    print("Saved fig1_1_warmup_schematic cleanly.")


if __name__ == "__main__":
    main()
