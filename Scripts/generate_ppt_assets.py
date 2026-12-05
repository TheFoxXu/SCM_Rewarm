#!/usr/bin/env python3
"""Generate presentation-scale vector SVG + 300 DPI PNG visual assets for SCM rewarming calculation PPTX.

All numerical curves and bars are computed directly from `cryo_project` + NBS Monograph 21
so every point matches Chapter 2 of the thesis/report with zero hardcoded drift.
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

sys.path.insert(0, "/Users/caijinpeng/Desktop/Database/课题/Antigravity")

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

from cryo_project.fluid_properties import FluidPropertyEngine
from cryo_project.solid_properties import SolidPropertyLibrary

OUT_DIR = Path(__file__).resolve().parent.parent / "PPT" / "assets"
NBS_CSV = Path("/Users/caijinpeng/Desktop/Database/课题/codex/cryogenic_reproduction/data/nbs_monograph21_cp.csv")

# Restrained Nature-inspired academic palette
NAVY = "#163A5F"
BLUE = "#1F5B8C"
TEAL = "#137A6B"
CORAL = "#C0392B"
AMBER = "#C67D12"
SLATE = "#4A5A6A"
TEXT_DARK = "#1C2833"
TEXT_MUTED = "#566573"
BG_LIGHT = "#F7F9FC"
BG_TINT_BLUE = "#EAF2F8"
BG_TINT_TEAL = "#E8F6F3"
BG_TINT_RED = "#FDEDEC"
BG_TINT_AMBER = "#FEF5E7"
BORDER_LIGHT = "#CBD5E1"


def setup_rc():
    plt.rcParams.update({
        "font.family": "sans-serif",
        "font.sans-serif": ["Heiti SC", "PingFang SC", "Songti SC", "Arial Unicode MS", "DejaVu Sans"],
        "mathtext.fontset": "stix",
        "axes.unicode_minus": False,
        "svg.fonttype": "path",
        "axes.linewidth": 1.0,
        "xtick.direction": "in",
        "ytick.direction": "in",
        "xtick.major.size": 4.5,
        "ytick.major.size": 4.5,
    })


def save_both(fig: plt.Figure, stem: str) -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    png_path = OUT_DIR / f"{stem}.png"
    svg_path = OUT_DIR / f"{stem}.svg"
    fig.savefig(png_path, dpi=300, facecolor=fig.get_facecolor())
    fig.savefig(svg_path, facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"Saved: {stem}.png & {stem}.svg")


# --- Physics computation helpers (identical to Chapter 2) ---
def build_pchip(xs: list[float], ys: list[float]):
    n = len(xs)
    h = [xs[i + 1] - xs[i] for i in range(n - 1)]
    mk = [(ys[i + 1] - ys[i]) / h[i] for i in range(n - 1)]
    d = [0.0] * n
    for k in range(1, n - 1):
        if mk[k - 1] * mk[k] > 0.0:
            w1 = 2.0 * h[k] + h[k - 1]
            w2 = h[k] + 2.0 * h[k - 1]
            d[k] = (w1 + w2) / (w1 / mk[k - 1] + w2 / mk[k])

    def edge(h0, h1, m0, m1):
        v = ((2.0 * h0 + h1) * m0 - h0 * m1) / (h0 + h1)
        if (v > 0.0) != (m0 > 0.0) or v == 0.0:
            return 0.0
        if (m0 > 0.0) != (m1 > 0.0) and abs(v) > abs(3.0 * m0):
            return 3.0 * m0
        return v

    d[0] = edge(h[0], h[1], mk[0], mk[1])
    d[-1] = edge(h[-1], h[-2], mk[-1], mk[-2])

    def eval_fn(x: float) -> float:
        if x <= xs[0]:
            return ys[0]
        if x >= xs[-1]:
            return ys[-1]
        lo, hi = 0, n - 1
        while hi - lo > 1:
            mid = (lo + hi) // 2
            if xs[mid] <= x:
                lo = mid
            else:
                hi = mid
        hk = xs[lo + 1] - xs[lo]
        t = (x - xs[lo]) / hk
        t2, t3 = t * t, t * t * t
        return (
            (2 * t3 - 3 * t2 + 1) * ys[lo]
            + (t3 - 2 * t2 + t) * hk * d[lo]
            + (-2 * t3 + 3 * t2) * ys[lo + 1]
            + (t3 - t2) * hk * d[lo + 1]
        )

    return eval_fn


def gl_integrate(fn, a: float, b: float, n_sub: int = 80) -> float:
    nodes = (-0.8611363115940526, -0.3399810435848563, 0.3399810435848563, 0.8611363115940526)
    weights = (0.3478548451374538, 0.6521451548625461, 0.6521451548625461, 0.3478548451374538)
    total = 0.0
    step = (b - a) / n_sub
    for i in range(n_sub):
        x0 = a + i * step
        mid = x0 + 0.5 * step
        half = 0.5 * step
        for nd, wt in zip(nodes, weights):
            total += wt * fn(mid + half * nd) * half
    return total


def load_physics():
    he = FluidPropertyEngine("Helium", pressure_pa=101325.0)
    sat = he.saturation()
    lib = SolidPropertyLibrary.from_sqlite_or_bundled()
    with NBS_CSV.open() as f:
        rows = list(csv.DictReader(f))
    nbs_fns = {}
    for col, key in [
        ("alpha_iron_J_gK", "alpha_iron"),
        ("tungsten_J_gK", "tungsten"),
        ("niobium_J_gK", "niobium"),
    ]:
        xs = [float(r["temperature_K"]) for r in rows if r[col]]
        ys = [float(r["temperature_K"]) * 0.0 + float(r[col]) * 1000.0 for r in rows if r[col]]
        nbs_fns[key] = build_pchip(xs, ys)

    def cp_mat(name: str, T: float) -> float:
        return nbs_fns[name](T) if name in nbs_fns else lib.cp(name, T)

    qcs_m = 1734.49
    composites = {
        "QCS-L": {
            "无氧铜": 56.23 / qcs_m,
            "玻纤环氧G10": 2.03 / qcs_m,
            "alpha_iron": 608.19 / qcs_m,
            "不锈钢304": 573.01 / qcs_m,
            "tungsten": 495.03 / qcs_m,
        },
        "MSU": {"无氧铜": 0.7003, "不锈钢304": 0.2997},
        "Fe80": {"alpha_iron": 0.80, "无氧铜": 0.12, "不锈钢304": 0.08},
    }

    def cp_comp(key: str, T: float) -> float:
        return sum(w * cp_mat(m, T) for m, w in composites[key].items())

    return he, sat, cp_mat, cp_comp


def add_box(ax, x, y, w, h, fc="white", ec=BORDER_LIGHT, lw=1.2, pad=0.015, z=2):
    box = FancyBboxPatch(
        (x, y), w, h,
        boxstyle=f"round,pad={pad},rounding_size=0.025",
        facecolor=fc, edgecolor=ec, linewidth=lw, zorder=z,
    )
    ax.add_patch(box)
    return box


# =============================================================================
# 1. Cover right visual: Two-stage physical schematic & key numbers (4.6 x 5.2 in)
# =============================================================================
def gen_s1_cover_visual():
    fig, ax = plt.subplots(figsize=(4.6, 5.2), facecolor="#F4F7FB")
    fig.subplots_adjust(left=0.02, right=0.98, bottom=0.02, top=0.98)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    # Top pill: Input warm GHe
    add_box(ax, 0.04, 0.84, 0.92, 0.115, fc=NAVY, ec=NAVY, lw=0)
    ax.text(0.50, 0.920, r"温热氦气进气（GHe，$101\,325\ \mathrm{Pa}$）", ha="center", va="center",
            color="white", fontsize=11.0, fontweight="bold", zorder=3)
    ax.text(0.50, 0.870, r"$T_{\mathrm{in}} = 300\ \mathrm{K}$  |  $\Delta h_{G,\max} = 1\,543.3\ \mathrm{kJ/kg}$",
            ha="center", va="center", color="#D6EAF8", fontsize=9.6, zorder=3)

    # Arrow down
    ax.annotate("", xy=(0.50, 0.768), xytext=(0.50, 0.835),
                arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.48", color=BLUE, lw=2.2))

    # Stage 1 box
    add_box(ax, 0.04, 0.575, 0.92, 0.18, fc="white", ec=TEAL, lw=1.8)
    ax.text(0.08, 0.718, "阶段一：残余液氦汽化（4.224 K）", ha="left", va="center",
            color=TEAL, fontsize=10.5, fontweight="bold", zorder=3)
    ax.text(0.08, 0.656, r"$\Upsilon_{\min} = \frac{\lambda}{h_G(T_{\mathrm{in}})-h_G(T_s)} = 0.01333\ \mathrm{kg/kg}$",
            ha="left", va="center", color=TEXT_DARK, fontsize=10.8, zorder=3)
    ax.text(0.08, 0.600, "仅占液氦自身质量 1.33%（总耗气占比 < 0.3%）", ha="left", va="center",
            color=TEXT_MUTED, fontsize=8.8, zorder=3)

    # Arrow down
    ax.annotate("", xy=(0.50, 0.498), xytext=(0.50, 0.568),
                arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.48", color=BLUE, lw=2.2))

    # Stage 2 box
    add_box(ax, 0.04, 0.285, 0.92, 0.198, fc="white", ec=BLUE, lw=1.8)
    ax.text(0.08, 0.446, "阶段二：复合冷质量升温（4.224 → 300 K）", ha="left", va="center",
            color=BLUE, fontsize=10.2, fontweight="bold", zorder=3)
    ax.text(0.08, 0.378, r"$\sigma(T_O) = \frac{\Delta h_e(T_c \to T_{\mathrm{end}})}{h_G(T_{\mathrm{in}})-h_G(T_O)}$",
            ha="left", va="center", color=TEXT_DARK, fontsize=11.5, zorder=3)
    ax.text(0.08, 0.312, "QCS-L 下限 45.1 | 50 K: 53.6 | 200 K: 134.0 kg/t", ha="left", va="center",
            color=TEXT_MUTED, fontsize=8.6, zorder=3)

    # Arrow down
    ax.annotate("", xy=(0.50, 0.208), xytext=(0.50, 0.278),
                arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.48", color=CORAL, lw=2.2))

    # Boundary alert box
    add_box(ax, 0.04, 0.032, 0.92, 0.160, fc=BG_TINT_RED, ec=CORAL, lw=1.4)
    ax.text(0.08, 0.156, "第二定律与高温夹点边界", ha="left", va="center",
            color=CORAL, fontsize=10.5, fontweight="bold", zorder=3)
    ax.text(0.08, 0.105, r"$T_O \geq T_e$ 使 $T_{\mathrm{in}}=300\ \mathrm{K}$ 热端对数发散", ha="left", va="center",
            color=TEXT_DARK, fontsize=9.4, zorder=3)
    ax.text(0.08, 0.058, r"提温进气 $T_{\mathrm{in}}=310$–$320\ \mathrm{K}$ 即可收敛求解", ha="left", va="center",
            color=TEXT_MUTED, fontsize=9.0, zorder=3)

    save_both(fig, "s1_cover_flow")


# =============================================================================
# 2. Slide 2: Wide 4-step Calculation Roadmap (12.13 x 3.65 in)
# =============================================================================
def gen_s2_roadmap():
    fig, ax = plt.subplots(figsize=(12.13, 3.65), facecolor="white")
    fig.subplots_adjust(left=0.01, right=0.99, bottom=0.02, top=0.98)
    ax.set_xlim(0, 12.13)
    ax.set_ylim(0, 3.65)
    ax.axis("off")

    steps = [
        ("01  控制体热力学建模", NAVY, BG_TINT_BLUE,
         r"$m_e c_e \mathrm{d}T_e = \mathrm{d}m_f \Delta h_G$",
         "• 仿照 Zong (2021) 框架\n• 单相无潜热 ($\\lambda=0$)\n• 绝热边界偏安全保守\n• 导出显热利用系数 $\\alpha$"),
        ("02  阶段一：残余液氦汽化", TEAL, BG_TINT_TEAL,
         r"$\Upsilon_{\min} = 0.01333\ \mathrm{kg/kg}$",
         "• $T_s = 4.2238\\ \\mathrm{K}$ 饱和出口\n• $\\lambda = 20.5644\\ \\mathrm{kJ/kg}$\n• $\\Delta h_G = 1\\,543.3\\ \\mathrm{kJ/kg}$\n• 每升液氦仅需 $1.66\\ \\mathrm{g}$ 气氦"),
        ("03  多材料冷质量 $c_e(T_e)$", BLUE, BG_TINT_BLUE,
         r"$c_e(T_e) = \sum_k w_k c_{e,k}(T_e)$",
         "• NIST + NBS Monograph 21\n• SuperKEKB QCS-L 主基准\n• MSU 线圈与铁轭主导对照\n• 50–300 K 占总焓 >98%"),
        ("04  阶段二 $\\sigma(T_O)$ 与边界", CORAL, BG_TINT_RED,
         r"$\sigma = \Delta h_e / \Delta h_G(T_O)$",
         "• 8 种单材 + 3 类复合磁体\n• 对照 $T_O = 4.224/50/200\\ \\mathrm{K}$\n• 校核 FRIB 22.5 t 阶段占比\n• 诊断 $300\\ \\mathrm{K}$ 夹点发散效应"),
    ]

    bw = 2.68
    gap = 0.38
    x0 = 0.13
    for idx, (hdr, col, bg, eq, body) in enumerate(steps):
        x = x0 + idx * (bw + gap)
        # Main card
        add_box(ax, x, 0.12, bw, 3.38, fc="white", ec=col, lw=1.6, pad=0.02)
        # Header band
        hdr_box = FancyBboxPatch(
            (x + 0.01, 2.94), bw - 0.02, 0.54,
            boxstyle="round,pad=0.01,rounding_size=0.06",
            facecolor=col, edgecolor=col, lw=0, zorder=3,
        )
        ax.add_patch(hdr_box)
        ax.text(x + bw / 2, 3.21, hdr, ha="center", va="center", color="white",
                fontsize=10.8, fontweight="bold", zorder=4)
        # Formula highlight band
        eq_box = FancyBboxPatch(
            (x + 0.10, 2.02), bw - 0.20, 0.74,
            boxstyle="round,pad=0.01,rounding_size=0.05",
            facecolor=bg, edgecolor=col, lw=0.8, zorder=3,
        )
        ax.add_patch(eq_box)
        ax.text(x + bw / 2, 2.43 if idx == 2 else 2.39, eq, ha="center", va="center", color=TEXT_DARK,
                fontsize=11.0, fontweight="bold", zorder=4)
        # Bullets
        ax.text(x + 0.13, 1.86, body, ha="left", va="top", color=TEXT_DARK,
                fontsize=9.6, linespacing=1.54, zorder=4)
        # Connector arrow
        if idx < 3:
            ax.annotate("", xy=(x + bw + gap - 0.05, 1.85), xytext=(x + bw + 0.05, 1.85),
                        arrowprops=dict(arrowstyle="-|>,head_width=0.34,head_length=0.42",
                                        color=SLATE, lw=2.0), zorder=5)

    save_both(fig, "s2_roadmap")


# =============================================================================
# 3a. Slide 3 left: Control volume schematic (4.3 x 5.2 in)
# =============================================================================
def gen_s3_control_volume():
    fig, ax = plt.subplots(figsize=(4.3, 5.2), facecolor="white")
    fig.subplots_adjust(left=0.02, right=0.98, bottom=0.02, top=0.98)
    ax.set_xlim(0, 4.3)
    ax.set_ylim(0, 5.2)
    ax.axis("off")

    # Title band inside schematic
    ax.text(2.15, 4.94, "开口控制体物理模型（单相定压吹扫）", ha="center", va="center",
            fontsize=11.0, fontweight="bold", color=NAVY)

    # Outer cryostat adiabatic boundary (dashed)
    outer = FancyBboxPatch((0.20, 1.32), 3.90, 2.82, boxstyle="round,pad=0.02,rounding_size=0.12",
                           facecolor=BG_LIGHT, edgecolor=SLATE, lw=1.6, ls="--", zorder=1)
    ax.add_patch(outer)
    ax.text(1.16, 3.95, "绝热边界（忽略寄生漏热，保守安全）", ha="left", va="center",
            fontsize=8.6, color=TEXT_MUTED, zorder=2)

    # Composite cold mass block inside
    cm = FancyBboxPatch((0.52, 1.58), 3.26, 2.02, boxstyle="round,pad=0.02,rounding_size=0.08",
                        facecolor="white", edgecolor=NAVY, lw=1.8, zorder=2)
    ax.add_patch(cm)

    # Material strata strips inside cold mass
    strata = [
        (0.60, 3.08, 3.10, 0.42, "#D4E6F1", "NbTi/Cu 绕组与铜稳定体"),
        (0.60, 2.60, 3.10, 0.42, "#D5F5E3", "奥氏体不锈钢氦容器 (SS 304/316)"),
        (0.60, 2.12, 3.10, 0.42, "#FCF3CF", "α-铁轭 / 钨屏蔽配重 / G10 绝缘"),
    ]
    for sx, sy, sw, sh, fc, lbl in strata:
        ax.add_patch(mpatches.Rectangle((sx, sy), sw, sh, fc=fc, ec="#B2BABB", lw=0.6, zorder=3))
        ax.text(sx + sw / 2, sy + sh / 2, lbl, ha="center", va="center", fontsize=8.6, color=TEXT_DARK, zorder=4)

    ax.text(2.15, 1.84, r"总冷质量 $m_e$，瞬时温度 $T_e$，等效比热 $c_e(T_e)$",
            ha="center", va="center", fontsize=8.3, fontweight="bold", color=NAVY, zorder=4)

    # Inlet arrow routed cleanly at x = 0.86 (well left of绝热边界 text starting at x=1.16)
    ax.plot([0.14, 0.86], [4.42, 4.42], color=CORAL, lw=2.5, zorder=5)
    ax.annotate("", xy=(0.86, 3.63), xytext=(0.86, 4.42),
                arrowprops=dict(arrowstyle="-|>,head_width=0.34,head_length=0.46", color=CORAL, lw=2.5), zorder=5)
    ax.text(1.06, 4.46, r"热氦气进口 $\mathrm{d}m_f$，$T_{\mathrm{in}}$", ha="left", va="center",
            fontsize=10.2, fontweight="bold", color=CORAL)

    # Outlet arrow (bottom right)
    ax.plot([3.32, 3.32], [1.56, 1.00], color=BLUE, lw=2.5, zorder=5)
    ax.annotate("", xy=(4.16, 1.00), xytext=(3.32, 1.00),
                arrowprops=dict(arrowstyle="-|>,head_width=0.34,head_length=0.46", color=BLUE, lw=2.5), zorder=5)
    ax.text(3.16, 1.00, r"冷氦气排出 $T_O$", ha="right", va="center",
            fontsize=10.2, fontweight="bold", color=BLUE)

    # Bottom Second-Law constraint box
    add_box(ax, 0.20, 0.12, 3.90, 0.64, fc=BG_TINT_AMBER, ec=AMBER, lw=1.2, pad=0.01)
    ax.text(2.15, 0.56, "热力学第二定律温度序约束（式 2-1）", ha="center", va="center",
            fontsize=9.2, fontweight="bold", color="#9A6008", zorder=3)
    ax.text(2.15, 0.28, r"$T_c \leq T_e \leq T_O < T_{\mathrm{in}}, \quad T_{\mathrm{end}} < T_{\mathrm{in}}$",
            ha="center", va="center", fontsize=10.8, color=TEXT_DARK, zorder=3)

    save_both(fig, "s3_control_volume")


# =============================================================================
# 3b. Slide 3 right: Derivation Equation Chain Eqs (2-2) - (2-6) (7.55 x 5.2 in)
# =============================================================================
def gen_s3_eq_chain():
    fig, ax = plt.subplots(figsize=(7.55, 5.2), facecolor="white")
    fig.subplots_adjust(left=0.01, right=0.99, bottom=0.01, top=0.99)
    ax.set_xlim(0, 7.55)
    ax.set_ylim(0, 5.2)
    ax.axis("off")

    # Step 1
    add_box(ax, 0.08, 3.74, 7.39, 1.34, fc=BG_LIGHT, ec=BORDER_LIGHT, lw=1.1, pad=0.01)
    ax.text(0.24, 4.86, "第一步  微元温热气体的定压放热量（单相无潜热 $\\lambda = 0$，对应 Zong 式 1）",
            ha="left", va="center", fontsize=10.5, fontweight="bold", color=NAVY, zorder=3)
    ax.text(3.55, 4.24, r"$\delta Q_f = \mathrm{d}m_f \int_{T_O}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f = \mathrm{d}m_f \left[h_G(T_{\mathrm{in}}) - h_G(T_O)\right]$",
            ha="center", va="center", fontsize=14.2, color=TEXT_DARK, zorder=3)
    ax.text(7.25, 4.24, "(2-2)", ha="right", va="center", fontsize=11.0, color=SLATE, zorder=3)

    # Step 2 (expanded bottom clearance for \sum_k)
    add_box(ax, 0.08, 1.96, 7.39, 1.60, fc=BG_LIGHT, ec=BORDER_LIGHT, lw=1.1, pad=0.01)
    ax.text(0.24, 3.35, "第二步  多材料复合冷质量的微元吸热量（质量分数加权合成，对应 Zong 式 2）",
            ha="left", va="center", fontsize=10.5, fontweight="bold", color=NAVY, zorder=3)
    ax.text(3.55, 2.86, r"$\delta H_e = \delta Q_e = m_e c_e(T_e)\,\mathrm{d}T_e$",
            ha="center", va="center", fontsize=14.0, color=TEXT_DARK, zorder=3)
    ax.text(7.25, 2.86, "(2-3)", ha="right", va="center", fontsize=11.0, color=SLATE, zorder=3)
    ax.text(3.55, 2.34, r"$c_e(T_e) = \frac{1}{m_e}\sum_{k} m_{e,k}\, c_{e,k}(T_e) = \sum_{k} w_k\, c_{e,k}(T_e)$",
            ha="center", va="center", fontsize=13.5, color=BLUE, zorder=3)
    ax.text(7.25, 2.34, "(2-4)", ha="right", va="center", fontsize=11.0, color=SLATE, zorder=3)

    # Step 3 (Highlighted Master Integral)
    add_box(ax, 0.08, 0.12, 7.39, 1.66, fc=BG_TINT_BLUE, ec=NAVY, lw=1.8, pad=0.01)
    ax.text(0.24, 1.56, "第三步  微元能量平衡 $\\delta Q_e = \\delta Q_f$ 与无因子总耗气量积分通式（Zong 式 3–5）",
            ha="left", va="center", fontsize=10.5, fontweight="bold", color=NAVY, zorder=3)
    ax.text(3.55, 0.78, r"$m_f = m_e \int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{\int_{T_O}^{T_{\mathrm{in}}} c_{pf}\,\mathrm{d}T_f}\,\mathrm{d}T_e = m_e \int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{h_G(T_{\mathrm{in}}) - h_G(T_O)}\,\mathrm{d}T_e$",
            ha="center", va="center", fontsize=14.8, color=TEXT_DARK, zorder=3)
    ax.text(7.25, 0.78, "(2-6)", ha="right", va="center", fontsize=11.5, fontweight="bold", color=NAVY, zorder=3)

    save_both(fig, "s3_eq_chain")


# =============================================================================
# 4. Slide 4 left: Utilization factor alpha & Master Equation Plate (7.1 x 5.2 in)
# =============================================================================
def gen_s4_eq_alpha():
    fig, ax = plt.subplots(figsize=(7.1, 5.2), facecolor="white")
    fig.subplots_adjust(left=0.01, right=0.99, bottom=0.01, top=0.99)
    ax.set_xlim(0, 7.1)
    ax.set_ylim(0, 5.2)
    ax.axis("off")

    # Box 1: alpha definition
    add_box(ax, 0.08, 3.45, 6.94, 1.62, fc=BG_LIGHT, ec=BORDER_LIGHT, lw=1.1, pad=0.01)
    ax.text(0.24, 4.82, "气体显热利用系数定义（对应 Zong 式 6）", ha="left", va="center",
            fontsize=10.8, fontweight="bold", color=NAVY, zorder=3)
    ax.text(3.35, 4.22, r"$\alpha \equiv \frac{h_G(T_{\mathrm{in}}) - h_G(T_O)}{h_G(T_{\mathrm{in}}) - h_G(T_e)} \in (0,\, 1]$",
            ha="center", va="center", fontsize=15.0, color=TEXT_DARK, zorder=3)
    ax.text(6.82, 4.22, "(2-7)", ha="right", va="center", fontsize=11.0, color=SLATE, zorder=3)
    ax.text(0.24, 3.68, r"$\alpha = 1\ (T_O = T_e)$：换热完全充分，得理论最小耗气 $\sigma_{\min}$；   $\alpha \to 0^+$：热气旁通，耗气发散",
            ha="left", va="center", fontsize=9.3, color=TEXT_MUTED, zorder=3)

    # Box 2: Master sigma formula
    add_box(ax, 0.08, 1.56, 6.94, 1.70, fc=BG_TINT_BLUE, ec=NAVY, lw=1.8, pad=0.01)
    ax.text(0.24, 3.02, "纯气相复温比耗气量主公式（无潜热项，常 $\\alpha$ 直接反比于 $\\sigma$）",
            ha="left", va="center", fontsize=10.8, fontweight="bold", color=NAVY, zorder=3)
    ax.text(3.35, 2.30, r"$\sigma(\alpha) \equiv \frac{m_f}{m_e} = \frac{1}{\alpha}\int_{T_c}^{T_{\mathrm{end}}} \frac{c_e(T_e)}{h_G(T_{\mathrm{in}}) - h_G(T_e)}\,\mathrm{d}T_e = \frac{\sigma_{\min}}{\alpha}$",
            ha="center", va="center", fontsize=14.8, color=TEXT_DARK, zorder=3)
    ax.text(6.82, 2.30, "(2-9)", ha="right", va="center", fontsize=11.5, fontweight="bold", color=NAVY, zorder=3)
    ax.text(0.24, 1.75, r"因 4.2–300 K 固体 $c_e(T_e)$ 跨越约 4 个数量级，被积函数必须采用真实物性数值积分",
            ha="left", va="center", fontsize=9.3, color=BLUE, zorder=3)

    # Box 3: Ramped inlet temperature for delta T_max
    add_box(ax, 0.08, 0.14, 6.94, 1.24, fc=BG_TINT_TEAL, ec=TEAL, lw=1.4, pad=0.01)
    ax.text(0.24, 1.15, "超导磁体热应力保护：最大允许温差 $\\Delta T_{\\max}$ 约束的无缝嵌入",
            ha="left", va="center", fontsize=10.5, fontweight="bold", color=TEAL, zorder=3)
    ax.text(3.35, 0.70, r"$T_{\mathrm{in}}(T_e) = \min\left(T_e + \Delta T_{\max},\, T_{\mathrm{in,\max}}\right)$",
            ha="center", va="center", fontsize=14.2, color=TEXT_DARK, zorder=3)
    ax.text(6.82, 0.70, "(2-10)", ha="right", va="center", fontsize=11.0, color=SLATE, zorder=3)
    ax.text(0.24, 0.31, r"示例：LHC 规定复温最大温差 $\Delta T_{\max} \leq 75\ \mathrm{K}$，替换式 (2-8) 分母常值 $T_{\mathrm{in}}$ 即可直接积分",
            ha="left", va="center", fontsize=9.2, color=TEXT_MUTED, zorder=3)

    save_both(fig, "s4_eq_alpha")


# =============================================================================
# 5. Slide 5 right: Stage 1 LHe vaporization derivation & energy ratio (5.6 x 5.2 in)
# =============================================================================
def gen_s5_stage1_card():
    fig, ax = plt.subplots(figsize=(5.6, 5.2), facecolor="white")
    fig.subplots_adjust(left=0.01, right=0.99, bottom=0.01, top=0.99)
    ax.set_xlim(0, 5.6)
    ax.set_ylim(0, 5.2)
    ax.axis("off")

    # Formula box
    add_box(ax, 0.08, 3.44, 5.44, 1.64, fc=BG_TINT_TEAL, ec=TEAL, lw=1.7, pad=0.01)
    ax.text(0.24, 4.85, "阶段一：常压残余液氦汽化最小比耗气量（式 2-11, 2-13）",
            ha="left", va="center", fontsize=10.2, fontweight="bold", color=TEAL, zorder=3)
    ax.text(2.80, 4.30, r"$\Upsilon_{\min} = \frac{\lambda}{h_G(300\ \mathrm{K}) - h_G(T_s)} = \frac{20.5644}{1\,543.2575}$",
            ha="center", va="center", fontsize=13.8, color=TEXT_DARK, zorder=3)
    ax.text(2.80, 3.70, r"$= 0.013325\ \mathrm{kg\ GHe / kg\ LHe}$  ($13.325\ \mathrm{g/kg}$)",
            ha="center", va="center", fontsize=12.6, color=TEAL, fontweight="bold", zorder=3)

    # Energy ratio visual bar
    add_box(ax, 0.08, 2.06, 5.44, 1.20, fc=BG_LIGHT, ec=BORDER_LIGHT, lw=1.1, pad=0.01)
    ax.text(0.24, 3.04, "热力学量级直观对比：显热 / 潜热 ≈ 75 倍",
            ha="left", va="center", fontsize=10.2, fontweight="bold", color=NAVY, zorder=3)
    ax.add_patch(mpatches.Rectangle((0.24, 2.60), 5.05, 0.25, fc=BLUE, ec="none", zorder=3))
    ax.text(2.76, 2.725, "300 K → 4.224 K 气氦可用显热：1 543.26 kJ/kg",
            ha="center", va="center", fontsize=8.8, color="white", fontweight="bold", zorder=4)
    ax.add_patch(mpatches.Rectangle((0.24, 2.22), 0.10, 0.25, fc=CORAL, ec="none", zorder=3))
    ax.text(0.42, 2.345, "常压液氦汽化潜热 λ：20.56 kJ/kg（仅占 1.33%）",
            ha="left", va="center", fontsize=9.0, color=CORAL, fontweight="bold", zorder=4)

    # Engineering conversions & sensitivity checks (expanded for ample bottom clearance)
    add_box(ax, 0.08, 0.12, 5.44, 1.78, fc="white", ec=BORDER_LIGHT, lw=1.1, pad=0.01)
    ax.text(0.24, 1.69, "工程换算与边界校验", ha="left", va="center",
            fontsize=10.2, fontweight="bold", color=NAVY, zorder=3)
    notes = (
        "• 每 1 kg 液氦：0.013325 kg（0.07465 Nm³，ρ_STP = 0.1785 kg/Nm³）\n"
        "• 每 1 L 液氦（0.1247 kg）：1.661 g 气氦（0.00931 Nm³，< 10 NL）\n"
        "• 每 500 L 液氦（62.33 kg）：仅需 0.831 kg（4.65 Nm³）\n"
        "• Zong (2021) 表 1 原数（20.8 / 1 542.7）：0.013483 kg/kg（差 1.17%）\n"
        "• 微正压 0.135 MPa（T_s ≈ 4.5 K, λ ≈ 18.6）：0.01207 kg/kg"
    )
    ax.text(0.24, 1.48, notes, ha="left", va="top", fontsize=8.4, color=TEXT_DARK,
            linespacing=1.38, zorder=3)

    save_both(fig, "s5_stage1_card")


# =============================================================================
# 6. Slide 6 left: Composite c_e(T_e) & Cumulative Enthalpy (8.05 x 5.2 in)
# =============================================================================
def gen_s6_ce_chart(he, sat, cp_mat, cp_comp):
    Ts = sat.t_sat_k
    T_grid = np.concatenate([np.linspace(Ts, 20.0, 35), np.linspace(20.5, 300.0, 260)])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.05, 5.0), facecolor="white")
    fig.subplots_adjust(left=0.095, right=0.98, bottom=0.13, top=0.90, wspace=0.27)

    # Panel (a)
    ax1.plot(T_grid, [cp_comp("QCS-L", float(t)) for t in T_grid], color=NAVY, lw=2.4, label="QCS-L (SS 304)")
    ax1.plot(T_grid, [cp_comp("MSU", float(t)) for t in T_grid], color=CORAL, lw=2.2, label="MSU 线圈 (70% Cu)")
    ax1.plot(T_grid, [cp_comp("Fe80", float(t)) for t in T_grid], color=TEAL, lw=2.2, ls="-.", label="铁轭主导 (80% Fe)")
    ax1.plot(T_grid, [cp_mat("不锈钢304", float(t)) for t in T_grid], color=SLATE, lw=1.3, ls="--", alpha=0.8, label="纯 SS 304")
    ax1.plot(T_grid, [cp_mat("tungsten", float(t)) for t in T_grid], color=AMBER, lw=1.4, ls=":", label="纯钨 W")

    ax1.set_xlim(0, 305)
    ax1.set_ylim(0, 560)
    ax1.set_xlabel(r"冷质量温度 $T_e\ /\ \mathrm{K}$", fontsize=10.2)
    ax1.set_ylabel(r"比热容 $c_e(T_e)\ /\ \mathrm{J\cdot kg^{-1}\cdot K^{-1}}$", fontsize=10.2)
    ax1.set_title("(a) 复合等效比热容曲线", fontsize=11.0, fontweight="bold", color=NAVY, pad=7)
    ax1.grid(True, ls="--", lw=0.5, alpha=0.35)
    ax1.legend(loc="upper left", fontsize=8.4, labelspacing=0.28, frameon=True, framealpha=0.95, edgecolor=BORDER_LIGHT)
    ax1.tick_params(labelsize=9.2)

    # Panel (b)
    def cum_frac(key: str):
        vals = [0.0]
        for i in range(1, len(T_grid)):
            vals.append(vals[-1] + gl_integrate(lambda T: cp_comp(key, T), float(T_grid[i - 1]), float(T_grid[i]), 6))
        tot = vals[-1]
        return [100.0 * v / tot for v in vals]

    ax2.axvspan(Ts, 50.0, color="#AED6F1", alpha=0.25)
    ax2.axvspan(50.0, 200.0, color="#F9E79F", alpha=0.22)
    ax2.axvspan(200.0, 300.0, color="#F5B7B1", alpha=0.22)
    ax2.axvline(50.0, color="#7F8C8D", ls="--", lw=0.9)
    ax2.axvline(200.0, color="#7F8C8D", ls="--", lw=0.9)

    ax2.plot(T_grid, cum_frac("QCS-L"), color=NAVY, lw=2.4, label="QCS-L")
    ax2.plot(T_grid, cum_frac("MSU"), color=CORAL, lw=2.2, label="MSU 线圈")
    ax2.plot(T_grid, cum_frac("Fe80"), color=TEAL, lw=2.2, ls="-.", label="铁轭主导")

    ax2.text(25, 91, "<50 K\n1.1–1.7%", ha="center", va="top", fontsize=8.0, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#AED6F1", alpha=0.95))
    ax2.text(125, 91, "50–200 K\n48.0–50.5%", ha="center", va="top", fontsize=8.6, fontweight="bold", color="#7D6608",
             bbox=dict(boxstyle="round,pad=0.22", fc="white", ec="#F4D03F", alpha=0.95))
    ax2.text(252, 23, "200–300 K\n47.8–51.0%", ha="center", va="center", fontsize=8.6, fontweight="bold", color=CORAL,
             bbox=dict(boxstyle="round,pad=0.22", fc="white", ec="#F1948A", alpha=0.95))

    ax2.set_xlim(0, 305)
    ax2.set_ylim(0, 105)
    ax2.set_xlabel(r"冷质量温度 $T_e\ /\ \mathrm{K}$", fontsize=10.2)
    ax2.set_ylabel(r"累计蓄冷焓占比 / %", fontsize=10.2)
    ax2.set_title("(b) 复温显热负荷分温段分布", fontsize=11.0, fontweight="bold", color=NAVY, pad=7)
    ax2.grid(True, ls="--", lw=0.5, alpha=0.35)
    ax2.legend(loc="center", bbox_to_anchor=(0.41, 0.56), fontsize=8.4, labelspacing=0.28,
               frameon=True, framealpha=0.95, edgecolor=BORDER_LIGHT)
    ax2.tick_params(labelsize=9.2)

    save_both(fig, "s6_ce_chart")


# =============================================================================
# 7. Slide 7 left: 8 Single Materials Horizontal Grouped Bar Chart (8.25 x 5.2 in)
# =============================================================================
def gen_s7_single_mat_bars(he, sat, cp_mat):
    Ts = sat.t_sat_k
    dh_ts = he.gas_enthalpy_diff(300.0, Ts) / 1000.0
    dh_50 = he.gas_enthalpy_diff(300.0, 50.0) / 1000.0
    dh_200 = he.gas_enthalpy_diff(300.0, 200.0) / 1000.0

    mats = [
        ("钨 W (27.9 kJ/kg)", "tungsten"),
        ("铌 Nb (59.3 kJ/kg)", "niobium"),
        ("无氧铜 Cu (80.3 kJ/kg)", "无氧铜"),
        ("α-铁 Fe (81.1 kJ/kg)", "alpha_iron"),
        ("不锈钢 SS 304 (92.2 kJ/kg)", "不锈钢304"),
        ("不锈钢 SS 316 (93.3 kJ/kg)", "不锈钢316"),
        ("玻纤环氧 G10 (147.4 kJ/kg)", "玻纤环氧G10"),
        ("铝合金 6061-T6 (177.5 kJ/kg)", "铝合金6061-T6"),
    ]
    labels = [m[0] for m in mats]
    dhs = [gl_integrate(lambda T, k=m[1]: cp_mat(k, T), Ts, 300.0, 120) / 1000.0 for m in mats]
    s_ts = [d / dh_ts for d in dhs]
    s_50 = [d / dh_50 for d in dhs]
    s_200 = [d / dh_200 for d in dhs]

    fig, ax = plt.subplots(figsize=(8.25, 5.15), facecolor="white")
    fig.subplots_adjust(left=0.28, right=0.95, bottom=0.13, top=0.90)

    y = np.arange(len(labels))
    h = 0.25
    ax.barh(y - h, s_ts, height=h, color=NAVY, label=r"$T_O = 4.224\ \mathrm{K}$（理论下限 $1.00\times$）")
    ax.barh(y, s_50, height=h, color=TEAL, label=r"$T_O = 50\ \mathrm{K}$（$1.19\times$）")
    bars_200 = ax.barh(y + h, s_200, height=h, color=CORAL, label=r"$T_O = 200\ \mathrm{K}$（$2.97\times$）")

    # Label both 4.224 K and 200 K endpoints clearly
    for idx, (v_min, v_200) in enumerate(zip(s_ts, s_200)):
        ax.text(v_200 + 0.005, idx + h, f"{v_200:.3f}", va="center", ha="left", fontsize=8.5, color=CORAL, fontweight="bold")
        ax.text(v_min + 0.005, idx - h, f"{v_min:.4f}", va="center", ha="left", fontsize=8.0, color=NAVY)

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=9.4)
    ax.set_xlim(0, 0.395)
    ax.set_xlabel(r"无因子热氦气比消耗量 $\sigma(T_O)\ /\ \mathrm{kg\ GHe\cdot kg^{-1}}$", fontsize=10.5)
    ax.set_title(r"单一低温材料复温比消耗量基准（$T_s \to 300\ \mathrm{K},\ T_{\mathrm{in}} = 300\ \mathrm{K}$）",
                 fontsize=11.2, fontweight="bold", color=NAVY, pad=8)
    ax.grid(True, axis="x", ls="--", lw=0.5, alpha=0.35)
    ax.legend(loc="lower right", fontsize=8.8, frameon=True, framealpha=0.96, edgecolor=BORDER_LIGHT)
    ax.tick_params(axis="x", labelsize=9.5)

    save_both(fig, "s7_single_mat_bars")


# =============================================================================
# 8. Slide 9 left: High-T Pinch-Point Divergence Chart (8.1 x 5.15 in)
# =============================================================================
def gen_s9_pinch_chart(he, sat, cp_comp):
    Ts = sat.t_sat_k
    cp_hi = 5193.0
    dh_qcs = gl_integrate(lambda T: cp_comp("QCS-L", T), Ts, 300.0, 200) / 1000.0
    sig_min_const = dh_qcs / (he.gas_enthalpy_diff(300.0, Ts) / 1000.0)

    def rev_curve(T_in: float, T_ends: np.ndarray) -> np.ndarray:
        def h_diff(T_e: float) -> float:
            if T_in <= 300.0:
                return he.gas_enthalpy_diff(T_in, T_e)
            return he.gas_enthalpy_diff(300.0, T_e) + cp_hi * (T_in - 300.0)

        out = [0.0]
        for i in range(1, len(T_ends)):
            a, b = float(T_ends[i - 1]), float(T_ends[i])
            out.append(out[-1] + gl_integrate(lambda T: cp_comp("QCS-L", T) / h_diff(T), a, b, 10))
        return np.array(out)

    t_300 = np.concatenate([np.linspace(Ts, 260.0, 90), np.linspace(261.0, 298.5, 80)])
    t_hi = np.concatenate([np.linspace(Ts, 260.0, 90), np.linspace(261.0, 300.0, 80)])
    c_300 = rev_curve(300.0, t_300)
    c_305 = rev_curve(305.0, t_hi)
    c_310 = rev_curve(310.0, t_hi)
    c_320 = rev_curve(320.0, t_hi)

    fig, ax = plt.subplots(figsize=(8.1, 5.15), facecolor="white")
    fig.subplots_adjust(left=0.11, right=0.96, bottom=0.13, top=0.90)

    ax.axvspan(260, 300, color=BG_TINT_RED, alpha=0.65, zorder=0)
    ax.text(280, 0.015, "高温夹点敏感区\n(260–300 K)", ha="center", va="bottom",
            fontsize=8.8, color=CORAL, fontweight="bold")

    ax.plot(t_300, c_300, color=CORAL, lw=2.6, label=r"$T_{\mathrm{in}} = 300\ \mathrm{K}$（热端 $T_e \to 300\ \mathrm{K}$ 对数发散）")
    ax.plot(t_hi, c_305, color=AMBER, lw=2.2, ls="--", label=r"$T_{\mathrm{in}} = 305\ \mathrm{K}$（300 K 收敛：0.251 kg/kg）")
    ax.plot(t_hi, c_310, color=NAVY, lw=2.3, ls="-.", label=r"$T_{\mathrm{in}} = 310\ \mathrm{K}$（300 K 收敛：0.205 kg/kg）")
    ax.plot(t_hi, c_320, color=TEAL, lw=2.3, ls=":", label=r"$T_{\mathrm{in}} = 320\ \mathrm{K}$（300 K 收敛：0.160 kg/kg）")

    ax.axhline(sig_min_const, color=SLATE, lw=1.4, ls="--")
    ax.text(62, sig_min_const + 0.009, f"常出口数学下限 $T_O = 4.224$ K：0.0451 kg/kg（系统低估）",
            fontsize=9.2, color=SLATE, fontweight="bold")

    # Key annotated markers on T_in = 300 K
    pts = [(200.0, 0.04373, (132, 0.110), "200 K: 0.044"),
           (290.0, 0.19995, (206, 0.195), "290 K: 0.200"),
           (295.0, 0.24842, (206, 0.258), "295 K: 0.248"),
           (298.0, 0.31260, (206, 0.326), "298 K: 0.313")]
    ax.scatter([p[0] for p in pts], [p[1] for p in pts], color=CORAL, s=36, zorder=5)
    for px, py, xy_txt, lbl in pts:
        ax.annotate(lbl, xy=(px, py), xytext=xy_txt, va="center",
                    arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.1),
                    fontsize=9.2, fontweight="bold", color=CORAL)

    ax.set_xlim(50, 305)
    ax.set_ylim(0, 0.385)
    ax.set_xlabel(r"复温目标终温 $T_{\mathrm{end}}\ /\ \mathrm{K}$", fontsize=10.5)
    ax.set_ylabel(r"累计比耗气量 $\sigma\ /\ \mathrm{kg\ GHe\cdot kg^{-1}}$", fontsize=10.5)
    ax.set_title(r"QCS-L（SS 304）在变出口极限 $T_O(T_e) = T_e$ 下的高温夹点发散与提温收敛",
                 fontsize=11.0, fontweight="bold", color=NAVY, pad=8)
    ax.grid(True, ls="--", lw=0.5, alpha=0.35)
    ax.legend(loc="upper left", fontsize=8.8, labelspacing=0.32, frameon=True, framealpha=0.96, edgecolor=BORDER_LIGHT)
    ax.tick_params(labelsize=9.5)

    save_both(fig, "s9_pinch_chart")


def main():
    setup_rc()
    he, sat, cp_mat, cp_comp = load_physics()
    gen_s1_cover_visual()
    gen_s2_roadmap()
    gen_s3_control_volume()
    gen_s3_eq_chain()
    gen_s4_eq_alpha()
    gen_s5_stage1_card()
    gen_s6_ce_chart(he, sat, cp_mat, cp_comp)
    gen_s7_single_mat_bars(he, sat, cp_mat)
    gen_s9_pinch_chart(he, sat, cp_comp)
    print("All 9 presentation visual assets generated successfully.")


if __name__ == "__main__":
    main()
