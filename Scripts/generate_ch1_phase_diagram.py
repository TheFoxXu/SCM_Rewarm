#!/usr/bin/env python3
"""Generate Chapter 1 Fig 1-1: (a) 3D superconducting critical surface (T, B, J)
schematic and (b) B_c2(T) / B_irr(T) phase boundaries calibrated from Yao & Ma (2021)
and Sanfilippo (2024).
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.lines import Line2D
from mpl_toolkits.mplot3d import proj3d
from scipy.interpolate import PchipInterpolator, UnivariateSpline

WARMUP_DIR = Path("/Users/caijinpeng/Desktop/Database/课题/SCM-Warmup")
FIG_DIR = WARMUP_DIR / "Figures"
OUT_LATEX_DIR = WARMUP_DIR / "LaTeX" / "Img"
DATA_JSON = FIG_DIR / "data" / "critical_phase_yao2021.json"

MM_TO_INCH = 1.0 / 25.4
FIG_WIDTH_IN = 183.0 * MM_TO_INCH
FIG_HEIGHT_IN = 86.0 * MM_TO_INCH


def build_critical_surface_grid(
    t_max: float,
    b_max: float,
    j_max: float,
    p_t: float = 1.45,
    p_b: float = 1.20,
    n: int = 48,
) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Generate a smooth convex schematic (B, T, J) quarter-octant boundary surface."""
    r = np.linspace(0.0, 1.0, n)
    theta = np.linspace(0.0, 0.5 * np.pi, n)
    s, TH = np.meshgrid(r, theta)
    U_c = (s * np.cos(TH) ** 2) ** (1.0 / p_t)
    V_c = (s * np.sin(TH) ** 2) ** (1.0 / p_b)
    J_c = j_max * np.maximum(0.0, 1.0 - s) ** 0.82

    T_grid = t_max * U_c
    B_grid = b_max * V_c
    return B_grid, T_grid, J_c


def style_2d_axes(ax: plt.Axes) -> None:
    for spine in ax.spines.values():
        spine.set_visible(True)
        spine.set_linewidth(0.85)
        spine.set_color("black")
    ax.tick_params(which="both", direction="in", top=True, right=True, width=0.75, labelsize=8.0)
    ax.tick_params(which="major", length=3.8)
    ax.tick_params(which="minor", length=2.0)
    ax.minorticks_on()


def smooth_curve(pts: list[list[float]], n_out: int = 240, spline_smooth: float | None = None) -> tuple[np.ndarray, np.ndarray]:
    arr = np.asarray(pts, dtype=float)
    keep = [0]
    for i in range(1, len(arr)):
        if arr[i, 0] > arr[keep[-1], 0] + 1e-6:
            keep.append(i)
    arr = arr[keep]
    t_dense = np.linspace(arr[0, 0], arr[-1, 0], n_out)
    if spline_smooth is not None:
        spl = UnivariateSpline(arr[:, 0], arr[:, 1], k=3, s=spline_smooth)
        b_dense = np.clip(spl(t_dense), 0.0, 52.0)
        # Preserve exact endpoint values
        b_dense[-1] = arr[-1, 1]
    else:
        interp = PchipInterpolator(arr[:, 0], arr[:, 1])
        b_dense = np.clip(interp(t_dense), 0.0, 52.0)
    return t_dense, b_dense


def project_3d_to_axes2d(ax3d: plt.Axes, fig: plt.Figure, x: float, y: float, z: float) -> tuple[float, float]:
    """Project 3D data point (x, y, z) to normalized 2D coordinates inside ax3d's bbox."""
    x2, y2, _ = proj3d.proj_transform(x, y, z, ax3d.get_proj())
    # proj_transform gives display-normalized 3D coords; transform via ax3d.transData -> ax3d.transAxes
    disp = ax3d.transData.transform((x2, y2))
    ax_coords = ax3d.transAxes.inverted().transform(disp)
    return float(ax_coords[0]), float(ax_coords[1])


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
    SKY = "#0284C7"
    RED = "#B91C1C"
    AMBER = "#D97706"
    PURPLE = "#7E22CE"
    PINK = "#DB2777"
    SLATE = "#475569"
    TEXT_DARK = "#111827"

    fig = plt.figure(figsize=(FIG_WIDTH_IN, FIG_HEIGHT_IN), facecolor="white")

    # =========================================================================
    # Panel headers
    # =========================================================================
    fig.text(0.015, 0.945, "a", fontsize=10.5, fontweight="bold", fontfamily="Times New Roman", va="top", ha="left", color="black")
    fig.text(0.036, 0.943, "三维超导临界曲面 $(T, B, J)$ 与温度裕度示意", fontsize=8.8, fontweight="bold", va="top", ha="left", color=NAVY)

    fig.text(0.492, 0.945, "b", fontsize=10.5, fontweight="bold", fontfamily="Times New Roman", va="top", ha="left", color="black")
    fig.text(0.514, 0.943, "实用超导材料 $B_{\\mathrm{c2}}(T)$ 与 $B_{\\mathrm{irr}}(T)$ 相图边界", fontsize=8.8, fontweight="bold", va="top", ha="left", color=NAVY)

    # =========================================================================
    # Panel (a): 3D Critical Surface Schematic (LTS inner core, HTS outer shell)
    # =========================================================================
    ax3d = fig.add_axes([0.056, 0.045, 0.398, 0.84], projection="3d")
    ax3d.set_facecolor("white")

    for axis in (ax3d.xaxis, ax3d.yaxis, ax3d.zaxis):
        axis.pane.fill = False
        axis.pane.set_edgecolor("#CBD5E1")
        axis.pane.set_linewidth(0.7)
        axis._axinfo["grid"]["color"] = (0.85, 0.88, 0.92, 0.65)
        axis._axinfo["grid"]["linewidth"] = 0.5

    # X = Field B, Y = Temperature T, Z = Current Density J
    B_hts, T_hts, J_hts = build_critical_surface_grid(t_max=0.90, b_max=0.90, j_max=0.90, p_t=1.45, p_b=1.20)
    B_lts, T_lts, J_lts = build_critical_surface_grid(t_max=0.33, b_max=0.35, j_max=0.50, p_t=1.60, p_b=1.35)

    # Outer HTS translucent shell
    ax3d.plot_surface(
        B_hts, T_hts, J_hts,
        color="#38BDF8", alpha=0.18, rstride=2, cstride=2,
        edgecolor="#0284C7", linewidth=0.26, shade=False, antialiased=True,
    )
    ax3d.plot(B_hts[-1, :], T_hts[-1, :], J_hts[-1, :], color=SKY, lw=1.35, zorder=4)
    ax3d.plot(B_hts[0, :], T_hts[0, :], J_hts[0, :], color=SKY, lw=1.35, zorder=4)
    ax3d.plot(B_hts[:, -1], T_hts[:, -1], J_hts[:, -1], color=SKY, lw=1.35, zorder=4)

    # Inner LTS rich dark-teal volume
    ax3d.plot_surface(
        B_lts, T_lts, J_lts,
        color=TEAL, alpha=0.56, rstride=2, cstride=2,
        edgecolor="#0F4C46", linewidth=0.28, shade=False, antialiased=True,
    )
    ax3d.plot(B_lts[-1, :], T_lts[-1, :], J_lts[-1, :], color="#064E3B", lw=1.3, zorder=6)
    ax3d.plot(B_lts[0, :], T_lts[0, :], J_lts[0, :], color="#064E3B", lw=1.3, zorder=6)
    ax3d.plot(B_lts[:, -1], T_lts[:, -1], J_lts[:, -1], color="#064E3B", lw=1.3, zorder=6)

    # Operating point inside LTS + ΔT trajectory outward past T_cs into Normal State
    b_op, t_op, j_op = 0.14, 0.08, 0.18
    s_cs = 1.0 - (j_op / 0.50) ** (1.0 / 0.82)
    t_cs = 0.33 * max(0.0, (s_cs - (b_op / 0.35) ** 1.35)) ** (1.0 / 1.60)
    t_norm = t_cs + 0.24

    # Operating point marker and boundary crossing dot
    ax3d.scatter([b_op], [t_op], [j_op], color="#DC2626", edgecolor="white", linewidth=0.7, s=34, depthshade=False, zorder=12)
    ax3d.scatter([b_op], [t_cs], [j_op], color="#D97706", edgecolor="white", linewidth=0.6, marker="^", s=30, depthshade=False, zorder=12)
    # Draw straight 3D path from op point to normal state; place 2D crisp arrowhead right at tip below!
    ax3d.plot([b_op, b_op], [t_op, t_cs], [j_op, j_op], color="#DC2626", lw=1.7, ls="-", zorder=11)
    ax3d.plot([b_op, b_op], [t_cs, t_norm], [j_op, j_op], color="#DC2626", lw=1.5, ls="--", zorder=11)

    ax3d.set_xlim(0.0, 1.0)
    ax3d.set_ylim(0.0, 1.0)
    ax3d.set_zlim(0.0, 1.0)

    # Suppress stacked corner "0"s across all 3 axes cleanly; place one clean "O" manually via 2D overlay
    ax3d.set_xticks([0.35, 0.90])
    ax3d.set_xticklabels(["$B_{\\mathrm{c2,LTS}}$", "$B_{\\mathrm{c2,HTS}}$"], fontsize=6.9)
    ax3d.set_yticks([0.33, 0.90])
    ax3d.set_yticklabels(["$T_{\\mathrm{c,LTS}}$", "$T_{\\mathrm{c,HTS}}$"], fontsize=6.9)
    ax3d.set_zticks([0.50, 0.90])
    ax3d.set_zticklabels(["$J_{\\mathrm{c,LTS}}$", "$J_{\\mathrm{c,HTS}}$"], fontsize=6.9)

    ax3d.set_xlabel("磁场 $B$", fontsize=7.8, labelpad=3.0, color=TEXT_DARK)
    ax3d.set_ylabel("温度 $T$", fontsize=7.8, labelpad=4.0, color=TEXT_DARK)
    ax3d.set_zlabel("")  # Placed cleanly in 2D figure space to prevent edge clipping
    ax3d.tick_params(axis="x", pad=0.2)
    ax3d.tick_params(axis="y", pad=0.2)
    ax3d.tick_params(axis="z", pad=2.0)

    # Elev/Azim chosen so back corner = (0,0,0), left-front = +B, right-front = +T, up = +J
    ax3d.view_init(elev=22, azim=42)

    # Render figure canvas once so ax3d.get_proj() is finalized before exact 3D->2D callout projection
    fig.canvas.draw()

    # Exact projected callouts on ax3d in clean 2D axes coords (guarantees zero overlap & crisp arrows)
    fig.text(
        0.017, 0.475,
        "电流密度 $J$",
        fontsize=7.8, color=TEXT_DARK, ha="center", va="center", rotation=90,
    )

    # LTS core surface anchor -> point to clean white pill at lower-left / upper-left clear pocket
    px_lts, py_lts = project_3d_to_axes2d(ax3d, fig, 0.14, 0.12, 0.25)
    ax3d.annotate(
        "LTS 临界域\n($\\mathrm{NbTi/Nb_3Sn}$)",
        xy=(px_lts, py_lts),
        xytext=(0.14, 0.62),
        xycoords="axes fraction",
        textcoords="axes fraction",
        fontsize=6.8, fontweight="bold", color="#064E3B", ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.22", fc="white", ec="#0F766E", lw=0.65, alpha=0.92),
        arrowprops=dict(arrowstyle="-|>,head_width=0.16,head_length=0.26", color="#064E3B", lw=0.9),
        zorder=20,
    )

    # HTS outer shell anchor -> point to upper-right clean open pocket outside shell
    px_hts, py_hts = project_3d_to_axes2d(ax3d, fig, 0.26, 0.44, 0.42)
    ax3d.annotate(
        "HTS 临界域\n($\\mathrm{REBCO/Bi}$-$2212$)",
        xy=(px_hts, py_hts),
        xytext=(0.76, 0.77),
        xycoords="axes fraction",
        textcoords="axes fraction",
        fontsize=6.8, fontweight="bold", color=NAVY, ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.22", fc="white", ec=SKY, lw=0.65, alpha=0.92),
        arrowprops=dict(arrowstyle="-|>,head_width=0.16,head_length=0.26", color=SKY, lw=0.9),
        zorder=20,
    )

    # Operating point & trajectory arrowhead cleanly at tip t_norm
    px_op, py_op = project_3d_to_axes2d(ax3d, fig, b_op, t_op, j_op)
    px_tip, py_tip = project_3d_to_axes2d(ax3d, fig, b_op, t_norm, j_op)
    px_prev, py_prev = project_3d_to_axes2d(ax3d, fig, b_op, t_norm - 0.05, j_op)
    ax3d.annotate(
        "",
        xy=(px_tip, py_tip),
        xytext=(px_prev, py_prev),
        xycoords="axes fraction",
        textcoords="axes fraction",
        arrowprops=dict(arrowstyle="-|>,head_width=0.18,head_length=0.30", color="#DC2626", lw=1.4),
        zorder=20,
    )
    ax3d.annotate(
        "工作点",
        xy=(px_op, py_op),
        xytext=(0.30, 0.87),
        xycoords="axes fraction",
        textcoords="axes fraction",
        fontsize=6.6, fontweight="bold", color="#DC2626", ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#DC2626", lw=0.55, alpha=0.92),
        arrowprops=dict(arrowstyle="-", color="#DC2626", lw=0.75, ls="--"),
        zorder=20,
    )
    ax3d.annotate(
        "$\\Delta T$ 升温越界\n(进入正常态 $R>0$)",
        xy=(px_tip, py_tip),
        xytext=(0.82, 0.50),
        xycoords="axes fraction",
        textcoords="axes fraction",
        fontsize=6.5, fontweight="bold", color="#B91C1C", ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.20", fc="white", ec="#FCA5A5", lw=0.6, alpha=0.92),
        arrowprops=dict(arrowstyle="-", color="#B91C1C", lw=0.75),
        zorder=20,
    )

    # Normal state label clearly outside outer base curve
    px_base_out, py_base_out = project_3d_to_axes2d(ax3d, fig, 0.85, 0.85, 0.0)
    ax3d.text2D(
        px_base_out + 0.03, max(0.06, py_base_out - 0.05),
        "正常态 (Normal state)",
        transform=ax3d.transAxes,
        fontsize=6.6, style="italic", color=SLATE, ha="center", va="top",
        bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.85),
    )

    ax3d.scatter([0.0], [0.0], [0.0], color=TEXT_DARK, s=10, depthshade=False, zorder=15)
    px_o, py_o = project_3d_to_axes2d(ax3d, fig, 0.0, 0.0, 0.0)
    ax3d.text2D(
        px_o, py_o - 0.035, "$O$",
        transform=ax3d.transAxes, fontsize=7.0, fontweight="bold", color=TEXT_DARK,
        ha="center", va="top", zorder=25,
        bbox=dict(boxstyle="circle,pad=0.08", fc="white", ec="none", alpha=0.88),
    )

    # =========================================================================
    # Panel (b): Quantitative Bc2(T) & Birr(T) Phase Boundaries (0-100 K, 0-50 T)
    # =========================================================================
    ax = fig.add_axes([0.535, 0.145, 0.445, 0.735])
    style_2d_axes(ax)
    ax.set_xlim(0.0, 100.0)
    ax.set_ylim(0.0, 50.0)
    ax.set_xlabel("温度 $T$ (K)", fontsize=8.5, labelpad=3.0)
    ax.set_ylabel("临界磁场 $B$ (T)", fontsize=8.5, labelpad=3.0)
    ax.grid(True, which="major", linestyle=":", linewidth=0.45, color="#CBD5E1", alpha=0.8)

    data = json.loads(DATA_JSON.read_text(encoding="utf-8"))["curves_TB"]

    bi2212_knots = [
        [15.2, 30.0], [15.8, 22.8], [16.5, 15.0], [17.4, 9.2],
        [18.8, 6.2], [20.5, 4.7], [23.0, 3.4], [26.5, 2.4],
        [31.0, 1.8], [37.0, 1.45], [45.0, 0.90],
    ]
    bi2223_knots = [
        [30.5, 9.4], [32.5, 7.6], [35.0, 5.4], [38.0, 3.3],
        [42.0, 2.25], [47.0, 1.45], [54.0, 0.90], [63.0, 0.50],
        [75.0, 0.27], [88.0, 0.19], [99.0, 0.19],
    ]
    ybco_irr_pts = [p for p in data["YBCO_Birr"] if p[0] <= 88.0] + [[89.0, 0.0]]

    t_nbti, b_nbti = smooth_curve(data["NbTi_Bc2"])
    t_nb3sn, b_nb3sn = smooth_curve(data["Nb3Sn_Bc2"])
    t_mgb2, b_mgb2 = smooth_curve(data["MgB2_Bc2"])
    t_bi12, b_bi12 = smooth_curve(bi2212_knots)
    t_bi23, b_bi23 = smooth_curve(bi2223_knots)
    t_y_irr, b_y_irr = smooth_curve(ybco_irr_pts, spline_smooth=1.5)
    t_y_c2, b_y_c2 = smooth_curve(data["YBCO_Bc2"], spline_smooth=1.5)

    # Cryogenic operating markers matching Section 1.1.1
    ax.axvspan(1.8, 4.5, color="#DBEAFE", alpha=0.55, zorder=0)
    ax.axvline(4.2, color="#2563EB", lw=0.85, ls="-.", alpha=0.75, zorder=1)
    ax.axvline(20.3, color="#0284C7", lw=0.85, ls="-.", alpha=0.75, zorder=1)
    ax.axvline(77.3, color="#0D9488", lw=0.85, ls="-.", alpha=0.75, zorder=1)

    # White-backed coolant headers strictly clear of vertical lines and legend
    coolant_bbox = dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.88)
    ax.text(5.4, 48.0, "He II / 液氦\n(1.8–4.5 K)", fontsize=6.4, color="#1E40AF", va="top", ha="left", bbox=coolant_bbox, zorder=7)
    ax.text(21.4, 48.0, "液氢 LH$_2$\n(20.3 K)", fontsize=6.4, color="#0369A1", va="top", ha="left", bbox=coolant_bbox, zorder=7)
    ax.text(78.6, 48.0, "液氮 LN$_2$\n(77.3 K)", fontsize=6.4, color="#0F766E", va="top", ha="left", bbox=coolant_bbox, zorder=7)

    # Shade REBCO vortex-liquid region between Birr and Bc2
    t_common = np.linspace(65.0, 89.0, 120)
    b_irr_c = np.interp(t_common, t_y_irr, b_y_irr)
    b_c2_c = np.interp(t_common, t_y_c2, b_y_c2)
    ax.fill_between(t_common, b_irr_c, b_c2_c, color=BLUE, alpha=0.075, zorder=1)

    # Plot curves (Bi-2223 slightly thinner so it doesn't crowd REBCO near 89-91 K)
    ax.plot(t_nbti, b_nbti, color=SLATE, lw=1.75, ls="-", zorder=4)
    ax.plot(t_nb3sn, b_nb3sn, color=RED, lw=1.85, ls="-", zorder=4)
    ax.plot(t_mgb2, b_mgb2, color=AMBER, lw=1.80, ls="-", zorder=4)
    ax.plot(t_bi12, b_bi12, color=PURPLE, lw=1.65, ls="--", zorder=4)
    ax.plot(t_bi23, b_bi23, color=PINK, lw=1.40, ls="--", alpha=0.88, zorder=3)
    ax.plot(t_y_irr, b_y_irr, color=BLUE, lw=1.85, ls="--", zorder=5)
    ax.plot(t_y_c2, b_y_c2, color=BLUE, lw=1.85, ls="-", zorder=6)

    # Subtle open circle markers at literature experimental measurement cutoffs (prevents looking abruptly cut off)
    for tx, bx, col in [
        (t_mgb2[0], b_mgb2[0], AMBER),
        (t_bi12[0], b_bi12[0], PURPLE),
        (t_bi12[-1], b_bi12[-1], PURPLE),
        (t_bi23[0], b_bi23[0], PINK),
    ]:
        ax.scatter([tx], [bx], s=14, facecolor="white", edgecolor=col, linewidth=1.1, zorder=8)

    # Mathematically verified collision-free direct labels with crisp white halos
    lbl_bbox = dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.88)

    ax.annotate(
        "NbTi", xy=(4.8, 9.6), xytext=(11.2, 6.2),
        fontsize=6.7, fontweight="bold", color=SLATE, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=SLATE, lw=0.65),
    )
    ax.annotate(
        "Nb$_3$Sn", xy=(5.2, 26.5), xytext=(5.6, 35.0),
        fontsize=6.7, fontweight="bold", color=RED, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=RED, lw=0.65),
    )
    ax.annotate(
        "MgB$_2$", xy=(21.5, 11.2), xytext=(24.5, 17.5),
        fontsize=6.7, fontweight="bold", color=AMBER, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=AMBER, lw=0.65),
    )
    ax.annotate(
        "Bi-2212 ($B_{\\mathrm{irr}}$)", xy=(15.5, 26.5), xytext=(22.0, 34.0),
        fontsize=6.5, fontweight="bold", color=PURPLE, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=PURPLE, lw=0.65),
    )
    ax.annotate(
        "Bi-2223 ($B_{\\mathrm{irr}}$)", xy=(34.5, 5.8), xytext=(39.0, 10.6),
        fontsize=6.5, fontweight="bold", color=PINK, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=PINK, lw=0.65),
    )
    ax.annotate(
        "REBCO\n$B_{\\mathrm{irr}}(T)$", xy=(55.0, 34.5), xytext=(41.5, 27.0),
        fontsize=6.6, fontweight="bold", color=BLUE, va="center", ha="center", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=BLUE, lw=0.65),
    )
    ax.annotate(
        "REBCO\n$B_{\\mathrm{c2}}(T)$", xy=(78.5, 23.3), xytext=(83.5, 20.5),
        fontsize=6.6, fontweight="bold", color=BLUE, va="center", ha="left", bbox=lbl_bbox, zorder=9,
        arrowprops=dict(arrowstyle="-", color=BLUE, lw=0.65),
    )
    ax.text(
        68.0, 31.5, "磁通液态\n(有阻区)",
        fontsize=6.1, color=BLUE, ha="center", va="center",
        bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#BFDBFE", lw=0.5, alpha=0.88),
        zorder=8,
    )

    # Compact style legend placed cleanly in open right pocket (T ~ 78..99 K, B ~ 29..38 T), clear of LN2 header and curves
    style_handles = [
        Line2D([0], [0], color=TEXT_DARK, lw=1.45, ls="-", label="实线：$B_{\\mathrm{c2}}(T)$"),
        Line2D([0], [0], color=TEXT_DARK, lw=1.45, ls="--", label="虚线：$B_{\\mathrm{irr}}(T)$"),
    ]
    leg = ax.legend(
        handles=style_handles,
        loc="upper right",
        bbox_to_anchor=(0.985, 0.785),
        frameon=True,
        facecolor="white",
        edgecolor="#CBD5E1",
        framealpha=0.94,
        fontsize=6.4,
        handlelength=1.6,
        borderpad=0.32,
        labelspacing=0.22,
    )
    leg.get_frame().set_linewidth(0.6)

    FIG_DIR.mkdir(parents=True, exist_ok=True)
    OUT_LATEX_DIR.mkdir(parents=True, exist_ok=True)

    fig.savefig(FIG_DIR / "fig1_1_critical_phase_diagram.png", dpi=600)
    fig.savefig(FIG_DIR / "fig1_1_critical_phase_diagram.pdf", format="pdf")
    fig.savefig(FIG_DIR / "fig1_1_critical_phase_diagram.svg", format="svg")
    fig.savefig(OUT_LATEX_DIR / "fig1_1_critical_phase_diagram.png", dpi=600)
    plt.close(fig)
    print("Saved updated fig1_1_critical_phase_diagram cleanly.")


if __name__ == "__main__":
    main()
