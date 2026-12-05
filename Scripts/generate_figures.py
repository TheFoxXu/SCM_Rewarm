#!/usr/bin/env python3
"""Verify all SCM rewarming calculations from cryo_project + NBS Monograph 21 and generate unified Zong-style figures."""

from __future__ import annotations

import csv
import sys
from pathlib import Path

PROJECT_ROOT = Path("/Users/caijinpeng/Desktop/Database/课题/Antigravity")
SKILL_SCRIPTS = Path("/Users/caijinpeng/.gemini/config/skills/nature-figure/scripts")
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(SKILL_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SKILL_SCRIPTS))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import transforms
import numpy as np

from audit_panel_alignment import require_matplotlib_panel_alignment
from cryo_project.fluid_properties import FluidPropertyEngine
from cryo_project.solid_properties import SolidPropertyLibrary

WARMUP_DIR = Path("/Users/caijinpeng/Desktop/Database/课题/SCM-Warmup")
OUT_DIR = WARMUP_DIR / "LaTeX" / "Img"
FIG_DIR = WARMUP_DIR / "Figures"
QA_DIR = FIG_DIR / "qa"
NBS_CSV = Path("/Users/caijinpeng/Desktop/Database/课题/codex/cryogenic_reproduction/data/nbs_monograph21_cp.csv")

MM_TO_INCH = 1.0 / 25.4
FIG_WIDTH_IN = 183.0 * MM_TO_INCH
FIG_HEIGHT_IN = 88.0 * MM_TO_INCH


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
        t2 = t * t
        t3 = t2 * t
        return (
            (2.0 * t3 - 3.0 * t2 + 1.0) * ys[lo]
            + (t3 - 2.0 * t2 + t) * hk * d[lo]
            + (-2.0 * t3 + 3.0 * t2) * ys[lo + 1]
            + (t3 - t2) * hk * d[lo + 1]
        )

    return eval_fn


def gl_integrate(fn, a: float, b: float, n_sub: int = 80) -> float:
    if b <= a:
        return 0.0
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


def make_two_panel_figure(*, bottom: float = 0.145, top: float = 0.915, wspace: float = 0.23):
    fig, (ax_a, ax_b) = plt.subplots(
        1,
        2,
        figsize=(FIG_WIDTH_IN, FIG_HEIGHT_IN),
        gridspec_kw={"left": 0.085, "right": 0.985, "bottom": bottom, "top": top, "wspace": wspace},
    )
    for ax, label in ((ax_a, "a"), (ax_b, "b")):
        ax.text(
            0.0,
            1.0,
            label,
            transform=ax.transAxes + transforms.ScaledTranslation(-26.0 / 72.0, 5.0 / 72.0, fig.dpi_scale_trans),
            fontsize=10.0,
            fontweight="bold",
            ha="left",
            va="bottom",
            color="black",
        )
    return fig, (ax_a, ax_b)


def style_axes(ax: plt.Axes) -> None:
    for spine in ax.spines.values():
        spine.set_visible(True)
        spine.set_linewidth(0.8)
        spine.set_color("black")
    ax.tick_params(which="both", direction="in", top=True, right=True, width=0.7)
    ax.tick_params(which="major", length=3.8)
    ax.tick_params(which="minor", length=2.0)


def main() -> None:
    he = FluidPropertyEngine("Helium", pressure_pa=101325.0)
    sat = he.saturation()
    Ts = sat.t_sat_k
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
        ys = [float(r[col]) * 1000.0 for r in rows if r[col]]
        nbs_fns[key] = build_pchip(xs, ys)

    def cp_mat(name: str, T: float) -> float:
        if name in nbs_fns:
            return nbs_fns[name](T)
        return lib.cp(name, T)

    def dh_mat(name: str, t0: float, t1: float) -> float:
        return gl_integrate(lambda T: cp_mat(name, T), t0, t1, n_sub=120)

    qcs_total_m = 1734.49
    composites = {
        "QCS-L (SS304)": {
            "无氧铜": 56.23 / qcs_total_m,
            "玻纤环氧G10": 2.03 / qcs_total_m,
            "alpha_iron": 608.19 / qcs_total_m,
            "不锈钢304": 573.01 / qcs_total_m,
            "tungsten": 495.03 / qcs_total_m,
        },
        "MSU 500 MeV 线圈": {
            "无氧铜": 0.7003,
            "不锈钢304": 0.2997,
        },
        "铁轭主导参考 (80% Fe)": {
            "alpha_iron": 0.80,
            "无氧铜": 0.12,
            "不锈钢304": 0.08,
        },
    }

    def cp_comp(comp_name: str, T: float) -> float:
        return sum(w * cp_mat(m, T) for m, w in composites[comp_name].items())

    dh_qcs = gl_integrate(lambda T: cp_comp("QCS-L (SS304)", T), Ts, 300.0, 200) / 1000.0
    dh_msu = gl_integrate(lambda T: cp_comp("MSU 500 MeV 线圈", T), Ts, 300.0, 200) / 1000.0
    dh_fe = gl_integrate(lambda T: cp_comp("铁轭主导参考 (80% Fe)", T), Ts, 300.0, 200) / 1000.0
    print(f"Verified dH(Ts->300K): QCS-L={dh_qcs:.4f}, MSU={dh_msu:.4f}, Fe-dom={dh_fe:.4f} kJ/kg")

    # Unified Zong (2021)-style serif typography matching plot_zong2021_style_figures.py
    plt.rcParams.update(
        {
            "font.family": "serif",
            "font.serif": ["Songti SC", "Times New Roman", "Arial", "DejaVu Sans"],
            "mathtext.fontset": "stix",
            "pdf.fonttype": 42,
            "ps.fonttype": 42,
            "svg.fonttype": "none",
            "axes.unicode_minus": False,
            "axes.linewidth": 0.8,
            "font.size": 8.0,
            "axes.labelsize": 8.2,
            "axes.titlesize": 8.5,
            "xtick.labelsize": 7.6,
            "ytick.labelsize": 7.6,
            "legend.fontsize": 7.1,
        }
    )

    C_BLUE = "#1D4ED8"
    C_RED = "#D62728"
    C_TEAL = "#0F766E"
    C_AMBER = "#B45309"
    C_GRAY = "#4B5563"
    GRID_GRAY = "#D8D8D8"

    # =========================================================================
    # Figure 2-1 (fig_2_1_ce_enthalpy): Composite c_e(T) and Cumulative Enthalpy
    # =========================================================================
    T_grid = np.concatenate([np.linspace(Ts, 20.0, 40), np.linspace(20.5, 300.0, 280)])

    fig, (ax1, ax2) = make_two_panel_figure()
    style_axes(ax1)
    style_axes(ax2)

    y_qcs = [cp_comp("QCS-L (SS304)", float(t)) for t in T_grid]
    y_msu = [cp_comp("MSU 500 MeV 线圈", float(t)) for t in T_grid]
    y_fe = [cp_comp("铁轭主导参考 (80% Fe)", float(t)) for t in T_grid]
    y_ss = [cp_mat("不锈钢304", float(t)) for t in T_grid]
    y_w = [cp_mat("tungsten", float(t)) for t in T_grid]

    ax1.plot(T_grid, y_qcs, color=C_BLUE, lw=1.6, label="SuperKEKB QCS-L (SS 304)")
    ax1.plot(T_grid, y_msu, color=C_RED, lw=1.5, ls="-", label="MSU 500 MeV 线圈 (70% Cu)")
    ax1.plot(T_grid, y_fe, color=C_TEAL, lw=1.5, ls="-.", label="铁轭主导参考 (80% Fe)")
    ax1.plot(T_grid, y_ss, color=C_GRAY, lw=1.0, ls="--", alpha=0.9, label="纯不锈钢 SS 304（对照）")
    ax1.plot(T_grid, y_w, color=C_AMBER, lw=1.1, ls=":", label="纯钨 W（对照）")

    ax1.set_xlim(0, 305)
    ax1.set_ylim(0, 560)
    ax1.set_xlabel("冷质量温度 $T_e$ (K)")
    ax1.set_ylabel(r"比热容 $c_e(T_e)\ /\ \mathrm{J\cdot kg^{-1}\cdot K^{-1}}$")
    ax1.grid(True, ls="-", lw=0.45, color=GRID_GRAY)
    leg1 = ax1.legend(
        loc="upper left",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        labelspacing=0.26,
        handlelength=1.8,
        borderpad=0.35,
    )
    leg1.get_frame().set_linewidth(0.6)

    def cum_frac(comp_name: str):
        vals = [0.0]
        for i in range(1, len(T_grid)):
            vals.append(
                vals[-1] + gl_integrate(lambda T: cp_comp(comp_name, T), float(T_grid[i - 1]), float(T_grid[i]), 6)
            )
        tot = vals[-1]
        return [100.0 * v / tot for v in vals]

    f_qcs = cum_frac("QCS-L (SS304)")
    f_msu = cum_frac("MSU 500 MeV 线圈")
    f_fe = cum_frac("铁轭主导参考 (80% Fe)")

    ax2.axvspan(Ts, 50.0, color="#DBEAFE", alpha=0.55)
    ax2.axvspan(50.0, 200.0, color="#FEF3C7", alpha=0.45)
    ax2.axvspan(200.0, 300.0, color="#FEE2E2", alpha=0.50)
    ax2.axvline(50.0, color="#6B7280", ls="--", lw=0.8)
    ax2.axvline(200.0, color="#6B7280", ls="--", lw=0.8)

    ax2.plot(T_grid, f_qcs, color=C_BLUE, lw=1.6, label="QCS-L (SS 304)")
    ax2.plot(T_grid, f_msu, color=C_RED, lw=1.5, label="MSU 500 MeV 线圈")
    ax2.plot(T_grid, f_fe, color=C_TEAL, lw=1.5, ls="-.", label="铁轭主导参考")

    ax2.text(
        25,
        93,
        "深冷区\n$<50$ K\n1.1–1.7%",
        ha="center",
        va="top",
        fontsize=5.5,
        bbox=dict(boxstyle="square,pad=0.14", fc="white", ec="#93C5FD", lw=0.6, alpha=0.96),
    )
    ax2.text(
        125,
        92,
        "中温区 50–200 K\n占 48.0%–50.5%",
        ha="center",
        va="top",
        fontsize=7.0,
        bbox=dict(boxstyle="square,pad=0.25", fc="white", ec="#F59E0B", lw=0.6, alpha=0.96),
    )
    ax2.text(
        252,
        24,
        "高温主导区\n200–300 K\n47.8%–51.0%",
        ha="center",
        va="center",
        fontsize=7.0,
        bbox=dict(boxstyle="square,pad=0.25", fc="white", ec="#F87171", lw=0.6, alpha=0.96),
    )

    ax2.set_xlim(0, 305)
    ax2.set_ylim(0, 104)
    ax2.set_xlabel("冷质量温度 $T_e$ (K)")
    ax2.set_ylabel(r"累计蓄冷焓占比 $\Delta h_e(T_s\!\to\!T_e)/\Delta h_{e,\mathrm{tot}}\ (\%)$")
    ax2.grid(True, ls="-", lw=0.45, color=GRID_GRAY)
    leg2 = ax2.legend(
        loc="center",
        bbox_to_anchor=(0.37, 0.56),
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        labelspacing=0.26,
        borderpad=0.35,
    )
    leg2.get_frame().set_linewidth(0.6)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    QA_DIR.mkdir(parents=True, exist_ok=True)

    require_matplotlib_panel_alignment(
        fig,
        panel_ids=["a", "b"],
        json_out=QA_DIR / "fig_2_1_ce_enthalpy.alignment.json",
        overlay_svg=QA_DIR / "fig_2_1_ce_enthalpy.alignment.svg",
        tolerance_pt=1.5,
        gutter_tolerance_pt=1.5,
        require_panel_labels=True,
        strict=True,
    )

    for dst in (OUT_DIR / "fig_2_1_ce_enthalpy.png", FIG_DIR / "fig_2_1_ce_enthalpy.png"):
        fig.savefig(dst, dpi=600)
    fig.savefig(FIG_DIR / "fig_2_1_ce_enthalpy.pdf", format="pdf")
    plt.close(fig)
    print("Saved unified fig_2_1_ce_enthalpy")

    # =========================================================================
    # Figure 2-6 (fig_2_2_sigma_pinch): Constant-TO comparison & Pinch divergence
    # =========================================================================
    fig, (ax1, ax2) = make_two_panel_figure(bottom=0.175, top=0.915, wspace=0.22)
    style_axes(ax1)
    style_axes(ax2)

    dh_g_ts = he.gas_enthalpy_diff(300.0, Ts) / 1000.0
    dh_g_50 = he.gas_enthalpy_diff(300.0, 50.0) / 1000.0
    dh_g_200 = he.gas_enthalpy_diff(300.0, 200.0) / 1000.0

    items = [
        ("W", dh_mat("tungsten", Ts, 300.0) / 1000.0),
        ("QCS-L", dh_qcs),
        ("Cu", dh_mat("无氧铜", Ts, 300.0) / 1000.0),
        ("80%Fe", dh_fe),
        ("MSU", dh_msu),
        ("SS304", dh_mat("不锈钢304", Ts, 300.0) / 1000.0),
        ("G10", dh_mat("玻纤环氧G10", Ts, 300.0) / 1000.0),
        ("Al6061", dh_mat("铝合金6061-T6", Ts, 300.0) / 1000.0),
    ]
    labels = [x[0] for x in items]
    s_ts = [x[1] / dh_g_ts for x in items]
    s_50 = [x[1] / dh_g_50 for x in items]
    s_200 = [x[1] / dh_g_200 for x in items]

    x = np.arange(len(labels))
    w = 0.26
    ax1.bar(x - w, s_ts, width=w, color=C_BLUE, edgecolor="black", linewidth=0.4, label="$T_O = 4.224\\ \\mathrm{K}$ (下限)")
    ax1.bar(x, s_50, width=w, color=C_TEAL, edgecolor="black", linewidth=0.4, label="$T_O = 50\\ \\mathrm{K}$ ($1.19\\times$)")
    b3 = ax1.bar(x + w, s_200, width=w, color=C_RED, edgecolor="black", linewidth=0.4, label="$T_O = 200\\ \\mathrm{K}$ ($2.97\\times$)")

    for rect in b3:
        h = rect.get_height()
        ax1.text(
            rect.get_x() + rect.get_width() / 2.0,
            h + 0.006,
            f"{h:.3f}",
            ha="center",
            va="bottom",
            fontsize=6.5,
            color="#7F1D1D",
        )

    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, fontsize=7.0)
    ax1.set_ylim(0, 0.39)
    ax1.set_xlabel("材料与代表性超导磁体对象")
    ax1.set_ylabel("热氦气比消耗量 $\\sigma(T_O)$ (kg GHe/kg)")
    ax1.grid(True, axis="y", ls="-", lw=0.45, color=GRID_GRAY)
    ax1.set_axisbelow(True)
    leg1b = ax1.legend(
        loc="upper left",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        borderpad=0.35,
        labelspacing=0.25,
    )
    leg1b.get_frame().set_linewidth(0.6)

    # Panel (b): Ideal reversible variable outlet T_O(T_e) = T_e pinch-point curves for QCS-L
    # Uses exact FluidPropertyEngine enthalpy up to 400 K (no constant-cp approximation)
    def rev_curve(T_in: float, T_ends: np.ndarray) -> np.ndarray:
        out = [0.0]
        for i in range(1, len(T_ends)):
            a, b = float(T_ends[i - 1]), float(T_ends[i])
            val = gl_integrate(
                lambda T: cp_comp("QCS-L (SS304)", T) / he.gas_enthalpy_diff(T_in, T),
                a,
                b,
                10,
            )
            out.append(out[-1] + val)
        return np.array(out)

    t_300 = np.concatenate([np.linspace(Ts, 260.0, 90), np.linspace(261.0, 298.5, 80)])
    t_hi = np.concatenate([np.linspace(Ts, 260.0, 90), np.linspace(261.0, 300.0, 80)])

    c_300 = rev_curve(300.0, t_300)
    c_305 = rev_curve(305.0, t_hi)
    c_310 = rev_curve(310.0, t_hi)
    c_320 = rev_curve(320.0, t_hi)

    # Exact verification points for Table 2-8 using fine composite quadrature
    def _pinch_exact(t_in: float, t_end: float) -> float:
        return gl_integrate(
            lambda T: cp_comp("QCS-L (SS304)", T) / he.gas_enthalpy_diff(t_in, T),
            Ts,
            t_end,
            240,
        )

    v_290 = _pinch_exact(300.0, 290.0)
    v_295 = _pinch_exact(300.0, 295.0)
    v_298 = _pinch_exact(300.0, 298.0)
    v_305 = _pinch_exact(305.0, 300.0)
    v_310 = _pinch_exact(310.0, 300.0)
    v_320 = _pinch_exact(320.0, 300.0)
    print(f"Verified pinch QCS-L (T_in=300 -> 290/295/298 K): {v_290:.5f} / {v_295:.5f} / {v_298:.5f}")
    print(f"Verified pinch QCS-L (T_in=305/310/320 -> 300K, full NIST GHe): {v_305:.5f} / {v_310:.5f} / {v_320:.5f}")

    ax2.plot(t_300, c_300, color=C_RED, lw=1.6, label="$T_{\\mathrm{in}}=300\\ \\mathrm{K}$（热端对数发散）")
    ax2.plot(t_hi, c_305, color=C_AMBER, lw=1.4, ls="--", label=f"$T_{{\\mathrm{{in}}}}=305\\ \\mathrm{{K}}$ ($\\sigma_{{300}}={c_305[-1]:.3f}$)")
    ax2.plot(t_hi, c_310, color=C_BLUE, lw=1.4, ls="-.", label=f"$T_{{\\mathrm{{in}}}}=310\\ \\mathrm{{K}}$ ($\\sigma_{{300}}={c_310[-1]:.3f}$)")
    ax2.plot(t_hi, c_320, color=C_TEAL, lw=1.5, ls=":", label=f"$T_{{\\mathrm{{in}}}}=320\\ \\mathrm{{K}}$ ($\\sigma_{{300}}={c_320[-1]:.3f}$)")

    sig_qcs_min = dh_qcs / dh_g_ts
    ax2.axhline(sig_qcs_min, color=C_GRAY, lw=1.0, ls="--")
    ax2.text(
        62,
        sig_qcs_min + 0.011,
        f"常出口数学下限 $T_O=4.224$ K: {sig_qcs_min:.4f}",
        fontsize=6.9,
        color=C_GRAY,
    )

    pts_300 = [(290.0, v_290), (295.0, v_295), (298.0, v_298)]
    ax2.scatter([p[0] for p in pts_300], [p[1] for p in pts_300], color=C_RED, s=16, zorder=5)
    ax2.annotate(
        f"290 K: {v_290:.3f}",
        xy=(290.0, v_290),
        xytext=(204, 0.190),
        arrowprops=dict(arrowstyle="->", color=C_RED, lw=0.75),
        fontsize=6.9,
        color=C_RED,
        va="center",
    )
    ax2.annotate(
        f"295 K: {v_295:.3f}",
        xy=(295.0, v_295),
        xytext=(204, 0.250),
        arrowprops=dict(arrowstyle="->", color=C_RED, lw=0.75),
        fontsize=6.9,
        color=C_RED,
        va="center",
    )
    ax2.annotate(
        f"298 K: {v_298:.3f}",
        xy=(298.0, v_298),
        xytext=(204, 0.318),
        arrowprops=dict(arrowstyle="->", color=C_RED, lw=0.75),
        fontsize=6.9,
        color=C_RED,
        va="center",
    )

    ax2.set_xlim(50, 305)
    ax2.set_ylim(0, 0.39)
    ax2.set_xlabel("复温目标终温 $T_{\\mathrm{end}}$ (K)")
    ax2.set_ylabel("累计比耗气量 $\\sigma$ (kg GHe/kg)")
    ax2.grid(True, ls="-", lw=0.45, color=GRID_GRAY)
    ax2.set_axisbelow(True)
    leg2b = ax2.legend(
        loc="upper left",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        labelspacing=0.26,
        borderpad=0.35,
    )
    leg2b.get_frame().set_linewidth(0.6)

    require_matplotlib_panel_alignment(
        fig,
        panel_ids=["a", "b"],
        json_out=QA_DIR / "fig_2_2_sigma_pinch.alignment.json",
        overlay_svg=QA_DIR / "fig_2_2_sigma_pinch.alignment.svg",
        tolerance_pt=1.5,
        gutter_tolerance_pt=1.5,
        require_panel_labels=True,
        strict=True,
    )

    for dst in (OUT_DIR / "fig_2_2_sigma_pinch.png", FIG_DIR / "fig_2_2_sigma_pinch.png"):
        fig.savefig(dst, dpi=600)
    fig.savefig(FIG_DIR / "fig_2_2_sigma_pinch.pdf", format="pdf")
    plt.close(fig)
    print("Saved unified fig_2_2_sigma_pinch")


if __name__ == "__main__":
    main()
