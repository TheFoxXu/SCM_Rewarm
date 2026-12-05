#!/usr/bin/env python3
"""Generate four double-column Zong (2021)-style figures for the SCM Warm-Helium Rewarming Project.

Figures produced in /Users/caijinpeng/Desktop/Database/课题/SCM-Warmup/Figures/:
  1. fig1_stage1_lhe_vaporization:
     - Panel a: Stage 1 specific GHe consumption Upsilon vs outlet gas temperature T_O (varying T_in)
     - Panel b: Stage 1 subcooled LHe Upsilon vs initial LHe temperature T_c (fixed T_O, T_in = 300 K)
  2. fig2_stage2_scm_vs_TO:
     - Panel a: Stage 2 specific GHe consumption sigma vs T_O for six technical materials (T_in = 300 K)
     - Panel b: Stage 2 sigma vs T_O for composite SCMs (QCS-L, MSU 500 MeV) and Al 6061-T6 (T_in = 300 vs 350 K)
  3. fig3_both_stages_vs_Tin:
     - Panel a: Stage 1 Upsilon vs warm-gas inlet temperature T_in at fixed T_O
     - Panel b: Stage 2 QCS-L sigma vs warm-gas inlet temperature T_in at fixed T_O
  4. fig4_stage2_vs_Tc_zong_dual:
     - Panel a: Stage 2 QCS-L sigma vs initial magnet temperature T_c at fixed T_O (Zong Fig. 13 dual)
     - Panel b: Stage 2 multi-material sigma vs T_c across three T_O bundles (Zong Fig. 14 dual)
"""

from __future__ import annotations

import csv
import math
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable, Sequence

# Ensure project property library and figure alignment QA helpers are importable.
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
from matplotlib.collections import LineCollection
from matplotlib.lines import Line2D
from matplotlib.ticker import FuncFormatter, LogLocator, MultipleLocator, NullFormatter
import numpy as np

from audit_panel_alignment import require_matplotlib_panel_alignment
from cryo_project.fluid_properties import FluidPropertyEngine
from cryo_project.solid_properties import SolidPropertyLibrary

# Paths
WARMUP_DIR = Path("/Users/caijinpeng/Desktop/Database/课题/SCM-Warmup")
FIG_DIR = WARMUP_DIR / "Figures"
DATA_DIR = FIG_DIR / "data"
QA_DIR = FIG_DIR / "qa"
TIFF_DIR = FIG_DIR / "tiff"
NBS_CSV = Path("/Users/caijinpeng/Desktop/Database/课题/codex/cryogenic_reproduction/data/nbs_monograph21_cp.csv")

# Publication physical dimensions: Nature double-column width 183 mm, height 88 mm
MM_TO_INCH = 1.0 / 25.4
FIG_WIDTH_IN = 183.0 * MM_TO_INCH
FIG_HEIGHT_IN = 88.0 * MM_TO_INCH

# Zong (2021) exact material palette & markers
ZONG_STYLES: dict[str, dict[str, str]] = {
    "Al 6061-T6": {"color": "#8B1A1A", "marker": "^"},
    "G10": {"color": "#C2185B", "marker": "*"},
    "SS 304": {"color": "#1D4ED8", "marker": "s"},
    "OFHC Cu": {"color": "#D62728", "marker": "o"},
    "SuperKEKB QCS-L": {"color": "#0F766E", "marker": "h"},
    "MSU 500 MeV": {"color": "#D62728", "marker": "o"},
    "Nb": {"color": "#1F2937", "marker": "v"},
    "W": {"color": "#7E22CE", "marker": "D"},
}

ZONG_BLUE = "#1D4ED8"
ZONG_RED = "#D62728"
GRID_GRAY = "#D8D8D8"


def configure_matplotlib() -> None:
    """Apply Zong (2021) typography and editable vector export settings."""
    plt.rcParams.update(
        {
            "font.family": "serif",
            # Songti SC first prevents pdf.fonttype=42 missing-glyph warnings on CJK labels;
            # Times New Roman & Arial remain listed for Latin fallback and preflight hygiene.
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
            "xtick.labelsize": 7.8,
            "ytick.labelsize": 7.8,
            "legend.fontsize": 7.4,
        }
    )


def build_pchip(xs: Sequence[float], ys: Sequence[float]) -> Callable[[float], float]:
    """Build a C1 monotone Fritsch-Carlson PCHIP interpolator matching Chapter 2 calculations."""
    x_arr = np.asarray(xs, dtype=float)
    assert np.all(np.diff(x_arr) > 0), "PCHIP grid must be strictly increasing"
    n = len(xs)
    h = [xs[i + 1] - xs[i] for i in range(n - 1)]
    mk = [(ys[i + 1] - ys[i]) / h[i] for i in range(n - 1)]
    d = [0.0] * n
    for k in range(1, n - 1):
        if mk[k - 1] * mk[k] > 0.0:
            w1 = 2.0 * h[k] + h[k - 1]
            w2 = h[k] + 2.0 * h[k - 1]
            d[k] = (w1 + w2) / (w1 / mk[k - 1] + w2 / mk[k])

    def _edge(h0: float, h1: float, m0: float, m1: float) -> float:
        v = ((2.0 * h0 + h1) * m0 - h0 * m1) / (h0 + h1)
        if (v > 0.0) != (m0 > 0.0) or v == 0.0:
            return 0.0
        if (m0 > 0.0) != (m1 > 0.0) and abs(v) > abs(3.0 * m0):
            return 3.0 * m0
        return v

    d[0] = _edge(h[0], h[1], mk[0], mk[1])
    d[-1] = _edge(h[-1], h[-2], mk[-1], mk[-2])

    def _eval(x: float) -> float:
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
            (2.0 * t3 - 3.0 * t2 + 1.0) * ys[lo]
            + (t3 - 2.0 * t2 + t) * hk * d[lo]
            + (-2.0 * t3 + 3.0 * t2) * ys[lo + 1]
            + (t3 - t2) * hk * d[lo + 1]
        )

    return _eval


def gl_integrate(fn: Callable[[float], float], a: float, b: float, n_sub: int = 80) -> float:
    """4-point composite Gauss-Legendre quadrature over [a, b]."""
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


@dataclass
class PhysicsEngine:
    """Container for validated helium and solid thermophysical calculations."""

    he: FluidPropertyEngine
    t_sat: float
    latent_heat: float
    dh_to_300: dict[str, Callable[[float], float]]
    dh_gas_table_t: np.ndarray
    dh_gas_table_val: np.ndarray

    def gas_dh(self, t_high: float, t_low: float) -> float:
        """Isobaric helium enthalpy difference h_G(t_high) - h_G(t_low) in J/kg."""
        assert np.all(np.diff(self.dh_gas_table_t) > 0)
        h_hi = float(np.interp(t_high, self.dh_gas_table_t, self.dh_gas_table_val))
        h_lo = float(np.interp(t_low, self.dh_gas_table_t, self.dh_gas_table_val))
        return h_hi - h_lo

    def solid_dh_to_300(self, material: str, t_c: float) -> float:
        """Solid enthalpy rise from T_c to 300.0 K in J/kg."""
        return float(self.dh_to_300[material](t_c))


def build_physics_engine() -> PhysicsEngine:
    """Load helium, NIST solid correlations, NBS Monograph 21 data, and precompute cumulative integrals."""
    he = FluidPropertyEngine("Helium", pressure_pa=101325.0)
    sat = he.saturation()
    t_sat = float(sat.t_sat_k)
    latent = float(sat.latent_heat_j_kg)

    lib = SolidPropertyLibrary.from_sqlite_or_bundled()
    with NBS_CSV.open("r", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    nbs_fns: dict[str, Callable[[float], float]] = {}
    for col, key in [
        ("alpha_iron_J_gK", "alpha_iron"),
        ("tungsten_J_gK", "tungsten"),
        ("niobium_J_gK", "niobium"),
    ]:
        xs = [float(r["temperature_K"]) for r in rows if r[col]]
        ys = [float(r[col]) * 1000.0 for r in rows if r[col]]
        nbs_fns[key] = build_pchip(xs, ys)

    def cp_raw(key: str, temp_k: float) -> float:
        return nbs_fns[key](temp_k) if key in nbs_fns else lib.cp(key, temp_k)

    qcs_mass = 1734.49
    material_recipes: dict[str, dict[str, float]] = {
        "Al 6061-T6": {"铝合金6061-T6": 1.0},
        "G10": {"玻纤环氧G10": 1.0},
        "SS 304": {"不锈钢304": 1.0},
        "OFHC Cu": {"无氧铜": 1.0},
        "Nb": {"niobium": 1.0},
        "W": {"tungsten": 1.0},
        "MSU 500 MeV": {"无氧铜": 0.7003, "不锈钢304": 0.2997},
        "SuperKEKB QCS-L": {
            "无氧铜": 56.23 / qcs_mass,
            "玻纤环氧G10": 2.03 / qcs_mass,
            "alpha_iron": 608.19 / qcs_mass,
            "不锈钢304": 573.01 / qcs_mass,
            "tungsten": 495.03 / qcs_mass,
        },
    }

    # Precompute cumulative solid enthalpy integrals from T to 300 K using dense quadrature
    t_nodes = np.concatenate([[t_sat], np.linspace(4.5, 300.0, 296)])
    assert np.all(np.diff(t_nodes) > 0)
    dh_to_300: dict[str, Callable[[float], float]] = {}
    for mat_name, recipe in material_recipes.items():
        seg_vals = [0.0] * len(t_nodes)
        for i in range(len(t_nodes) - 2, -1, -1):
            t0 = float(t_nodes[i])
            t1 = float(t_nodes[i + 1])

            def _cp_mix(t_val: float, rec: dict[str, float] = recipe) -> float:
                return sum(w * cp_raw(k, t_val) for k, w in rec.items())

            seg_vals[i] = seg_vals[i + 1] + gl_integrate(_cp_mix, t0, t1, n_sub=12)

        vals_arr = np.asarray(seg_vals, dtype=float)

        def _make_interp(grid: np.ndarray, vals: np.ndarray) -> Callable[[float], float]:
            def _query(t_c: float) -> float:
                assert np.all(np.diff(grid) > 0)
                return float(np.interp(t_c, grid, vals))

            return _query

        dh_to_300[mat_name] = _make_interp(t_nodes, vals_arr)

    # Fine helium gas enthalpy table relative to saturated vapor [t_sat, 405 K]
    t_gas_grid = np.concatenate([[t_sat], np.linspace(4.3, 405.0, 800)])
    assert np.all(np.diff(t_gas_grid) > 0)
    h_gas_vals = np.array([he.delta_h_gas(float(t)) for t in t_gas_grid], dtype=float)

    return PhysicsEngine(
        he=he,
        t_sat=t_sat,
        latent_heat=latent,
        dh_to_300=dh_to_300,
        dh_gas_table_t=t_gas_grid,
        dh_gas_table_val=h_gas_vals,
    )


def format_log_tick(val: float, _pos: int | None = None) -> str:
    """Format major log-axis ticks as clean Zong-style decimals (0.001, 0.01, 0.1, 1, 10)."""
    if val <= 0.0:
        return ""
    exp = math.log10(val)
    if abs(exp - round(exp)) > 1e-6:
        return ""
    n = int(round(exp))
    if n >= 0:
        return str(int(round(10**n)))
    if n >= -3:
        return f"{val:.{-n}f}"
    return f"1E{n}"


def apply_zong_axes_style(
    ax: plt.Axes,
    *,
    xlim: tuple[float, float],
    ylim: tuple[float, float],
    x_major: float,
    x_minor: float,
    xlabel: str,
    ylabel: str,
    x_ticks: Sequence[float] | None = None,
) -> tuple[list[float], list[float], list[float]]:
    """Configure closed 4-sided box, inward major/minor ticks, and plain log-y ticks."""
    for spine in ax.spines.values():
        spine.set_visible(True)
        spine.set_linewidth(0.8)
        spine.set_color("black")

    ax.set_xlim(*xlim)
    ax.set_yscale("log")
    ax.set_ylim(*ylim)
    ax.set_axisbelow(True)

    if x_ticks is not None:
        ax.set_xticks(list(x_ticks))
        x_maj_vals = [float(v) for v in x_ticks if xlim[0] - 1e-9 <= v <= xlim[1] + 1e-9]
    else:
        ax.xaxis.set_major_locator(MultipleLocator(x_major))
        x_maj_vals = [
            float(v)
            for v in ax.xaxis.get_majorticklocs()
            if xlim[0] - 1e-9 <= v <= xlim[1] + 1e-9
        ]
    ax.xaxis.set_minor_locator(MultipleLocator(x_minor))

    ax.yaxis.set_major_locator(LogLocator(base=10.0, numticks=12))
    ax.yaxis.set_minor_locator(LogLocator(base=10.0, subs=np.arange(2, 10) * 0.1, numticks=12))
    ax.yaxis.set_major_formatter(FuncFormatter(format_log_tick))
    ax.yaxis.set_minor_formatter(NullFormatter())

    ax.tick_params(
        axis="both",
        which="major",
        direction="in",
        top=True,
        right=True,
        bottom=True,
        left=True,
        length=4.0,
        width=0.75,
        pad=3.5,
        labelsize=7.8,
        colors="black",
    )
    ax.tick_params(
        axis="both",
        which="minor",
        direction="in",
        top=True,
        right=True,
        bottom=True,
        left=True,
        length=2.2,
        width=0.55,
        colors="black",
    )

    ax.set_xlabel(xlabel, fontsize=8.2, labelpad=4.0)
    ax.set_ylabel(ylabel, fontsize=8.2, labelpad=3.5)

    # Extract y grid locations within limits
    y_min, y_max = ylim
    e_min = int(math.floor(math.log10(y_min)))
    e_max = int(math.ceil(math.log10(y_max)))
    y_maj_vals: list[float] = []
    y_min_vals: list[float] = []
    for e in range(e_min, e_max + 1):
        base = 10.0**e
        if y_min < base < y_max:
            y_maj_vals.append(base)
        for m in range(2, 10):
            v = m * base
            if y_min < v < y_max:
                y_min_vals.append(v)

    return x_maj_vals, y_maj_vals, y_min_vals


def _spaced_marker_indices(
    ax: plt.Axes, xs: np.ndarray, ys: np.ndarray, n_markers: int = 13
) -> np.ndarray:
    """Pick marker indices roughly uniformly spaced in axes visual arc-length."""
    if len(xs) <= n_markers:
        return np.arange(len(xs))
    x0, x1 = ax.get_xlim()
    y0, y1 = ax.get_ylim()
    lx = (xs - x0) / max(x1 - x0, 1e-12)
    ly = (np.log10(np.maximum(ys, 1e-12)) - math.log10(y0)) / max(
        math.log10(y1) - math.log10(y0), 1e-12
    )
    ds = np.hypot(np.diff(lx), np.diff(ly))
    s = np.concatenate([[0.0], np.cumsum(ds)])
    if s[-1] <= 0.0:
        return np.linspace(0, len(xs) - 1, n_markers, dtype=int)
    targets = np.linspace(0.0, s[-1], n_markers)
    idx = np.unique(np.searchsorted(s, targets).clip(0, len(xs) - 1))
    return idx


def plot_zong_curve(
    ax: plt.Axes,
    xs: Sequence[float],
    ys: Sequence[float],
    *,
    color: str,
    marker: str,
    variant: str = "filled",
    n_markers: int = 12,
    lw: float = 1.0,
    ms: float = 4.0,
    label: str | None = None,
    zorder: float = 3.0,
) -> Line2D:
    """Plot a thin solid curve with Zong (2021) marker fill variant (filled/open/crossed/dot)."""
    x_arr = np.asarray(xs, dtype=float)
    y_arr = np.asarray(ys, dtype=float)
    idx = _spaced_marker_indices(ax, x_arr, y_arr, n_markers=n_markers)

    if variant == "filled":
        (line,) = ax.plot(
            x_arr,
            y_arr,
            color=color,
            linestyle="-",
            linewidth=lw,
            marker=marker,
            markersize=ms,
            markerfacecolor=color,
            markeredgecolor=color,
            markeredgewidth=0.65,
            markevery=idx,
            label=label,
            zorder=zorder,
        )
        return line

    if variant == "open":
        (line,) = ax.plot(
            x_arr,
            y_arr,
            color=color,
            linestyle="-",
            linewidth=lw,
            marker=marker,
            markersize=ms,
            markerfacecolor="white",
            markeredgecolor=color,
            markeredgewidth=0.75,
            markevery=idx,
            label=label,
            zorder=zorder,
        )
        return line

    if variant in {"crossed", "dot"}:
        (line,) = ax.plot(
            x_arr,
            y_arr,
            color=color,
            linestyle="-",
            linewidth=lw,
            marker=marker,
            markersize=ms,
            markerfacecolor="white",
            markeredgecolor=color,
            markeredgewidth=0.75,
            markevery=idx,
            label=label,
            zorder=zorder,
        )
        sub_marker = "+" if variant == "crossed" else "."
        sub_ms = ms * (0.68 if variant == "crossed" else 0.42)
        ax.plot(
            x_arr[idx],
            y_arr[idx],
            color=color,
            linestyle="none",
            marker=sub_marker,
            markersize=sub_ms,
            markeredgewidth=0.6,
            zorder=zorder + 0.05,
        )
        return line

    raise ValueError(f"Unknown marker variant: {variant}")


def _ray_box_exit(cx: float, cy: float, tx: float, ty: float, box: tuple[float, float, float, float]) -> tuple[float, float]:
    """Return intersection of ray (cx, cy)->(tx, ty) with padded display bbox (x0, y0, x1, y1)."""
    x0, y0, x1, y1 = box
    dx = tx - cx
    dy = ty - cy
    if abs(dx) < 1e-9 and abs(dy) < 1e-9:
        return cx, cy
    t_vals: list[float] = []
    if abs(dx) > 1e-9:
        for bx in (x0, x1):
            t = (bx - cx) / dx
            if t > 0.0:
                yy = cy + t * dy
                if y0 - 1e-6 <= yy <= y1 + 1e-6:
                    t_vals.append(t)
    if abs(dy) > 1e-9:
        for by in (y0, y1):
            t = (by - cy) / dy
            if t > 0.0:
                xx = cx + t * dx
                if x0 - 1e-6 <= xx <= x1 + 1e-6:
                    t_vals.append(t)
    if not t_vals:
        return cx, cy
    t_hit = min(t_vals)
    # If target itself lies inside the padded box, clamp to boundary
    return cx + t_hit * dx, cy + t_hit * dy


@dataclass
class PendingLeader:
    text_artist: matplotlib.text.Text
    targets_data: list[tuple[float, float]]
    anchor: str = "auto"


def add_zong_leader(
    ax: plt.Axes,
    pending_list: list[PendingLeader],
    text: str,
    targets_data: tuple[float, float] | list[tuple[float, float]],
    xy_text_axes: tuple[float, float],
    *,
    ha: str = "left",
    va: str = "center",
    fontsize: float = 7.5,
    anchor: str = "auto",
) -> matplotlib.text.Text:
    """Place a blue direct label in axes fraction coordinates and register straight leader targets."""
    txt = ax.text(
        xy_text_axes[0],
        xy_text_axes[1],
        text,
        transform=ax.transAxes,
        color=ZONG_BLUE,
        fontsize=fontsize,
        ha=ha,
        va=va,
        zorder=6.0,
    )
    tgt_list = [targets_data] if isinstance(targets_data, tuple) else list(targets_data)
    pending_list.append(PendingLeader(text_artist=txt, targets_data=tgt_list, anchor=anchor))
    return txt


def finalize_leaders_and_grid(
    fig: plt.Figure,
    ax: plt.Axes,
    pending_leaders: list[PendingLeader],
    x_maj: list[float],
    y_maj: list[float],
    y_min: list[float],
    extra_exclude_artists: Sequence[matplotlib.artist.Artist] = (),
) -> None:
    """Resolve leader start points outside padded text bboxes and draw clipped background gridlines."""
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    px_per_pt = fig.dpi / 72.0
    inv_axes = ax.transAxes.inverted()

    # 1. Draw straight blue leader lines starting strictly outside text bboxes
    leader_pad_px = 2.8 * px_per_pt
    for item in pending_leaders:
        bb = item.text_artist.get_window_extent(renderer=renderer)
        cx = 0.5 * (bb.x0 + bb.x1)
        cy = 0.5 * (bb.y0 + bb.y1)
        pad_box = (
            bb.x0 - leader_pad_px,
            bb.y0 - leader_pad_px,
            bb.x1 + leader_pad_px,
            bb.y1 + leader_pad_px,
        )
        segments_axes = []
        for x_t, y_t in item.targets_data:
            tx_disp, ty_disp = ax.transData.transform((x_t, y_t))
            if item.anchor == "left_edge":
                sx_disp, sy_disp = pad_box[0], cy
            else:
                sx_disp, sy_disp = _ray_box_exit(cx, cy, tx_disp, ty_disp, pad_box)
            p0 = inv_axes.transform((sx_disp, sy_disp))
            p1 = inv_axes.transform((tx_disp, ty_disp))
            segments_axes.append([p0, p1])
        lc = LineCollection(
            segments_axes,
            colors=ZONG_BLUE,
            linewidths=0.72,
            transform=ax.transAxes,
            zorder=4.5,
            clip_on=True,
        )
        ax.add_collection(lc)

    # 2. Compute padded exclusion boxes for gridlines (legend boxes + direct labels)
    grid_pad_px = 2.5 * px_per_pt
    excl_boxes_axes: list[tuple[float, float, float, float]] = []
    artists_to_avoid: list[matplotlib.artist.Artist] = [p.text_artist for p in pending_leaders]
    artists_to_avoid.extend(extra_exclude_artists)
    for art in artists_to_avoid:
        if isinstance(art, matplotlib.legend.Legend):
            bb = art.get_frame().get_window_extent(renderer=renderer)
        else:
            bb = art.get_window_extent(renderer=renderer)
        p0 = inv_axes.transform((bb.x0 - grid_pad_px, bb.y0 - grid_pad_px))
        p1 = inv_axes.transform((bb.x1 + grid_pad_px, bb.y1 + grid_pad_px))
        excl_boxes_axes.append(
            (max(0.0, p0[0]), max(0.0, p0[1]), min(1.0, p1[0]), min(1.0, p1[1]))
        )

    def _subtract_intervals(
        a0: float, a1: float, blocks: list[tuple[float, float]]
    ) -> list[tuple[float, float]]:
        intervals = [(a0, a1)]
        for b0, b1 in blocks:
            nxt: list[tuple[float, float]] = []
            for s0, s1 in intervals:
                if b1 <= s0 or b0 >= s1:
                    nxt.append((s0, s1))
                else:
                    if b0 > s0:
                        nxt.append((s0, b0))
                    if b1 < s1:
                        nxt.append((b1, s1))
            intervals = nxt
        return [(s0, s1) for s0, s1 in intervals if s1 - s0 > 1e-4]

    grid_segments: list[list[tuple[float, float]]] = []
    # Horizontal gridlines (major + minor log ticks)
    for y_val in y_maj + y_min:
        _, y_ax = inv_axes.transform(ax.transData.transform((ax.get_xlim()[0], y_val)))
        if not (0.005 <= y_ax <= 0.995):
            continue
        blocks = [(bx0, bx1) for bx0, by0, bx1, by1 in excl_boxes_axes if by0 <= y_ax <= by1]
        for s0, s1 in _subtract_intervals(0.0, 1.0, blocks):
            grid_segments.append([(s0, y_ax), (s1, y_ax)])

    # Vertical gridlines (major x ticks)
    for x_val in x_maj:
        x_ax, _ = inv_axes.transform(ax.transData.transform((x_val, ax.get_ylim()[0])))
        if not (0.005 <= x_ax <= 0.995):
            continue
        blocks = [(by0, by1) for bx0, by0, bx1, by1 in excl_boxes_axes if bx0 <= x_ax <= bx1]
        for s0, s1 in _subtract_intervals(0.0, 1.0, blocks):
            grid_segments.append([(x_ax, s0), (x_ax, s1)])

    grid_lc = LineCollection(
        grid_segments,
        colors=GRID_GRAY,
        linewidths=0.45,
        transform=ax.transAxes,
        zorder=0.5,
        clip_on=True,
    )
    ax.add_collection(grid_lc)


def make_two_panel_figure() -> tuple[plt.Figure, tuple[plt.Axes, plt.Axes]]:
    """Create aligned 183 x 88 mm double-column 2-panel figure with physical panel-letter offsets."""
    fig, (ax_a, ax_b) = plt.subplots(
        1,
        2,
        figsize=(FIG_WIDTH_IN, FIG_HEIGHT_IN),
        gridspec_kw={"left": 0.085, "right": 0.985, "bottom": 0.145, "top": 0.915, "wspace": 0.23},
    )
    for ax, label in ((ax_a, "a"), (ax_b, "b")):
        ax.text(
            0.0,
            1.0,
            label,
            transform=ax.transAxes + transforms.ScaledTranslation(-26.0 / 72.0, 6.0 / 72.0, fig.dpi_scale_trans),
            fontsize=10.0,
            fontweight="bold",
            ha="left",
            va="bottom",
            color="black",
        )
    return fig, (ax_a, ax_b)


def export_figure(fig: plt.Figure, stem: str) -> None:
    """Validate strict panel alignment and write PDF, SVG, 600 DPI PNG, and 600 DPI LZW TIFF."""
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    QA_DIR.mkdir(parents=True, exist_ok=True)
    TIFF_DIR.mkdir(parents=True, exist_ok=True)

    require_matplotlib_panel_alignment(
        fig,
        panel_ids=["a", "b"],
        json_out=QA_DIR / f"{stem}.alignment.json",
        overlay_svg=QA_DIR / f"{stem}.alignment.svg",
        tolerance_pt=1.5,
        gutter_tolerance_pt=1.5,
        require_panel_labels=True,
        strict=True,
    )

    fig.savefig(FIG_DIR / f"{stem}.pdf", format="pdf")
    fig.savefig(FIG_DIR / f"{stem}.svg", format="svg")
    fig.savefig(FIG_DIR / f"{stem}.png", format="png", dpi=600)
    fig.savefig(
        TIFF_DIR / f"{stem}.tiff",
        format="tiff",
        dpi=600,
        pil_kwargs={"compression": "tiff_lzw"},
    )
    plt.close(fig)


def write_csv(path: Path, header: Sequence[str], rows: Iterable[Sequence[object]]) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


# ---------------------------------------------------------------------------
# Figure 1: Stage 1 LHe Vaporization (Panel a: vs T_O, Panel b: vs subcooled T_c)
# ---------------------------------------------------------------------------
def build_fig1(phys: PhysicsEngine) -> None:
    stem = "fig1_stage1_lhe_vaporization"
    fig, (ax_a, ax_b) = make_two_panel_figure()

    # --- Panel a: Upsilon vs T_O at T_in in {200, 250, 300, 320, 350} K ---
    x_maj_a, y_maj_a, y_min_a = apply_zong_axes_style(
        ax_a,
        xlim=(0.0, 365.0),
        ylim=(0.008, 2.8),
        x_major=60.0,
        x_minor=30.0,
        xlabel="出口氦气温度 $T_O$ (K)",
        ylabel="比气体氦消耗量 $\\Upsilon$ (kg GHe/kg LHe)",
    )
    tin_configs = [
        (200.0, "o", "filled", "$T_{\\mathrm{in}} = 200\\ \\mathrm{K}$", (0.28, 0.68), "center", 175.0),
        (250.0, "s", "crossed", "$250\\ \\mathrm{K}$", (0.625, 0.92), "center", 238.0),
        (300.0, "^", "filled", "$300\\ \\mathrm{K}$\n(基准)", (0.765, 0.90), "center", 288.0),
        (320.0, "D", "open", "$320\\ \\mathrm{K}$", (0.89, 0.93), "center", 314.0),
        (350.0, "v", "dot", "$350\\ \\mathrm{K}$", (0.96, 0.08), "right", 330.0),
    ]

    csv_rows_a: list[list[object]] = []
    pending_a: list[PendingLeader] = []
    curves_a: dict[float, tuple[np.ndarray, np.ndarray]] = {}

    for tin, marker, variant, label_txt, xy_txt, ha, t_target in tin_configs:
        xs = np.linspace(phys.t_sat, tin - 1.5, 220)
        ys_list: list[float] = []
        valid_xs: list[float] = []
        for to in xs:
            dh = phys.gas_dh(tin, float(to))
            if dh <= 0.0:
                continue
            val = phys.latent_heat / dh
            if val <= 1.35:
                valid_xs.append(float(to))
                ys_list.append(val)
                csv_rows_a.append([f"{tin:.1f}", f"{to:.4f}", f"{val:.6f}"])
        vx = np.asarray(valid_xs, dtype=float)
        vy = np.asarray(ys_list, dtype=float)
        curves_a[tin] = (vx, vy)
        plot_zong_curve(ax_a, vx, vy, color=ZONG_RED, marker=marker, variant=variant, n_markers=12)

        assert np.all(np.diff(vx) > 0)
        y_tgt = float(np.interp(t_target, vx, vy))
        add_zong_leader(ax_a, pending_a, label_txt, (t_target, y_tgt), xy_txt, ha=ha, fontsize=7.5)

    note_a = ax_a.text(
        0.04,
        0.93,
        "液氦汽化阶段 ($T_c = 4.224\\ \\mathrm{K}$)",
        transform=ax_a.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="left",
        va="top",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_a, pending_a, x_maj_a, y_maj_a, y_min_a, extra_exclude_artists=[note_a])

    # --- Panel b: Subcooled LHe Upsilon vs T_c in [2.2, 4.2238] K at fixed T_O ---
    x_maj_b, y_maj_b, y_min_b = apply_zong_axes_style(
        ax_b,
        xlim=(2.10, 4.90),
        ylim=(0.008, 0.42),
        x_major=0.4,
        x_minor=0.2,
        x_ticks=[2.2, 2.6, 3.0, 3.4, 3.8, 4.2, 4.6],
        xlabel="液氦初始温度 $T_c$ (K)",
        ylabel="比气体氦消耗量 $\\Upsilon$ (kg GHe/kg LHe)",
    )
    tc_grid = np.concatenate([np.linspace(2.2, 4.2, 41), [phys.t_sat]])
    assert np.all(np.diff(tc_grid) > 0)
    dh_sub_arr = np.array([phys.he.subcooled_liquid_enthalpy_deficit(float(tc)) for tc in tc_grid], dtype=float)

    to_configs_b = [
        (270.0, "o", "filled", "$T_O = 270\\ \\mathrm{K}$", (0.81, 0.72)),
        (250.0, "s", "crossed", "$250\\ \\mathrm{K}$", (0.81, 0.56)),
        (200.0, "^", "filled", "$200\\ \\mathrm{K}$", (0.81, 0.42)),
        (100.0, "D", "open", "$100\\ \\mathrm{K}$", (0.81, 0.28)),
        (50.0, "v", "dot", "$50\\ \\mathrm{K}$", (0.81, 0.16)),
        (phys.t_sat, "h", "open", "$4.224\\ \\mathrm{K}$", (0.81, 0.065)),
    ]

    csv_rows_b: list[list[object]] = []
    pending_b: list[PendingLeader] = []
    for to_val, marker, variant, label_txt, xy_txt in to_configs_b:
        dh_g = phys.gas_dh(300.0, to_val)
        ys = (phys.latent_heat + dh_sub_arr) / dh_g
        for tc, val in zip(tc_grid, ys):
            csv_rows_b.append([f"{to_val:.4f}", f"{tc:.4f}", f"{val:.6f}"])
        plot_zong_curve(ax_b, tc_grid, ys, color=ZONG_RED, marker=marker, variant=variant, n_markers=9)
        add_zong_leader(
            ax_b,
            pending_b,
            label_txt,
            (float(tc_grid[-1]), float(ys[-1])),
            xy_txt,
            ha="left",
            fontsize=7.5,
        )

    note_b = ax_b.text(
        0.95,
        0.92,
        "$T_{\\mathrm{in}} = 300\\ \\mathrm{K}$ (过冷液氦区)",
        transform=ax_b.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="right",
        va="top",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_b, pending_b, x_maj_b, y_maj_b, y_min_b, extra_exclude_artists=[note_b])

    write_csv(DATA_DIR / f"{stem}_panel_a.csv", ["T_in_K", "T_O_K", "Upsilon_kg_GHe_per_kg_LHe"], csv_rows_a)
    write_csv(DATA_DIR / f"{stem}_panel_b.csv", ["T_O_K", "T_c_K", "Upsilon_kg_GHe_per_kg_LHe"], csv_rows_b)
    export_figure(fig, stem)


# ---------------------------------------------------------------------------
# Figure 2: Stage 2 SCM Rewarming vs T_O (Panel a: Single Mats, Panel b: Composite SCMs)
# ---------------------------------------------------------------------------
def build_fig2(phys: PhysicsEngine) -> None:
    stem = "fig2_stage2_scm_vs_TO"
    fig, (ax_a, ax_b) = make_two_panel_figure()

    # --- Panel a: 6 pure technical materials vs T_O at T_in = 300 K ---
    x_maj_a, y_maj_a, y_min_a = apply_zong_axes_style(
        ax_a,
        xlim=(0.0, 305.0),
        ylim=(0.01, 10.0),
        x_major=60.0,
        x_minor=30.0,
        xlabel="出口氦气温度 $T_O$ (K)",
        ylabel="比气体氦消耗量 $\\sigma$ (kg GHe/kg)",
    )
    mat_order = ["Al 6061-T6", "G10", "SS 304", "OFHC Cu", "Nb", "W"]
    to_grid_a = np.linspace(phys.t_sat, 297.5, 220)
    dh_g_a = np.array([phys.gas_dh(300.0, float(to)) for to in to_grid_a], dtype=float)

    csv_rows_a: list[list[object]] = []
    for mat in mat_order:
        dh_s = phys.solid_dh_to_300(mat, phys.t_sat)
        ys = dh_s / dh_g_a
        mask = ys <= 9.6
        vx, vy = to_grid_a[mask], ys[mask]
        for to, val in zip(vx, vy):
            csv_rows_a.append([mat, f"{to:.4f}", f"{val:.6f}"])
        st = ZONG_STYLES[mat]
        plot_zong_curve(
            ax_a,
            vx,
            vy,
            color=st["color"],
            marker=st["marker"],
            variant="filled",
            n_markers=12,
            label=mat,
        )

    leg_a = ax_a.legend(
        loc="upper left",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        fontsize=7.4,
        handlelength=1.8,
        borderpad=0.4,
        labelspacing=0.28,
    )
    leg_a.get_frame().set_linewidth(0.6)
    leg_a.set_zorder(7.0)

    note_a = ax_a.text(
        0.95,
        0.07,
        "$T_{\\mathrm{in}} = 300\\ \\mathrm{K},\\ T_c = 4.224\\ \\mathrm{K}$",
        transform=ax_a.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="right",
        va="bottom",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_a, [], x_maj_a, y_maj_a, y_min_a, extra_exclude_artists=[leg_a, note_a])

    # --- Panel b: Composite SCMs (MSU 500 MeV, SuperKEKB QCS-L) + Al 6061-T6 at T_in=300 vs 350 K ---
    x_maj_b, y_maj_b, y_min_b = apply_zong_axes_style(
        ax_b,
        xlim=(0.0, 360.0),
        ylim=(0.015, 6.5),
        x_major=60.0,
        x_minor=30.0,
        xlabel="出口氦气温度 $T_O$ (K)",
        ylabel="比气体氦消耗量 $\\sigma$ (kg GHe/kg)",
    )
    comp_list = ["Al 6061-T6", "MSU 500 MeV", "SuperKEKB QCS-L"]
    tin_branches = [
        (300.0, "filled", (256.0, 272.0, 286.0)),
        (350.0, "open", (306.0, 322.0, 338.0)),
    ]

    csv_rows_b: list[list[object]] = []
    targets_300: list[tuple[float, float]] = []
    targets_350: list[tuple[float, float]] = []
    legend_handles: list[Line2D] = []

    for mat_idx, mat in enumerate(comp_list):
        st = ZONG_STYLES[mat]
        dh_s = phys.solid_dh_to_300(mat, phys.t_sat)
        for tin, variant, t_marks in tin_branches:
            t_mark = t_marks[mat_idx]
            xs = np.linspace(phys.t_sat, tin - 1.5, 220)
            dh_g = np.array([phys.gas_dh(tin, float(to)) for to in xs], dtype=float)
            ys = dh_s / dh_g
            mask = ys <= 6.2
            vx, vy = xs[mask], ys[mask]
            for to, val in zip(vx, vy):
                csv_rows_b.append([mat, f"{tin:.1f}", f"{to:.4f}", f"{val:.6f}"])
            plot_zong_curve(
                ax_b,
                vx,
                vy,
                color=st["color"],
                marker=st["marker"],
                variant=variant,
                n_markers=12,
            )
            assert np.all(np.diff(vx) > 0)
            y_m = float(np.interp(t_mark, vx, vy))
            if tin == 300.0:
                targets_300.append((t_mark, y_m))
            else:
                targets_350.append((t_mark, y_m))

        legend_handles.append(
            Line2D(
                [0],
                [0],
                color=st["color"],
                lw=1.0,
                marker=st["marker"],
                markersize=4.0,
                markerfacecolor=st["color"],
                markeredgecolor=st["color"],
                label=mat,
            )
        )

    leg_b = ax_b.legend(
        handles=legend_handles,
        loc="upper left",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        fontsize=7.4,
        handlelength=1.8,
        borderpad=0.4,
        labelspacing=0.32,
    )
    leg_b.get_frame().set_linewidth(0.6)
    leg_b.set_zorder(7.0)

    pending_b: list[PendingLeader] = []
    add_zong_leader(
        ax_b,
        pending_b,
        "$T_{\\mathrm{in}} = 300\\ \\mathrm{K}$ (实心)",
        targets_300,
        (0.57, 0.90),
        ha="center",
        fontsize=7.5,
    )
    add_zong_leader(
        ax_b,
        pending_b,
        "$T_{\\mathrm{in}} = 350\\ \\mathrm{K}$ (空心)",
        targets_350,
        (0.95, 0.08),
        ha="right",
        fontsize=7.5,
    )
    finalize_leaders_and_grid(fig, ax_b, pending_b, x_maj_b, y_maj_b, y_min_b, extra_exclude_artists=[leg_b])

    write_csv(DATA_DIR / f"{stem}_panel_a.csv", ["Material", "T_O_K", "sigma_kg_GHe_per_kg"], csv_rows_a)
    write_csv(
        DATA_DIR / f"{stem}_panel_b.csv",
        ["Material", "T_in_K", "T_O_K", "sigma_kg_GHe_per_kg"],
        csv_rows_b,
    )
    export_figure(fig, stem)


# ---------------------------------------------------------------------------
# Figure 3: Both Stages vs Warm-Gas Inlet Temperature T_in at Fixed T_O
# ---------------------------------------------------------------------------
def build_fig3(phys: PhysicsEngine) -> None:
    stem = "fig3_both_stages_vs_Tin"
    fig, (ax_a, ax_b) = make_two_panel_figure()

    # --- Panel a: Stage 1 Upsilon vs T_in at fixed T_O ---
    x_maj_a, y_maj_a, y_min_a = apply_zong_axes_style(
        ax_a,
        xlim=(0.0, 485.0),
        ylim=(0.006, 2.2),
        x_major=80.0,
        x_minor=40.0,
        x_ticks=[0.0, 80.0, 160.0, 240.0, 320.0, 400.0],
        xlabel="热氦初始入口温度 $T_{\\mathrm{in}}$ (K)",
        ylabel="比气体氦消耗量 $\\Upsilon$ (kg GHe/kg LHe)",
    )
    stage1_to_cfg = [
        (250.0, "o", "filled", "$T_O = 250\\ \\mathrm{K}$", (0.71, 0.62), "center", 315.0, "auto"),
        (200.0, "s", "crossed", "$200\\ \\mathrm{K}$", (0.875, 0.35), "left", 400.0, "left_edge"),
        (150.0, "^", "filled", "$150\\ \\mathrm{K}$", (0.875, 0.28), "left", 400.0, "left_edge"),
        (100.0, "D", "open", "$100\\ \\mathrm{K}$", (0.875, 0.21), "left", 400.0, "left_edge"),
        (50.0, "v", "dot", "$50\\ \\mathrm{K}$", (0.875, 0.14), "left", 400.0, "left_edge"),
        (phys.t_sat, "h", "open", "$4.224\\ \\mathrm{K}$", (0.850, 0.07), "left", 400.0, "left_edge"),
    ]

    csv_rows_a: list[list[object]] = []
    pending_a: list[PendingLeader] = []
    for to_val, marker, variant, label_txt, xy_txt, ha, t_mark, anc in stage1_to_cfg:
        xs = np.linspace(to_val + 1.5, 400.0, 220)
        vx_list: list[float] = []
        vy_list: list[float] = []
        for tin in xs:
            dh = phys.gas_dh(float(tin), to_val)
            if dh <= 0.0:
                continue
            val = phys.latent_heat / dh
            if val <= 1.92:
                vx_list.append(float(tin))
                vy_list.append(val)
                csv_rows_a.append([f"{to_val:.4f}", f"{tin:.4f}", f"{val:.6f}"])
        vx = np.asarray(vx_list, dtype=float)
        vy = np.asarray(vy_list, dtype=float)
        plot_zong_curve(ax_a, vx, vy, color=ZONG_RED, marker=marker, variant=variant, n_markers=12)
        assert np.all(np.diff(vx) > 0)
        add_zong_leader(
            ax_a,
            pending_a,
            label_txt,
            (t_mark, float(np.interp(t_mark, vx, vy))),
            xy_txt,
            ha=ha,
            fontsize=7.5,
            anchor=anc,
        )

    note_a = ax_a.text(
        0.96,
        0.93,
        "阶段 1: 液氦汽化\n($T_c = 4.224\\ \\mathrm{K}$)",
        transform=ax_a.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="right",
        va="top",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_a, pending_a, x_maj_a, y_maj_a, y_min_a, extra_exclude_artists=[note_a])

    # --- Panel b: Stage 2 QCS-L sigma vs T_in in [300, 400] K at fixed T_O ---
    x_maj_b, y_maj_b, y_min_b = apply_zong_axes_style(
        ax_b,
        xlim=(296.0, 412.0),
        ylim=(0.015, 2.5),
        x_major=20.0,
        x_minor=10.0,
        x_ticks=[300.0, 320.0, 340.0, 360.0, 380.0, 400.0],
        xlabel="热氦初始入口温度 $T_{\\mathrm{in}}$ (K)",
        ylabel="比气体氦消耗量 $\\sigma$ (kg GHe/kg)",
    )
    dh_qcs = phys.solid_dh_to_300("SuperKEKB QCS-L", phys.t_sat)
    tin_grid_b = np.linspace(300.0, 400.0, 160)
    stage2_to_cfg = [
        (280.0, "o", "filled", "$T_O = 280\\ \\mathrm{K}$", (0.76, 0.72), "left", 360.0),
        (250.0, "s", "crossed", "$250\\ \\mathrm{K}$", (0.76, 0.56), "left", 375.0),
        (200.0, "^", "filled", "$200\\ \\mathrm{K}$", (0.76, 0.42), "left", 385.0),
        (100.0, "D", "open", "$100\\ \\mathrm{K}$", (0.76, 0.28), "left", 385.0),
        (50.0, "v", "dot", "$50\\ \\mathrm{K}$", (0.76, 0.16), "left", 385.0),
        (phys.t_sat, "h", "open", "$4.224\\ \\mathrm{K}$", (0.76, 0.065), "left", 385.0),
    ]

    csv_rows_b: list[list[object]] = []
    pending_b: list[PendingLeader] = []
    for to_val, marker, variant, label_txt, xy_txt, ha, t_mark in stage2_to_cfg:
        dh_g = np.array([phys.gas_dh(float(tin), to_val) for tin in tin_grid_b], dtype=float)
        ys = dh_qcs / dh_g
        for tin, val in zip(tin_grid_b, ys):
            csv_rows_b.append([f"{to_val:.4f}", f"{tin:.4f}", f"{val:.6f}"])
        plot_zong_curve(ax_b, tin_grid_b, ys, color=ZONG_RED, marker=marker, variant=variant, n_markers=10)
        assert np.all(np.diff(tin_grid_b) > 0)
        y_m = float(np.interp(t_mark, tin_grid_b, ys))
        # Point near right end (T_in = 400 K) for clean non-crossing leader layout
        add_zong_leader(
            ax_b,
            pending_b,
            label_txt,
            (float(tin_grid_b[-1]), float(ys[-1])),
            (0.97, xy_txt[1]),
            ha="right",
            fontsize=7.5,
        )

    # Override x-range slightly to give right-side label gutter at [400, 424]
    ax_b.set_xlim(296.0, 428.0)
    ax_b.set_xticks([300.0, 320.0, 340.0, 360.0, 380.0, 400.0, 420.0])

    note_b = ax_b.text(
        0.95,
        0.92,
        "阶段 2: SuperKEKB QCS-L ($4.224\\to 300\\ \\mathrm{K}$)",
        transform=ax_b.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="right",
        va="top",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_b, pending_b, [300.0, 320.0, 340.0, 360.0, 380.0, 400.0, 420.0], y_maj_b, y_min_b, extra_exclude_artists=[note_b])

    write_csv(DATA_DIR / f"{stem}_panel_a.csv", ["T_O_K", "T_in_K", "Upsilon_kg_GHe_per_kg_LHe"], csv_rows_a)
    write_csv(DATA_DIR / f"{stem}_panel_b.csv", ["T_O_K", "T_in_K", "sigma_kg_GHe_per_kg"], csv_rows_b)
    export_figure(fig, stem)


# ---------------------------------------------------------------------------
# Figure 4: Stage 2 Direct Zong (2021) Figs. 13 & 14 Dual (sigma vs T_c)
# ---------------------------------------------------------------------------
def build_fig4(phys: PhysicsEngine) -> None:
    stem = "fig4_stage2_vs_Tc_zong_dual"
    fig, (ax_a, ax_b) = make_two_panel_figure()

    # --- Panel a (Zong Fig. 13 dual): SuperKEKB QCS-L sigma vs T_c at fixed T_O ---
    x_maj_a, y_maj_a, y_min_a = apply_zong_axes_style(
        ax_a,
        xlim=(0.0, 305.0),
        ylim=(0.006, 2.4),
        x_major=60.0,
        x_minor=30.0,
        xlabel="设备初始温度 $T_c$ (K)",
        ylabel="比气体氦消耗量 $\\sigma$ (kg GHe/kg)",
    )
    to_cfg_4a = [
        (280.0, "o", "filled", "$T_O = 280\\ \\mathrm{K}$", (0.64, 0.88), "center", 130.0),
        (250.0, "s", "crossed", "$250\\ \\mathrm{K}$", (0.22, 0.71), "center", 67.0),
        (200.0, "^", "filled", "$200\\ \\mathrm{K}$", (0.36, 0.55), "center", 110.0),
        (150.0, "D", "open", "$150\\ \\mathrm{K}$", (0.55, 0.13), "center", 135.0),
        (100.0, "v", "dot", "$100\\ \\mathrm{K}$", (0.33, 0.13), "center", 85.0),
        (50.0, "h", "crossed", "$50\\ \\mathrm{K}$", (0.12, 0.13), "center", 35.0),
    ]

    csv_rows_a: list[list[object]] = []
    pending_a: list[PendingLeader] = []
    for to_val, marker, variant, label_txt, xy_txt, ha, t_mark in to_cfg_4a:
        tc_grid = np.linspace(phys.t_sat, to_val, 150)
        dh_g = phys.gas_dh(300.0, to_val)
        ys = np.array([phys.solid_dh_to_300("SuperKEKB QCS-L", float(tc)) / dh_g for tc in tc_grid], dtype=float)
        for tc, val in zip(tc_grid, ys):
            csv_rows_a.append([f"{to_val:.4f}", f"{tc:.4f}", f"{val:.6f}"])
        plot_zong_curve(ax_a, tc_grid, ys, color=ZONG_RED, marker=marker, variant=variant, n_markers=9)
        assert np.all(np.diff(tc_grid) > 0)
        y_m = float(np.interp(t_mark, tc_grid, ys))
        add_zong_leader(ax_a, pending_a, label_txt, (t_mark, y_m), xy_txt, ha=ha, fontsize=7.5)

    # Lower Second-Law envelope T_O = T_c (sigma_min)
    tc_env = np.linspace(phys.t_sat, 296.0, 200)
    ys_env = np.array(
        [phys.solid_dh_to_300("SuperKEKB QCS-L", float(tc)) / phys.gas_dh(300.0, float(tc)) for tc in tc_env],
        dtype=float,
    )
    for tc, val in zip(tc_env, ys_env):
        csv_rows_a.append(["T_c_envelope", f"{tc:.4f}", f"{val:.6f}"])
    plot_zong_curve(ax_a, tc_env, ys_env, color=ZONG_RED, marker="o", variant="open", n_markers=12)
    assert np.all(np.diff(tc_env) > 0)
    add_zong_leader(
        ax_a,
        pending_a,
        "$T_O = T_c\\ (\\sigma_{\\min})$",
        (245.0, float(np.interp(245.0, tc_env, ys_env))),
        (0.82, 0.13),
        ha="center",
        fontsize=7.5,
    )

    note_a = ax_a.text(
        0.04,
        0.93,
        "SuperKEKB QCS-L ($T_{\\mathrm{in}} = 300\\ \\mathrm{K}$)",
        transform=ax_a.transAxes,
        color=ZONG_BLUE,
        fontsize=7.5,
        ha="left",
        va="top",
        zorder=6.0,
    )
    finalize_leaders_and_grid(fig, ax_a, pending_a, x_maj_a, y_maj_a, y_min_a, extra_exclude_artists=[note_a])

    # --- Panel b (Zong Fig. 14 dual): 5 materials across 3 T_O bundles vs T_c ---
    x_maj_b, y_maj_b, y_min_b = apply_zong_axes_style(
        ax_b,
        xlim=(0.0, 305.0),
        ylim=(0.008, 8.5),
        x_major=60.0,
        x_minor=30.0,
        xlabel="设备初始温度 $T_c$ (K)",
        ylabel="比气体氦消耗量 $\\sigma$ (kg GHe/kg)",
    )
    mats_4b = ["Al 6061-T6", "SS 304", "OFHC Cu", "SuperKEKB QCS-L", "W"]
    bundles_4b = [
        ("T_O = 280 K", 280.0, "filled", (122.0, 115.0, 108.0, 101.0, 95.0)),
        ("T_O = 200 K", 200.0, "crossed", (45.0, 50.0, 55.0, 60.0, 65.0)),
        ("T_O = T_c", None, "open", (210.0, 222.0, 234.0, 246.0, 258.0)),
    ]

    csv_rows_b: list[list[object]] = []
    targets_b: dict[str, list[tuple[float, float]]] = {"T_O = 280 K": [], "T_O = 200 K": [], "T_O = T_c": []}
    leg_handles_b: list[Line2D] = []

    for mat_idx, mat in enumerate(mats_4b):
        st = ZONG_STYLES[mat]
        leg_handles_b.append(
            Line2D(
                [0],
                [0],
                color=st["color"],
                lw=1.0,
                marker=st["marker"],
                markersize=4.0,
                markerfacecolor=st["color"],
                markeredgecolor=st["color"],
                label=mat,
            )
        )
        for b_name, to_fixed, variant, t_marks in bundles_4b:
            t_mark = t_marks[mat_idx]
            t_max = 296.0 if to_fixed is None else to_fixed
            tc_grid = np.linspace(phys.t_sat, t_max, 140)
            if to_fixed is None:
                ys = np.array(
                    [phys.solid_dh_to_300(mat, float(tc)) / phys.gas_dh(300.0, float(tc)) for tc in tc_grid],
                    dtype=float,
                )
            else:
                dh_g = phys.gas_dh(300.0, to_fixed)
                ys = np.array(
                    [phys.solid_dh_to_300(mat, float(tc)) / dh_g for tc in tc_grid],
                    dtype=float,
                )
            for tc, val in zip(tc_grid, ys):
                csv_rows_b.append([mat, b_name, f"{tc:.4f}", f"{val:.6f}"])
            plot_zong_curve(ax_b, tc_grid, ys, color=st["color"], marker=st["marker"], variant=variant, n_markers=9)
            assert np.all(np.diff(tc_grid) > 0)
            targets_b[b_name].append((t_mark, float(np.interp(t_mark, tc_grid, ys))))

    leg_b = ax_b.legend(
        handles=leg_handles_b,
        loc="upper right",
        frameon=True,
        fancybox=False,
        facecolor="white",
        framealpha=1.0,
        edgecolor="black",
        fontsize=7.4,
        handlelength=1.8,
        borderpad=0.38,
        labelspacing=0.25,
    )
    leg_b.get_frame().set_linewidth(0.6)
    leg_b.set_zorder(7.0)

    pending_b: list[PendingLeader] = []
    add_zong_leader(
        ax_b,
        pending_b,
        "$T_O = 280\\ \\mathrm{K}$ (实心)",
        targets_b["T_O = 280 K"],
        (0.14, 0.91),
        ha="left",
        fontsize=7.5,
    )
    add_zong_leader(
        ax_b,
        pending_b,
        "$T_O = 200\\ \\mathrm{K}$ (十字)",
        targets_b["T_O = 200 K"],
        (0.06, 0.08),
        ha="left",
        fontsize=7.5,
    )
    add_zong_leader(
        ax_b,
        pending_b,
        "$T_O = T_c\\ (\\sigma_{\\min}$, 空心)",
        targets_b["T_O = T_c"],
        (0.95, 0.08),
        ha="right",
        fontsize=7.5,
    )

    finalize_leaders_and_grid(fig, ax_b, pending_b, x_maj_b, y_maj_b, y_min_b, extra_exclude_artists=[leg_b])

    write_csv(DATA_DIR / f"{stem}_panel_a.csv", ["T_O_or_mode", "T_c_K", "sigma_kg_GHe_per_kg"], csv_rows_a)
    write_csv(DATA_DIR / f"{stem}_panel_b.csv", ["Material", "T_O_bundle", "T_c_K", "sigma_kg_GHe_per_kg"], csv_rows_b)
    export_figure(fig, stem)


def main() -> None:
    configure_matplotlib()
    phys = build_physics_engine()
    build_fig1(phys)
    build_fig2(phys)
    build_fig3(phys)
    build_fig4(phys)
    print("Generated all 4 Zong (2021)-style figures cleanly.")


if __name__ == "__main__":
    main()
