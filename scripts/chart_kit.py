"""High-DPI consulting-style Matplotlib chart generators for Sempro decks.

All charts render at 300 DPI on clean white background using Segoe UI, zero top/right
spines, subtle #E2E8F0 gridlines, and direct analytical annotations.
"""
import os
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
from matplotlib.ticker import MaxNLocator

RAG_5 = ["#C62828", "#E67E22", "#F1C40F", "#82C91E", "#1B7A43"]
FONT = "Open Sans"
TITLE_FONT = "Poppins"
_CLOUD_FONTS_LOADED = False


def _register_office_cloud_fonts():
    """Register locally cached Microsoft Office CloudFonts TTFs for Matplotlib."""
    global _CLOUD_FONTS_LOADED
    if _CLOUD_FONTS_LOADED:
        return
    _CLOUD_FONTS_LOADED = True
    local_app = os.environ.get("LOCALAPPDATA", "")
    if not local_app:
        return
    root = Path(local_app) / "Microsoft" / "FontCache" / "4" / "CloudFonts"
    if not root.exists():
        return
    for fam in ("Poppins", "Open Sans", "Montserrat", "Roboto"):
        fdir = root / fam
        if not fdir.exists():
            continue
        for fp in fdir.iterdir():
            if fp.suffix.lower() in (".ttf", ".otf"):
                try:
                    fm.fontManager.addfont(str(fp))
                except Exception:
                    pass


def _apply_rc(display_font: str = TITLE_FONT, body_font: str = FONT):
    _register_office_cloud_fonts()
    installed = {f.name for f in fm.fontManager.ttflist}
    chosen_body = body_font if body_font in installed else ("Calibri" if "Calibri" in installed else "Arial")
    plt.rcParams.update({
        "font.family": "sans-serif",
        "font.sans-serif": [chosen_body, "Calibri", "Arial", "DejaVu Sans"],
        "axes.edgecolor": "#CBD5E1",
        "axes.linewidth": 0.8,
        "text.color": "#1E293B",
        "axes.labelcolor": "#334155",
        "xtick.color": "#475569",
        "ytick.color": "#475569",
        "figure.facecolor": "#FFFFFF",
        "axes.facecolor": "#FFFFFF",
    })


def _resolve_title_font(preferred: str = TITLE_FONT) -> str:
    _register_office_cloud_fonts()
    installed = {f.name for f in fm.fontManager.ttflist}
    for cand in (preferred, "Poppins", "Montserrat", "Calibri", "Arial"):
        if cand in installed:
            return cand
    return "sans-serif"


def save_mini_kpi_bar(
    categories: list[str],
    values: list[float],
    unit_label: str,
    out_path: str | Path,
    bar_colors: list[str] | None = None,
    figsize: tuple[float, float] = (3.4, 2.35),
) -> str:
    """Compact vertical KPI bar chart with bold white in-bar values (Slide 1 style)."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    n = len(categories)
    colors = bar_colors or ["#0F2B5B", "#1E4B85", "#2B6296", "#4A80B0"][:n]
    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    x = np.arange(n)
    bars = ax.bar(x, values, width=0.66, color=colors, edgecolor="none", zorder=3)
    vmax = max(values) * 1.18 if values else 1
    ax.set_ylim(0, vmax)
    for rect, val in zip(bars, values):
        txt = f"{val:,.0f}" if float(val).is_integer() else f"{val:,.1f}"
        if rect.get_height() >= vmax * 0.28:
            ax.text(
                rect.get_x() + rect.get_width() / 2,
                rect.get_height() * 0.54,
                f"{txt}\n{unit_label}",
                ha="center", va="center", color="#FFFFFF",
                fontsize=7.6, fontweight="bold", linespacing=1.15,
            )
        else:
            ax.text(
                rect.get_x() + rect.get_width() / 2,
                rect.get_height() + vmax * 0.03,
                f"{txt} {unit_label}",
                ha="center", va="bottom", color="#0F2B5B",
                fontsize=7.2, fontweight="bold",
            )
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=7.8, fontweight="bold", color="#1E293B")
    ax.set_yticks([])
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#94A3B8")
    ax.spines["bottom"].set_linewidth(0.9)
    fig.tight_layout(pad=0.35)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_stacked_horizontal_100(
    labels: list[str],
    series_dict: dict[str, list[float]],
    title: str,
    subtitle: str,
    out_path: str | Path,
    colors: list[str] | None = None,
    figsize: tuple[float, float] = (5.95, 4.15),
    show_segment_labels: bool = False,
) -> str:
    """100% horizontal stacked bar chart in semantic RAG ramp (Slides 39-40 style)."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    keys = list(series_dict.keys())
    mat = np.array([series_dict[k] for k in keys], dtype=float)
    row_sums = mat.sum(axis=0, keepdims=True)
    row_sums[row_sums == 0] = 1.0
    pct = mat / row_sums * 100.0

    palette = colors or RAG_5[: len(keys)]
    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    y = np.arange(len(labels))[::-1]
    left = np.zeros(len(labels))
    for i, k in enumerate(keys):
        vals = pct[i]
        ax.barh(y, vals, left=left, height=0.68, color=palette[i], edgecolor="#FFFFFF", linewidth=0.5, label=k, zorder=3)
        if show_segment_labels:
            for yi, v, lft in zip(y, vals, left):
                if v >= 11:
                    tc = "#FFFFFF" if i in (0, 4) else "#1E293B"
                    ax.text(lft + v / 2, yi, f"{v:.0f}%", ha="center", va="center", fontsize=6.2, fontweight="bold", color=tc)
        left += vals

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=6.8, color="#334155")
    ax.set_xlim(0, 100)
    ax.set_xticks([0, 20, 40, 60, 80, 100])
    ax.set_xticklabels([f"{t}%" for t in (0, 20, 40, 60, 80, 100)], fontsize=6.8, color="#64748B")
    ax.xaxis.tick_top()
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.6, zorder=0)
    for spine in ("bottom", "right"):
        ax.spines[spine].set_visible(False)
    ax.spines["top"].set_color("#CBD5E1")
    ax.spines["left"].set_color("#94A3B8")

    # Title + subtitle + legend neatly stacked
    fig.text(0.02, 0.965, title, fontsize=9.2, fontweight="bold", color="#0F2B5B", va="top")
    fig.text(0.02, 0.922, subtitle, fontsize=6.9, color="#64748B", va="top", style="italic")
    ncols = min(len(keys), 5)
    ax.legend(
        loc="lower center", bbox_to_anchor=(0.45, 1.07),
        ncol=ncols, frameon=False, fontsize=6.4, handlelength=1.1, handletextpad=0.35, columnspacing=0.9
    )
    fig.subplots_adjust(left=0.255, right=0.975, top=0.79, bottom=0.04)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_regression_errorbar(
    x_labels: list[str],
    y_mean: list[float],
    y_min: list[float],
    y_max: list[float],
    y_secondary_mean: list[float] | None,
    primary_label: str,
    secondary_label: str,
    ylabel: str,
    out_path: str | Path,
    poly_deg: int = 2,
    primary_color: str = "#0F2B5B",
    secondary_color: str = "#1B7A43",
    figsize: tuple[float, float] = (7.8, 3.85),
) -> str:
    """Scatter + min-max error range + polynomial regression curve with R² (Slide 41 style)."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    x = np.arange(len(x_labels), dtype=float)
    ym = np.array(y_mean, dtype=float)
    ymin = np.array(y_min, dtype=float)
    ymax = np.array(y_max, dtype=float)

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    # Range stems (like Slide 41)
    for xi, lo, hi in zip(x, ymin, ymax):
        ax.plot([xi, xi], [lo, hi], color="#64748B", linewidth=0.95, zorder=2)
    ax.scatter(x, ymin, s=16, color="#94A3B8", zorder=3, label="Min / Max")
    ax.scatter(x, ymax, s=16, color="#94A3B8", zorder=3)
    ax.scatter(x, ym, s=30, color=primary_color, zorder=4, label=f"Mean ({primary_label})")

    if y_secondary_mean is not None:
        ys = np.array(y_secondary_mean, dtype=float)
        ax.scatter(x, ys, s=28, marker="D", color=secondary_color, zorder=4, label=f"Mean ({secondary_label})")
        fit_y = ys
        fit_color = secondary_color
    else:
        fit_y = ym
        fit_color = primary_color

    coeffs = np.polyfit(x, fit_y, poly_deg)
    poly = np.poly1d(coeffs)
    xs = np.linspace(x.min(), x.max(), 200)
    ax.plot(xs, poly(xs), linestyle="--", color=fit_color, linewidth=1.6, zorder=3, label=f"Poly. Trend (deg {poly_deg})")

    # Compute R^2
    pred = poly(x)
    ss_res = float(np.sum((fit_y - pred) ** 2))
    ss_tot = float(np.sum((fit_y - np.mean(fit_y)) ** 2))
    r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 1.0
    if poly_deg == 2:
        a, b, c = coeffs
        eq = f"y = {a:.4f}x² {b:+.4f}x {c:+.3f}\nR² = {r2:.4f}"
    else:
        m, b = coeffs
        eq = f"y = {m:.4f}x {b:+.3f}\nR² = {r2:.4f}"

    ax.set_xticks(x)
    ax.set_xticklabels(x_labels, rotation=28, ha="right", fontsize=6.6, color="#334155")
    ax.set_ylabel(ylabel, fontsize=8.0, fontweight="bold", color="#0F2B5B")
    data_lo = min(float(ymin.min()), float(ym.min()))
    data_hi = max(float(ymax.max()), float(ym.max()), float(poly(x).max()))
    if y_secondary_mean is not None:
        data_hi = max(data_hi, float(np.max(y_secondary_mean)))
    span = max(data_hi - data_lo, 0.1)
    ax.set_ylim(max(0.0, data_lo - span * 0.10), data_hi + span * 0.24)
    ax.yaxis.set_major_locator(MaxNLocator(nbins=6))
    ax.tick_params(axis="y", labelsize=7.0)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.7, zorder=0)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)

    ax.text(
        0.985, 0.965, eq,
        transform=ax.transAxes, ha="right", va="top",
        fontsize=7.3, fontweight="bold", color="#0F2B5B",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#F8FAFC", edgecolor="#CBD5E1", lw=0.8),
        zorder=6,
    )

    ax.legend(
        loc="upper left", bbox_to_anchor=(0.0, 1.11),
        ncol=4, frameon=False, fontsize=7.0, handletextpad=0.4, columnspacing=1.2
    )
    fig.subplots_adjust(left=0.08, right=0.985, top=0.87, bottom=0.18)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_grouped_comparison_bar(
    categories: list[str],
    series_dict: dict[str, list[float]],
    ylabel: str,
    title: str,
    out_path: str | Path,
    colors: list[str] | None = None,
    figsize: tuple[float, float] = (5.95, 4.0),
    val_fmt: str = "{:.2f}",
) -> str:
    """Clean paired/grouped vertical bar chart with direct labels."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    keys = list(series_dict.keys())
    palette = colors or ["#0F2B5B", "#1B7A43", "#C89B3C", "#64748B"][: len(keys)]

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    x = np.arange(len(categories))
    total_w = 0.72
    w = total_w / max(len(keys), 1)
    vmax = max(max(v) for v in series_dict.values()) * 1.22

    for i, k in enumerate(keys):
        offset = (i - (len(keys) - 1) / 2.0) * w
        vals = series_dict[k]
        bars = ax.bar(x + offset, vals, width=w * 0.9, color=palette[i], label=k, zorder=3)
        for rect, val in zip(bars, vals):
            ax.text(
                rect.get_x() + rect.get_width() / 2,
                rect.get_height() + vmax * 0.018,
                val_fmt.format(val),
                ha="center", va="bottom", fontsize=6.4, fontweight="bold", color="#1E293B",
            )

    ax.set_ylim(0, vmax)
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=7.5, fontweight="bold", color="#334155")
    ax.set_ylabel(ylabel, fontsize=7.6, fontweight="bold", color="#0F2B5B")
    ax.tick_params(axis="y", labelsize=7.0)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.7, zorder=0)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)

    ax.set_title(title, fontsize=9.2, fontweight="bold", color="#0F2B5B", loc="left", pad=22)
    ax.legend(
        loc="upper left", bbox_to_anchor=(0.0, 1.07),
        ncol=min(len(keys), 4), frameon=False, fontsize=7.0, columnspacing=1.0
    )
    fig.subplots_adjust(left=0.11, right=0.98, top=0.84, bottom=0.12)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


# ---------------------------------------------------------------------------
# v2.0 McKINSEY & EXECUTIVE MULTI-MODULE CHART FACTORIES
# ---------------------------------------------------------------------------

def save_quadrant_heatmap_matrix(
    points: list[tuple[float, float, str, str]],
    x_label: str,
    y_label: str,
    title: str,
    out_path: str | Path,
    x_ends: tuple[str, str] = ("Rendah", "Tinggi"),
    y_ends: tuple[str, str] = ("Rendah", "Tinggi"),
    figsize: tuple[float, float] = (5.85, 3.85),
) -> str:
    """4x4 shaded blue quadrant heatmap matrix with numbered white-rim circular bubbles.

    points: list of (x in 0..4, y in 0..4, bubble_text, bubble_hex_color)
    """
    import matplotlib.patches as patches
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    # Smooth diagonal blue ramp across 4x4 tiles (light bottom-left -> deep navy top-right)
    tile_colors = [
        ["#EFF6FF", "#DBEAFE", "#BFDBFE", "#93C5FD"],  # y=0 (bottom)
        ["#DBEAFE", "#BFDBFE", "#93C5FD", "#60A5FA"],  # y=1
        ["#BFDBFE", "#93C5FD", "#60A5FA", "#3B82F6"],  # y=2
        ["#93C5FD", "#60A5FA", "#2563EB", "#1E3A8A"],  # y=3 (top)
    ]

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    for r in range(4):
        for c in range(4):
            ax.add_patch(patches.Rectangle(
                (c, r), 1.0, 1.0,
                facecolor=tile_colors[r][c], edgecolor="#FFFFFF", linewidth=1.2, zorder=1
            ))

    for px, py, txt, col in points:
        ax.scatter(px, py, s=430, facecolor=col, edgecolor="#FFFFFF", linewidth=1.6, zorder=4)
        ax.text(px, py, txt, ha="center", va="center", color="#FFFFFF",
                fontsize=7.3, fontweight="bold", zorder=5)

    ax.set_xlim(0, 4)
    ax.set_ylim(0, 4)
    ax.set_xticks([])
    ax.set_yticks([])
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_color("#0B1E3B")
        ax.spines[sp].set_linewidth(1.3)

    # Arrow axis styling
    ax.annotate("", xy=(4.04, 0), xytext=(0, 0),
                arrowprops=dict(arrowstyle="-|>", color="#0B1E3B", lw=1.4), clip_on=False)
    ax.annotate("", xy=(0, 4.06), xytext=(0, 0),
                arrowprops=dict(arrowstyle="-|>", color="#0B1E3B", lw=1.4), clip_on=False)

    ax.text(0.02, -0.055, x_ends[0], transform=ax.transAxes, fontsize=6.6, color="#64748B", ha="left", va="top")
    ax.text(0.98, -0.055, x_ends[1], transform=ax.transAxes, fontsize=6.6, color="#0B1E3B", fontweight="bold", ha="right", va="top")
    ax.text(0.50, -0.095, x_label, transform=ax.transAxes, fontsize=8.0, color="#0B1E3B", fontweight="bold", ha="center", va="top")

    ax.text(-0.045, 0.02, y_ends[0], transform=ax.transAxes, fontsize=6.6, color="#64748B", rotation=90, ha="right", va="bottom")
    ax.text(-0.045, 0.98, y_ends[1], transform=ax.transAxes, fontsize=6.6, color="#0B1E3B", fontweight="bold", rotation=90, ha="right", va="top")
    ax.text(-0.09, 0.50, y_label, transform=ax.transAxes, fontsize=8.0, color="#0B1E3B", fontweight="bold", rotation=90, ha="center", va="center")

    fig.text(0.04, 0.965, title, fontsize=8.8, fontweight="bold", color="#0B1E3B",
             fontfamily=_resolve_title_font(), va="top")
    fig.subplots_adjust(left=0.12, right=0.97, top=0.87, bottom=0.13)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_timeseries_with_callout(
    x_labels: list[str],
    series_dict: dict[str, list[float]],
    ylabel: str,
    callout_text: str,
    out_path: str | Path,
    colors: list[str] | None = None,
    ylim: tuple[float, float] | None = None,
    figsize: tuple[float, float] = (12.4, 2.35),
) -> str:
    """Wide McKinsey dual time-series line chart with inline blue callout pill beside legend."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    keys = list(series_dict.keys())
    palette = colors or ["#0B1E3B", "#0EA5E9", "#1D4ED8"][: len(keys)]

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    x = np.arange(len(x_labels))
    for i, k in enumerate(keys):
        y = np.array(series_dict[k], dtype=float)
        ax.plot(x, y, color=palette[i], linewidth=2.0, marker="o" if len(x) <= 24 else None,
                markersize=3.6, label=k, zorder=3)
        ax.text(x[-1] + 0.25, y[-1], f"{y[-1]:.1f}", va="center", ha="left",
                fontsize=6.8, fontweight="bold", color=palette[i])

    ax.set_xlim(-0.3, len(x_labels) - 0.15 + 0.9)
    if ylim:
        ax.set_ylim(*ylim)
    ax.set_xticks(x)
    rot = 0 if len(x_labels) <= 18 else 35
    ax.set_xticklabels(x_labels, fontsize=6.5, rotation=rot, color="#334155")
    ax.set_ylabel(ylabel, fontsize=7.5, fontweight="bold", color="#0B1E3B")
    ax.tick_params(axis="y", labelsize=6.8)
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.65, zorder=0)
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")
    ax.spines["bottom"].set_color("#94A3B8")

    # Legend left + inline royal-blue rounded callout pill on bottom bar
    ax.legend(loc="upper left", bbox_to_anchor=(0.0, -0.22), ncol=min(len(keys), 4),
              frameon=False, fontsize=7.2, handlelength=1.8, columnspacing=1.5)
    fig.text(
        0.58, 0.055, callout_text,
        ha="center", va="center", fontsize=7.4, fontweight="bold", color="#FFFFFF",
        bbox=dict(boxstyle="round,pad=0.38", facecolor="#1D4ED8", edgecolor="none"),
    )
    fig.subplots_adjust(left=0.055, right=0.975, top=0.93, bottom=0.29)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_horizontal_grouped_bar(
    categories: list[str],
    series_dict: dict[str, list[float]],
    title: str,
    out_path: str | Path,
    colors: list[str] | None = None,
    val_fmt: str = "{:.1f}",
    xlim: tuple[float, float] | None = None,
    figsize: tuple[float, float] = (6.15, 2.30),
) -> str:
    """Crisp McKinsey horizontal grouped bar chart (black vs sky-blue) with direct end labels."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    keys = list(series_dict.keys())
    palette = colors or ["#0F172A", "#38BDF8", "#1D4ED8"][: len(keys)]

    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    y = np.arange(len(categories))[::-1]
    n = max(len(keys), 1)
    total_h = 0.68
    bh = total_h / n

    all_vals = [v for k in keys for v in series_dict[k]]
    vmax = max(abs(v) for v in all_vals) if all_vals else 1.0

    for i, k in enumerate(keys):
        vals = np.array(series_dict[k], dtype=float)
        offset = ((n - 1) / 2.0 - i) * bh
        bars = ax.barh(y + offset, vals, height=bh * 0.86, color=palette[i], label=k, zorder=3)
        for rect, val in zip(bars, vals):
            pad = vmax * 0.025
            if val >= 0:
                ax.text(val + pad, rect.get_y() + rect.get_height() / 2, val_fmt.format(val),
                        ha="left", va="center", fontsize=6.7, fontweight="bold", color="#0F172A")
            else:
                ax.text(val - pad, rect.get_y() + rect.get_height() / 2, val_fmt.format(val),
                        ha="right", va="center", fontsize=6.7, fontweight="bold", color="#0F172A")

    ax.set_yticks(y)
    ax.set_yticklabels(categories, fontsize=7.2, fontweight="bold", color="#1E293B")
    if xlim:
        ax.set_xlim(*xlim)
    else:
        lo = min(0.0, min(all_vals) * 1.24)
        hi = max(0.0, max(all_vals) * 1.22)
        ax.set_xlim(lo, hi)
    ax.axvline(0, color="#0B1E3B", linewidth=0.9, zorder=2)
    ax.grid(axis="x", color="#E2E8F0", linewidth=0.55, zorder=0)
    ax.tick_params(axis="x", labelsize=6.4, colors="#64748B")
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")

    fig.text(0.02, 0.955, title, fontsize=8.3, fontweight="bold", color="#0B1E3B",
             fontfamily=_resolve_title_font(), va="top")
    ax.legend(loc="upper left", bbox_to_anchor=(0.0, -0.14), ncol=min(len(keys), 3),
              frameon=False, fontsize=6.7, handlelength=1.1, columnspacing=1.2)
    fig.subplots_adjust(left=0.25, right=0.96, top=0.84, bottom=0.21)
    fig.savefig(out, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return str(out)


def save_donut_gauge(
    percent: float,
    label: str,
    out_path: str | Path,
    color: str = "#F59E0B",
    track: str = "#E2E8F0",
    figsize: tuple[float, float] = (1.5, 1.5),
) -> str:
    """Compact donut progress gauge with bold centered percentage."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    p = max(0.0, min(100.0, float(percent)))
    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    ax.pie([p, 100.0 - p], startangle=90, counterclock=False,
           colors=[color, track], wedgeprops=dict(width=0.27, edgecolor="#FFFFFF", lw=1.0))
    ax.text(0, 0.05, f"{p:.0f}%", ha="center", va="center", fontsize=13.5,
            fontweight="bold", color="#0B1E3B", fontfamily=_resolve_title_font())
    if label:
        ax.text(0, -0.26, label, ha="center", va="center", fontsize=6.0,
                fontweight="bold", color="#64748B")
    fig.subplots_adjust(left=0.02, right=0.98, top=0.98, bottom=0.02)
    fig.savefig(out, dpi=300, transparent=True)
    plt.close(fig)
    return str(out)


def save_pie_breakdown(
    labels: list[str],
    values: list[float],
    out_path: str | Path,
    colors: list[str] | None = None,
    figsize: tuple[float, float] = (4.1, 1.85),
) -> str:
    """Compact issue-breakdown pie chart with direct % slices and clean right legend."""
    _apply_rc()
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    palette = colors or ["#0B1E3B", "#1D4ED8", "#0EA5E9", "#F59E0B", "#DC2626", "#16A34A"][: len(values)]
    fig, ax = plt.subplots(figsize=figsize, dpi=300)
    wedges, _, autotexts = ax.pie(
        values, colors=palette, startangle=90, counterclock=False,
        autopct=lambda pct: f"{pct:.0f}%" if pct >= 8 else "",
        pctdistance=0.66, wedgeprops=dict(edgecolor="#FFFFFF", lw=0.9),
    )
    for t in autotexts:
        t.set_color("#FFFFFF")
        t.set_fontsize(6.4)
        t.set_fontweight("bold")
    ax.legend(wedges, labels, loc="center left", bbox_to_anchor=(1.04, 0.5),
              frameon=False, fontsize=7.6, handlelength=1.2, labelspacing=0.62)
    fig.subplots_adjust(left=0.02, right=0.42, top=0.96, bottom=0.04)
    fig.savefig(out, dpi=300, transparent=True)
    plt.close(fig)
    return str(out)
