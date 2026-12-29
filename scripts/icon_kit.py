"""Flat vector-style transparent PNG icon generator using Matplotlib patches.

Produces crisp 300-DPI duotone/outline icons without emojis or missing font glyphs.
"""
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.colors import to_rgba


def _soft(hex_color: str, alpha: float = 0.16):
    return to_rgba(hex_color, alpha)


def _setup_ax(size_in: float = 1.0):
    fig = plt.figure(figsize=(size_in, size_in), dpi=300)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.set_aspect("equal")
    ax.axis("off")
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    return fig, ax


def _draw_icon(name: str, ax, color: str, accent: str | None = None):
    acc = accent or color
    lw = 5.0
    if name == "target":
        ax.add_patch(patches.Circle((50, 50), 38, facecolor=_soft(color, 0.12), edgecolor=color, lw=lw))
        ax.add_patch(patches.Circle((50, 50), 23, facecolor="none", edgecolor=color, lw=lw - 0.6))
        ax.add_patch(patches.Circle((50, 50), 9, facecolor=acc, edgecolor=acc, lw=1))
        ax.plot([50, 82], [50, 82], color=acc, lw=lw - 0.6, solid_capstyle="round")
    elif name == "flask":
        pts = [(39, 86), (61, 86), (61, 60), (83, 20), (17, 20), (39, 60)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(color, 0.10), edgecolor=color, lw=lw, joinstyle="round"))
        liq = [(28, 39), (72, 39), (80, 22), (20, 22)]
        ax.add_patch(patches.Polygon(liq, closed=True, facecolor=_soft(acc, 0.35), edgecolor="none"))
        ax.plot([34, 66], [86, 86], color=color, lw=lw + 0.5, solid_capstyle="round")
        ax.add_patch(patches.Circle((44, 30), 3.6, facecolor=acc, edgecolor="none"))
        ax.add_patch(patches.Circle((59, 32), 2.5, facecolor=acc, edgecolor="none"))
    elif name == "chart_up":
        ax.plot([14, 14, 88], [84, 16, 16], color=color, lw=lw, solid_capstyle="round", solid_joinstyle="round")
        ax.add_patch(patches.Rectangle((24, 16), 12, 22, facecolor=_soft(color, 0.30), edgecolor=color, lw=2.8))
        ax.add_patch(patches.Rectangle((44, 16), 12, 38, facecolor=_soft(color, 0.45), edgecolor=color, lw=2.8))
        ax.add_patch(patches.Rectangle((64, 16), 12, 54, facecolor=_soft(acc, 0.70), edgecolor=acc, lw=2.8))
        ax.plot([24, 48, 76], [48, 62, 80], color=acc, lw=4.5, solid_capstyle="round")
        ax.add_patch(patches.Polygon([(79, 83), (67, 81), (77, 71)], closed=True, facecolor=acc, edgecolor="none"))
    elif name == "database":
        for y in (24, 46, 68):
            ax.add_patch(patches.Rectangle((20, y), 60, 12, facecolor=_soft(color, 0.14), edgecolor="none"))
            ax.plot([20, 20], [y, y + 12], color=color, lw=lw)
            ax.plot([80, 80], [y, y + 12], color=color, lw=lw)
            ax.add_patch(patches.Arc((50, y), 60, 18, theta1=180, theta2=360, color=color, lw=lw))
        ax.add_patch(patches.Ellipse((50, 80), 60, 18, facecolor=_soft(acc, 0.28), edgecolor=color, lw=lw))
    elif name == "layers":
        for i, y in enumerate((24, 42, 60)):
            pts = [(50, y + 16), (86, y), (50, y - 14), (14, y)]
            fill = _soft(acc, 0.28) if i == 2 else _soft(color, 0.12 + 0.06 * i)
            ec = acc if i == 2 else color
            ax.add_patch(patches.Polygon(pts, closed=True, facecolor=fill, edgecolor=ec, lw=lw - 0.5, joinstyle="round"))
    elif name == "leaf":
        t = np.linspace(0, 1, 80)
        x_up = 18 + 64 * t
        y_up = 20 + 62 * (t ** 0.75) + 18 * np.sin(np.pi * t)
        x_lo = 18 + 64 * t[::-1]
        y_lo = 20 + 62 * (t[::-1] ** 1.15) - 12 * np.sin(np.pi * t[::-1])
        xs = np.concatenate([x_up, x_lo])
        ys = np.concatenate([y_up, y_lo])
        ax.add_patch(patches.Polygon(np.column_stack([xs, ys]), closed=True, facecolor=_soft(acc, 0.25), edgecolor=color, lw=lw, joinstyle="round"))
        ax.plot([14, 72], [16, 74], color=color, lw=lw - 0.5, solid_capstyle="round")
        ax.plot([40, 42], [42, 60], color=color, lw=3.6, solid_capstyle="round")
        ax.plot([48, 64], [50, 48], color=color, lw=3.6, solid_capstyle="round")
    elif name == "globe":
        ax.add_patch(patches.Circle((50, 50), 37, facecolor=_soft(color, 0.12), edgecolor=color, lw=lw))
        ax.add_patch(patches.Ellipse((50, 50), 34, 74, facecolor="none", edgecolor=color, lw=3.8))
        ax.plot([13, 87], [50, 50], color=color, lw=3.8)
        ax.plot([20, 80], [32, 32], color=acc, lw=3.2)
        ax.plot([20, 80], [68, 68], color=acc, lw=3.2)
    elif name == "users":
        ax.add_patch(patches.Circle((40, 62), 14, facecolor=_soft(color, 0.22), edgecolor=color, lw=lw))
        ax.add_patch(patches.Arc((40, 18), 44, 48, theta1=0, theta2=180, color=color, lw=lw))
        ax.add_patch(patches.Circle((69, 57), 11, facecolor=_soft(acc, 0.25), edgecolor=acc, lw=lw - 0.8))
        ax.add_patch(patches.Arc((69, 18), 32, 38, theta1=0, theta2=135, color=acc, lw=lw - 0.8))
    elif name == "shield":
        pts = [(50, 88), (82, 74), (79, 41), (50, 12), (21, 41), (18, 74)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(color, 0.14), edgecolor=color, lw=lw, joinstyle="round"))
        ax.plot([36, 47, 65], [49, 38, 60], color=acc, lw=5.5, solid_capstyle="round", solid_joinstyle="round")
    elif name == "search":
        ax.add_patch(patches.Circle((43, 57), 26, facecolor=_soft(color, 0.14), edgecolor=color, lw=lw))
        ax.plot([62, 84], [38, 16], color=acc, lw=6.5, solid_capstyle="round")
    elif name == "book":
        ax.add_patch(patches.Rectangle((18, 18), 32, 64, facecolor=_soft(color, 0.12), edgecolor=color, lw=lw, joinstyle="round"))
        ax.add_patch(patches.Rectangle((50, 18), 32, 64, facecolor=_soft(acc, 0.18), edgecolor=color, lw=lw, joinstyle="round"))
        for y in (64, 50, 36):
            ax.plot([26, 42], [y, y], color=color, lw=3.4, solid_capstyle="round")
            ax.plot([58, 74], [y, y], color=acc, lw=3.4, solid_capstyle="round")
    elif name == "alert":
        pts = [(50, 86), (88, 18), (12, 18)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(acc, 0.18), edgecolor=color, lw=lw, joinstyle="round"))
        ax.plot([50, 50], [64, 39], color=color, lw=6.0, solid_capstyle="round")
        ax.add_patch(patches.Circle((50, 28), 3.8, facecolor=color, edgecolor="none"))
    elif name == "check":
        ax.add_patch(patches.Circle((50, 50), 37, facecolor=_soft(acc, 0.18), edgecolor=color, lw=lw))
        ax.plot([32, 45, 69], [50, 36, 65], color=acc, lw=6.2, solid_capstyle="round", solid_joinstyle="round")
    elif name == "clock":
        ax.add_patch(patches.Circle((50, 50), 37, facecolor=_soft(color, 0.12), edgecolor=color, lw=lw))
        ax.plot([50, 50, 69], [72, 50, 40], color=acc, lw=5.6, solid_capstyle="round", solid_joinstyle="round")
    elif name == "gear":
        angles = np.linspace(0, 2 * np.pi, 9)[:-1]
        for a in angles:
            cx = 50 + 34 * np.cos(a)
            cy = 50 + 34 * np.sin(a)
            ax.add_patch(patches.Circle((cx, cy), 8.2, facecolor=color, edgecolor="none"))
        ax.add_patch(patches.Circle((50, 50), 29, facecolor=_soft(color, 0.18), edgecolor=color, lw=lw))
        ax.add_patch(patches.Circle((50, 50), 13, facecolor="#FFFFFF", edgecolor=acc, lw=lw - 0.5))
    elif name == "lightbulb":
        ax.add_patch(patches.Circle((50, 61), 25, facecolor=_soft(acc, 0.25), edgecolor=color, lw=lw))
        ax.add_patch(patches.Rectangle((39, 25), 22, 13, facecolor=_soft(color, 0.18), edgecolor=color, lw=lw - 0.5))
        ax.plot([40, 60], [16, 16], color=color, lw=lw, solid_capstyle="round")
        ax.plot([50, 50], [45, 64], color=acc, lw=4.0, solid_capstyle="round")
    elif name == "gavel":
        # Tilted hammer head + handle + sound block
        head = patches.Rectangle((22, 54), 34, 16, angle=-32, facecolor=color, edgecolor=color, lw=2, joinstyle="round")
        ax.add_patch(head)
        ax.plot([42, 76], [52, 24], color=acc, lw=6.5, solid_capstyle="round")
        ax.add_patch(patches.Rectangle((14, 16), 34, 10, facecolor=_soft(color, 0.45), edgecolor=color, lw=3.0))
    elif name == "camera":
        ax.add_patch(patches.Rectangle((14, 24), 72, 46, facecolor=_soft(color, 0.16), edgecolor=color, lw=lw, joinstyle="round"))
        ax.add_patch(patches.Polygon([(34, 70), (41, 82), (59, 82), (66, 70)], closed=True, facecolor=_soft(color, 0.22), edgecolor=color, lw=lw - 0.5))
        ax.add_patch(patches.Circle((50, 47), 14, facecolor="none", edgecolor=acc, lw=lw - 0.4))
        ax.add_patch(patches.Circle((50, 47), 5.5, facecolor=acc, edgecolor="none"))
    elif name == "document":
        pts = [(22, 14), (78, 14), (78, 70), (62, 86), (22, 86)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(color, 0.14), edgecolor=color, lw=lw, joinstyle="round"))
        ax.add_patch(patches.Polygon([(62, 86), (62, 70), (78, 70)], closed=True, facecolor=_soft(acc, 0.35), edgecolor=color, lw=3.2))
        for y in (58, 44, 30):
            ax.plot([33, 66], [y, y], color=acc if y == 58 else color, lw=4.0, solid_capstyle="round")
    elif name == "building":
        ax.add_patch(patches.Polygon([(16, 68), (50, 86), (84, 68)], closed=True, facecolor=_soft(color, 0.25), edgecolor=color, lw=lw, joinstyle="round"))
        ax.plot([14, 86], [22, 22], color=color, lw=lw, solid_capstyle="round")
        ax.plot([18, 82], [14, 14], color=acc, lw=lw - 0.5, solid_capstyle="round")
        for x in (28, 43, 57, 72):
            ax.plot([x, x], [24, 66], color=color, lw=5.5, solid_capstyle="round")
    elif name == "network":
        nodes = [(50, 78), (22, 32), (78, 32), (50, 48)]
        for i in range(3):
            ax.plot([nodes[3][0], nodes[i][0]], [nodes[3][1], nodes[i][1]], color=color, lw=4.0)
        ax.plot([22, 78], [32, 32], color=acc, lw=3.2, linestyle="--")
        for idx, (nx, ny) in enumerate(nodes):
            r = 10.5 if idx == 3 else 9.0
            ax.add_patch(patches.Circle((nx, ny), r, facecolor=acc if idx == 3 else _soft(color, 0.25), edgecolor=color, lw=lw - 0.5))
    elif name == "water":
        # Classic pointed teardrop with crisp curved bottom belly
        t_left = np.linspace(np.pi, 1.5 * np.pi, 30)
        # Build smooth Bezier-like teardrop polygon
        pts = [(50, 88)]
        # Right curve down from tip to belly
        for s in np.linspace(0, 1, 22):
            x = 50 + 29 * np.sin(s * np.pi * 0.52)
            y = 88 - 50 * (s ** 0.85)
            pts.append((x, y))
        # Bottom semicircle
        for ang in np.linspace(0, -np.pi, 32):
            pts.append((50 + 29 * np.cos(ang), 38 + 24 * np.sin(ang)))
        # Left curve back up to tip
        for s in np.linspace(1, 0, 22):
            x = 50 - 29 * np.sin(s * np.pi * 0.52)
            y = 88 - 50 * (s ** 0.85)
            pts.append((x, y))
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(acc, 0.30), edgecolor=color, lw=lw, joinstyle="round"))
        ax.add_patch(patches.Arc((48, 37), 28, 22, theta1=195, theta2=255, color=color, lw=3.8, capstyle="round"))
    elif name == "handshake":
        ax.plot([14, 34, 52, 66, 86], [56, 70, 56, 70, 56], color=color, lw=lw + 0.5, solid_capstyle="round", solid_joinstyle="round")
        ax.plot([18, 42, 58, 82], [44, 24, 24, 44], color=acc, lw=lw, solid_capstyle="round", solid_joinstyle="round")
        ax.plot([36, 48], [36, 48], color=color, lw=4.2, solid_capstyle="round")
        ax.plot([46, 58], [30, 42], color=color, lw=4.2, solid_capstyle="round")
    elif name == "scales":
        ax.plot([50, 50], [18, 80], color=color, lw=lw, solid_capstyle="round")
        ax.plot([28, 72], [18, 18], color=color, lw=lw, solid_capstyle="round")
        ax.plot([20, 80], [68, 68], color=acc, lw=lw - 0.5, solid_capstyle="round")
        for cx in (24, 76):
            ax.plot([cx, cx - 10], [68, 44], color=color, lw=3.0)
            ax.plot([cx, cx + 10], [68, 44], color=color, lw=3.0)
            ax.add_patch(patches.Arc((cx, 44), 22, 16, theta1=180, theta2=360, color=acc, lw=4.5))
    elif name == "cpu":
        ax.add_patch(patches.Rectangle((26, 26), 48, 48, facecolor=_soft(color, 0.16), edgecolor=color, lw=lw, joinstyle="round"))
        ax.add_patch(patches.Rectangle((38, 38), 24, 24, facecolor=_soft(acc, 0.35), edgecolor=acc, lw=3.8))
        for p in (36, 50, 64):
            ax.plot([p, p], [12, 26], color=color, lw=4.0, solid_capstyle="round")
            ax.plot([p, p], [74, 88], color=color, lw=4.0, solid_capstyle="round")
            ax.plot([12, 26], [p, p], color=color, lw=4.0, solid_capstyle="round")
            ax.plot([74, 88], [p, p], color=color, lw=4.0, solid_capstyle="round")
    elif name == "bolt":
        pts = [(56, 88), (22, 46), (48, 46), (42, 12), (78, 54), (52, 54)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(acc, 0.30), edgecolor=color, lw=lw - 0.5, joinstyle="round"))
    elif name == "crown":
        pts = [(16, 26), (18, 66), (36, 46), (50, 74), (64, 46), (82, 66), (84, 26)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(acc, 0.30), edgecolor=color, lw=lw, joinstyle="round"))
        ax.plot([16, 84], [18, 18], color=acc, lw=5.5, solid_capstyle="round")
    elif name == "flag":
        ax.plot([26, 26], [14, 86], color=color, lw=lw + 0.5, solid_capstyle="round")
        pts = [(26, 82), (80, 70), (66, 56), (80, 42), (26, 42)]
        ax.add_patch(patches.Polygon(pts, closed=True, facecolor=_soft(acc, 0.30), edgecolor=color, lw=lw - 0.4, joinstyle="round"))
    else:
        raise ValueError(f"Unknown icon '{name}'. Available: {sorted(AVAILABLE_ICONS)}")


AVAILABLE_ICONS = {
    "target", "flask", "chart_up", "database", "layers", "leaf", "globe",
    "users", "shield", "search", "book", "alert", "check", "clock", "gear", "lightbulb",
    "gavel", "camera", "document", "building", "network", "water", "handshake",
    "scales", "cpu", "bolt", "crown", "flag",
}


def save_icon(name: str, out_path: str | Path, color: str = "#0F2B5B", accent: str | None = None, size_in: float = 0.9) -> str:
    """Render a crisp 300-DPI transparent PNG icon and return its path string."""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig, ax = _setup_ax(size_in=size_in)
    _draw_icon(name, ax, color=color, accent=accent)
    fig.savefig(out, dpi=300, transparent=True, bbox_inches=None, pad_inches=0)
    plt.close(fig)
    return str(out)


def save_medallion_icon(
    name: str,
    out_path: str | Path,
    bg_color: str = "#1D4ED8",
    icon_color: str = "#FFFFFF",
    border_color: str | None = None,
    border_lw: float = 3.0,
    size_in: float = 0.9,
) -> str:
    """Render a solid circular medallion badge containing a crisp centered icon."""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig = plt.figure(figsize=(size_in, size_in), dpi=300)
    ax_bg = fig.add_axes([0, 0, 1, 1])
    ax_bg.set_xlim(0, 100)
    ax_bg.set_ylim(0, 100)
    ax_bg.set_aspect("equal")
    ax_bg.axis("off")
    fig.patch.set_alpha(0.0)
    ax_bg.patch.set_alpha(0.0)
    ec = border_color or bg_color
    ax_bg.add_patch(patches.Circle((50, 50), 46, facecolor=bg_color, edgecolor=ec, lw=border_lw if border_color else 0))

    ax_ic = fig.add_axes([0.21, 0.21, 0.58, 0.58])
    ax_ic.set_xlim(0, 100)
    ax_ic.set_ylim(0, 100)
    ax_ic.set_aspect("equal")
    ax_ic.axis("off")
    ax_ic.patch.set_alpha(0.0)
    _draw_icon(name, ax_ic, color=icon_color, accent=icon_color)

    fig.savefig(out, dpi=300, transparent=True, bbox_inches=None, pad_inches=0)
    plt.close(fig)
    return str(out)
