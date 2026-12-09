"""Publication-grade 300-DPI Micro-Chart generators aligned with native-report-ppt design tokens.

Replaces crude raw-rectangle bar doodles and 2-stick lines inside K06/comparison cards
with clean Matplotlib micro-charts (L-axes, smooth curves, shaded bands, dashed thresholds).
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = Path(__file__).resolve().parents[1]
TOKENS = json.loads((ROOT / "assets/design-tokens.json").read_text(encoding="utf-8"))
COLORS = TOKENS["colors"]

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Arial"]
plt.rcParams["axes.unicode_minus"] = False

NAVY = "#" + COLORS["navy"]
BLUE = "#" + COLORS["active_blue"]
RED = "#" + COLORS["red"]
MUTED = "#" + COLORS["muted"]
LIGHT_BLUE = "#" + COLORS.get("soft_blue_tag", "DCE8F7")
LIGHT_RED = "#FADBD8"


def _style_l_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#8A99B0")
    ax.spines["bottom"].set_color("#8A99B0")
    ax.spines["left"].set_linewidth(1.1)
    ax.spines["bottom"].set_linewidth(1.1)
    ax.set_xticks([])
    ax.set_yticks([])


def render_error_drift_chart(
    out_path,
    *,
    x_label="推演步长 t",
    y_label="累积误差",
    ok_label="短时稳定",
    bad_label="误差发散漂移",
    figsize=(3.4, 1.55),
    dpi=300,
):
    """Render an exponential error-drift curve with expanding confidence band and threshold."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    t = np.linspace(0, 10, 200)
    err = 0.08 + 0.015 * np.exp(0.41 * t)
    spread = 0.03 + 0.012 * np.exp(0.37 * t)
    mask_ok, mask_bad = t <= 4.5, t >= 4.4

    ax.fill_between(t[mask_ok], np.maximum(0, err[mask_ok] - spread[mask_ok]),
                    err[mask_ok] + spread[mask_ok], color=LIGHT_BLUE, alpha=0.85)
    ax.fill_between(t[mask_bad], np.maximum(0, err[mask_bad] - spread[mask_bad]),
                    err[mask_bad] + spread[mask_bad], color=LIGHT_RED, alpha=0.75)
    ax.plot(t[mask_ok], err[mask_ok], color=BLUE, lw=2.4)
    ax.plot(t[mask_bad], err[mask_bad], color=RED, lw=2.6)
    ax.axvline(4.5, color="#999999", ls="--", lw=1.0)
    ax.scatter([9.6], [err[-8]], color=RED, s=28, zorder=5)

    ax.text(2.2, 0.72, ok_label, fontsize=8.5, color=BLUE, ha="center", fontweight="bold")
    ax.text(7.5, 1.38, bad_label, fontsize=8.8, color=RED, ha="center", fontweight="bold")
    ax.set_xlabel(x_label, fontsize=8.5, color=MUTED, labelpad=2)
    ax.set_ylabel(y_label, fontsize=8.5, color=MUTED, labelpad=2)
    ax.set_xlim(0, 10.3)
    ax.set_ylim(0, 1.68)
    _style_l_axes(ax)
    plt.tight_layout(pad=0.35)
    fig.savefig(out_path, dpi=dpi)
    plt.close(fig)
    return out_path


def render_trajectory_drift_chart(
    out_path,
    *,
    ok_label="动力学可行轨迹",
    bad_label="越界/失真推演",
    figsize=(3.4, 1.55),
    dpi=300,
):
    """Render a curved BEV road lane comparing physics-valid vs distorted trajectory."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#F7FAFE")

    s = np.linspace(0, 10, 200)
    lane_center = 0.55 * np.sin(0.28 * s)
    ax.fill_between(s, lane_center - 0.58, lane_center + 0.58, color="#E8EFF8", zorder=1)
    ax.plot(s, lane_center + 0.58, color="#8FA3BF", lw=1.2, zorder=2)
    ax.plot(s, lane_center - 0.58, color="#8FA3BF", lw=1.2, zorder=2)
    ax.plot(s, lane_center, color="#A8B8CE", lw=1.0, ls="--", zorder=2)

    y_ok = lane_center + 0.12 * np.tanh((s - 3.5) / 1.8) - 0.12
    ax.plot(s, y_ok, color=BLUE, lw=2.6, zorder=4)
    ax.annotate("", xy=(9.9, y_ok[-1]), xytext=(9.2, y_ok[-15]),
                arrowprops=dict(arrowstyle="->", color=BLUE, lw=2.2), zorder=5)

    y_bad = lane_center - 0.08 - 0.011 * np.maximum(0, s - 2.2) ** 2.15
    ax.plot(s, y_bad, color=RED, lw=2.3, ls="--", zorder=4)
    ax.annotate("", xy=(9.7, y_bad[-6]), xytext=(9.0, y_bad[-20]),
                arrowprops=dict(arrowstyle="->", color=RED, lw=2.0), zorder=5)

    ax.scatter([0.4], [y_ok[8]], color=NAVY, s=42, marker="s", zorder=6)
    ax.text(6.6, 0.78, ok_label, fontsize=8.3, color=BLUE, ha="center", fontweight="bold")
    ax.text(7.0, -0.78, bad_label, fontsize=8.3, color=RED, ha="center", fontweight="bold")

    ax.set_xlim(0, 10.4)
    ax.set_ylim(-1.12, 1.18)
    for sp in ax.spines.values():
        sp.set_color("#C5D3E6")
        sp.set_linewidth(0.9)
    ax.set_xticks([])
    ax.set_yticks([])
    plt.tight_layout(pad=0.25)
    fig.savefig(out_path, dpi=dpi)
    plt.close(fig)
    return out_path


def render_long_tail_chart(
    out_path,
    *,
    x_label="场景罕见度",
    y_label="样本频次",
    head_label="常规安全日志\n(~99%)",
    tail_label="高危长尾 (<1%)",
    figsize=(3.4, 1.55),
    dpi=300,
):
    """Render a smooth power-law decay curve highlighting the rare long-tail region."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    x = np.linspace(0.15, 10, 300)
    y = 1.45 * np.exp(-0.52 * x) + 0.05
    cut = 5.4
    m_head, m_tail = x <= cut, x >= cut

    ax.fill_between(x[m_head], 0, y[m_head], color=LIGHT_BLUE, alpha=0.9)
    ax.plot(x[m_head], y[m_head], color=BLUE, lw=2.4)
    ax.fill_between(x[m_tail], 0, y[m_tail], color=LIGHT_RED, alpha=0.9)
    ax.plot(x[m_tail], y[m_tail], color=RED, lw=2.4)
    ax.axvline(cut, color="#999999", ls="--", lw=1.0)

    ax.text(2.4, 0.92, head_label, fontsize=8.3, color=BLUE, ha="center", fontweight="bold")
    ax.annotate(tail_label, xy=(7.8, 0.12), xytext=(7.6, 0.78),
                ha="center", fontsize=8.5, color=RED, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4))

    ax.set_xlabel(x_label, fontsize=8.5, color=MUTED, labelpad=2)
    ax.set_ylabel(y_label, fontsize=8.5, color=MUTED, labelpad=2)
    ax.set_xlim(0, 10.3)
    ax.set_ylim(0, 1.55)
    _style_l_axes(ax)
    plt.tight_layout(pad=0.35)
    fig.savefig(out_path, dpi=dpi)
    plt.close(fig)
    return out_path
