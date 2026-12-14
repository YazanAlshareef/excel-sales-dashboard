"""Draws screenshots/overview.png: the six KPI cards and four charts, from the cleaned data.

This is a picture drawn from the same numbers as the Dashboard sheet, not a screenshot of Excel.
Needs matplotlib (pip install -r requirements-images.txt). Usage: python scripts/make_overview_image.py [out.png]
"""
import sys
from pathlib import Path

import matplotlib
from overview import overview

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch  # noqa: E402

BG, CARD, FG, MUTED, GRID = "#0f172a", "#1e293b", "#f1f5f9", "#94a3b8", "#334155"
BLUE, TEAL, VIOLET, ORANGE = "#60a5fa", "#2dd4bf", "#c084fc", "#fb923c"
OUT = Path(__file__).resolve().parent.parent / "screenshots" / "overview.png"


def money(v):
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def style(ax, title):
    ax.set_facecolor(CARD)
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(colors=MUTED, labelsize=9, length=0)
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)
    ax.set_title(title, color=FG, fontsize=13, fontweight="bold", loc="left", pad=12)


def draw(out=OUT):
    o = overview()
    fig = plt.figure(figsize=(16, 9), dpi=120, facecolor=BG)
    fig.text(0.04, 0.93, "Sales Operations Dashboard", color=FG, fontsize=26, fontweight="bold")
    fig.text(0.04, 0.895, "UCI Online Retail sample, 400 invoices, cleaned with rules R01 to R09. All filters on All, metric Revenue.",
             color=MUTED, fontsize=11)

    cards = [("NET REVENUE", money(o["net"]), BLUE), ("SALES REVENUE", money(o["sales"]), TEAL),
             ("RETURNS VALUE", money(o["returns"]), ORANGE), ("ORDERS", f"{o['orders']:,}", VIOLET),
             ("AVG ORDER VALUE", f"{o['aov']:,.2f}", BLUE), ("RETURN RATE", f"{o['return_rate']:.1%}", ORANGE)]
    x0, w, gap = 0.04, 0.1475, 0.0125
    for i, (lab, val, col) in enumerate(cards):
        x = x0 + i * (w + gap)
        fig.add_artist(FancyBboxPatch((x, 0.76), w, 0.105, boxstyle="round,pad=0,rounding_size=0.008",
                                      transform=fig.transFigure, facecolor=CARD, edgecolor="none"))
        fig.add_artist(plt.Rectangle((x, 0.76), 0.004, 0.105, transform=fig.transFigure, facecolor=col, edgecolor="none"))
        fig.text(x + 0.015, 0.83, lab, color=MUTED, fontsize=10, fontweight="bold")
        fig.text(x + 0.015, 0.78, val, color=FG, fontsize=22, fontweight="bold")

    m = o["monthly"]
    ax1 = fig.add_axes((0.06, 0.47, 0.40, 0.25))
    style(ax1, "Net revenue by month")
    ax1.bar(m.index, m.revenue, color=BLUE, width=0.62)
    ax1.set_ylim(0, m.revenue.max() * 1.15)
    ax1.set_yticks(ax1.get_yticks())
    ax1.set_yticklabels([f"{t:,.0f}" for t in ax1.get_yticks()])
    plt.setp(ax1.get_xticklabels(), rotation=45, ha="right")
    peak = m.revenue.idxmax()
    ax1.annotate(f"{m.revenue.max():,.0f}", (list(m.index).index(peak), m.revenue.max()), ha="center", va="bottom",
                 color=FG, fontsize=10, xytext=(0, 4), textcoords="offset points")

    p = o["products"].iloc[::-1]
    ax2 = fig.add_axes((0.70, 0.47, 0.26, 0.25))
    style(ax2, "Top 10 products")
    ax2.grid(False)
    ax2.barh(p.desc, p.value, color=TEAL, height=0.62)
    for y, v in enumerate(p.value):
        ax2.text(v, y, f"  {v:,.0f}", va="center", color=FG, fontsize=9)
    ax2.set_xlim(0, p.value.max() * 1.18)
    ax2.set_xticks([])

    c = o["countries"].iloc[::-1]
    ax3 = fig.add_axes((0.12, 0.10, 0.34, 0.26))
    style(ax3, "Top countries outside the UK")
    ax3.grid(False)
    ax3.barh(c.index, c.values, color=VIOLET, height=0.62)
    for y, v in enumerate(c.values):
        ax3.text(v, y, f"  {v:,.0f}", va="center", color=FG, fontsize=9)
    ax3.set_xlim(0, c.max() * 1.15)
    ax3.set_xticks([])

    ax4 = fig.add_axes((0.60, 0.20, 0.36, 0.16))
    style(ax4, "Orders by month")
    ax4.plot(m.index, m.orders, color=ORANGE, linewidth=3, marker="o", markersize=6)
    plt.setp(ax4.get_xticklabels(), rotation=45, ha="right")
    ax4.set_ylim(0, m.orders.max() * 1.15)

    fig.text(0.96, 0.018, "Drawn from the same cleaned data as the workbook (scripts/make_overview_image.py). Not a screenshot of Excel.",
             color=MUTED, fontsize=8.5, ha="right")
    fig.savefig(out, facecolor=BG)
    plt.close(fig)


if __name__ == "__main__":
    draw(Path(sys.argv[1]) if len(sys.argv) > 1 else OUT)
    print("wrote", sys.argv[1] if len(sys.argv) > 1 else OUT)
