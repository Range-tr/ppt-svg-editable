"""Draws biology-figure.svg and flowchart.svg. All data is invented.

Needs: pip install matplotlib numpy
"""
import os
import re
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon

HERE = os.path.dirname(os.path.abspath(__file__))
plt.rcParams.update({
    "svg.fonttype": "none", "svg.hashsalt": "ppt-svg-editable", "font.family": "Arial", "font.size": 11,
    "axes.spines.top": False, "axes.spines.right": False, "axes.linewidth": 1.1,
})
TEAL, CORAL, GOLD, NAVY, GREY = "#2A9D8F", "#E76F51", "#E9B44C", "#264653", "#9AA5B1"


def save(fig, name):
    path = os.path.join(HERE, name)
    fig.savefig(path, metadata={"Date": None, "Creator": None})
    plt.close(fig)
    # PowerPoint ignores the CSS "font" shorthand, so write it out as separate properties.
    with open(path, encoding="utf-8") as f:
        svg = f.read()

    def expand(m):
        words, size, family = m.groups()
        out = f"font-size: {size}; font-family: {family}"
        for w in words.split():
            out += f"; font-style: {w}" if w in ("italic", "oblique") else f"; font-weight: {w}"
        return out

    svg = re.sub(r"font: ([a-z0-9 ]*?)([\d.]+px) ([^;\"]+)", expand, svg)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(svg)


def biology():
    rng = np.random.default_rng(7)
    fig, ax = plt.subplots(2, 2, figsize=(11, 7.2))
    fig.subplots_adjust(left=.075, right=.965, top=.93, bottom=.085, wspace=.27, hspace=.42)
    a, b, c, d = ax.flat

    t = np.linspace(0, 24, 49)
    for temp, top, rate, mid, col in ((37, 1.9, .75, 6.5, CORAL), (30, 1.55, .55, 9.5, GOLD), (25, 1.05, .42, 13, TEAL)):
        y = top / (1 + np.exp(-rate * (t - mid))) + .04
        a.fill_between(t, y * .93, y * 1.07, color=col, alpha=.22, lw=0)
        a.plot(t, y, color=col, lw=2.6)
        a.text(24.3, y[-1], f"{temp} °C", color=col, va="center", weight="bold")
    a.set(xlim=(0, 24), ylim=(0, 2.2), xlabel="Time (h)", ylabel="Optical density", xticks=range(0, 25, 6))
    a.set_title("Bacterial growth", weight="bold")

    names, vals = ["Control", "Low", "Medium", "High"], [1, 1.8, 3.1, 4.4]
    for i, (v, col) in enumerate(zip(vals, (GREY, TEAL, GOLD, CORAL))):
        b.bar(i, v, .62, color=col)
        b.errorbar(i, v, yerr=.1 + .06 * v, color=NAVY, capsize=4, lw=1.3)
        b.scatter(i + np.array([-.16, 0, .16]), v + np.array([-.14, .1, .03]), s=16, color="white", edgecolor=NAVY, lw=.9, zorder=3)
    b.plot([0, 0, 3, 3], [5.15, 5.3, 5.3, 5.15], color=NAVY, lw=1.1)
    b.text(1.5, 5.32, "***", ha="center", weight="bold")
    b.set(ylim=(0, 6), ylabel="Relative expression", xticks=range(4), xticklabels=names)
    b.set_title("Dose response", weight="bold")

    genes = ["geneA", "geneB", "geneC", "geneD", "geneE", "geneF"]
    base = np.linspace(-1.6, 1.6, 6)[:, None] * np.linspace(-1, 1, 8)[None, :] + rng.normal(0, .3, (6, 8))
    cmap = matplotlib.colors.LinearSegmentedColormap.from_list("x", [TEAL, "#F7F5EF", CORAL])
    for i in range(6):
        for j in range(8):
            c.add_patch(plt.Rectangle((j + .04, i + .04), .92, .92, color=cmap((base[i, j] + 2) / 4), lw=0))
    c.set(xlim=(0, 8), ylim=(6, 0), xticks=np.arange(8) + .5, yticks=np.arange(6) + .5, xticklabels=[f"S{k + 1}" for k in range(8)])
    c.set_yticklabels(genes, style="italic")
    c.tick_params(length=0)
    for s in c.spines.values():
        s.set_visible(False)
    c.set_title("Expression heat map", weight="bold")

    for (x, y), n, col, lab in (((-2.1, 1.2), 26, TEAL, "Type I"), ((1.9, 1.7), 26, CORAL, "Type II"), ((.2, -1.7), 26, GOLD, "Type III")):
        p = rng.normal((x, y), (.62, .5), (n, 2))
        d.scatter(p[:, 0], p[:, 1], s=34, color=col, edgecolor="white", lw=.7)
        d.text(x, y + 1.35, lab, color=col, weight="bold", ha="center")
    d.set(xlim=(-4.2, 4.2), ylim=(-3.4, 3.8), xlabel="PC1 (48%)", ylabel="PC2 (21%)")
    d.set_title("Cell clusters", weight="bold")
    for x, l in zip((a, b, c, d), "abcd"):
        x.text(-.13, 1.06, l, transform=x.transAxes, fontsize=16, weight="bold")
    save(fig, "biology-figure.svg")


def flowchart():
    fig = plt.figure(figsize=(12, 6.4))
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set(xlim=(0, 1200), ylim=(640, 0))
    ax.axis("off")
    ax.text(600, 48, "Training an image classifier", ha="center", va="center", fontsize=22, weight="bold", color=NAVY)
    ax.text(600, 82, "from raw photos to a deployed model", ha="center", va="center", fontsize=12.5, color="#6B7785")

    def panel(x, w, col, label):
        ax.add_patch(FancyBboxPatch((x, 120), w, 480, boxstyle="round,pad=0,rounding_size=18", fc=col, ec="none", alpha=.13))
        ax.text(x + w / 2, 147, label, ha="center", va="center", weight="bold", color=col, fontsize=13)

    def box(x, y, w, h, col, head, sub):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=12", fc=col, ec="none"))
        ax.text(x + w / 2, y + h / 2 - 11, head, ha="center", va="center", color="white", weight="bold", fontsize=13.5)
        ax.text(x + w / 2, y + h / 2 + 13, sub, ha="center", va="center", color="white", fontsize=10.5)

    def arrow(p, q, col=NAVY, bend=0):
        ax.add_patch(FancyArrowPatch(p, q, arrowstyle="-|>", mutation_scale=17, lw=2, color=col, shrinkA=0, shrinkB=0,
                                     connectionstyle=f"arc3,rad={bend}"))

    panel(30, 260, TEAL, "1  Data")
    panel(320, 500, "#4C6FBF", "2  Model")
    panel(850, 320, CORAL, "3  Release")
    box(60, 180, 200, 84, TEAL, "Collect images", "12,000 photos")
    box(60, 320, 200, 84, TEAL, "Clean and label", "10 classes")
    box(60, 460, 200, 84, TEAL, "Split", "80% train / 20% test")
    arrow((160, 264), (160, 319))
    arrow((160, 404), (160, 459))

    layers = ((390, 3, TEAL), (500, 5, "#4C6FBF"), (610, 5, "#4C6FBF"), (720, 3, GOLD))
    pts = [[(x, 285 + (k - (n - 1) / 2) * 44) for k in range(n)] for x, n, _ in layers]
    for l, r in zip(pts, pts[1:]):
        for p in l:
            for q in r:
                ax.plot([p[0], q[0]], [p[1], q[1]], color="#B4BFD4", lw=.9, zorder=1)
    for ps, (_, _, col) in zip(pts, layers):
        for x, y in ps:
            ax.add_patch(plt.Circle((x, y), 14, fc=col, ec="white", lw=2, zorder=2))
    for x, s in ((390, "Input"), (555, "Hidden layers"), (720, "Output")):
        ax.text(x, 410, s, ha="center", va="center", color=NAVY, fontsize=11.5)
    box(350, 460, 200, 84, "#4C6FBF", "Train", "30 epochs")
    box(590, 460, 200, 84, "#4C6FBF", "Validate", "every epoch")
    arrow((260, 502), (349, 502))
    arrow((550, 502), (589, 502))
    arrow((450, 459), (450, 425))

    ax.add_patch(Polygon([(1010, 445), (1115, 502), (1010, 559), (905, 502)], fc=GOLD, ec="none"))
    ax.text(1010, 502, "Accuracy\n> 95%?", ha="center", va="center", weight="bold", color=NAVY, fontsize=12)
    box(910, 320, 200, 84, CORAL, "Deploy", "web and mobile")
    box(910, 180, 200, 84, CORAL, "Monitor", "collect feedback")
    arrow((790, 502), (904, 502))
    arrow((1010, 445), (1010, 405))
    arrow((1010, 320), (1010, 265))
    ax.text(1026, 426, "Yes", color=TEAL, weight="bold", va="center")
    ax.plot([1010, 1010, 450], [559, 578, 578], color=CORAL, lw=2)
    arrow((450, 578), (450, 545), CORAL)
    ax.text(700, 565, "No: tune and retrain", color=CORAL, weight="bold", ha="center", va="center", fontsize=10.5)
    save(fig, "flowchart.svg")


biology()
flowchart()
