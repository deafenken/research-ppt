"""Data plots in plain journal style (matplotlib). Give the figure size in slide pixels: a plot then drops onto the slide at 1:1 and its text matches the slide text.
Labels are English in Times New Roman; the numbered Chinese caption is live text on the slide, not part of the picture. Colours follow theme.use(); they are names, so call use() first."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.colors, matplotlib.pyplot as plt
from matplotlib import font_manager
import theme
SERIF = next((n for n in ("Times New Roman", "Liberation Serif", "Tinos") if n in {f.name for f in font_manager.fontManager.ttflist}), "DejaVu Serif")
B, O, G, R, K = "@p1", "@p2", "@p3", "@p4", "@p5"  # B our method, O the method compared with, G a second result of ours, R warning, K the only baseline
BASES = [dict(color="@q1", marker="s", ls="--"), dict(color="@q2", marker="D", ls="-."), dict(color="@q3", marker="^", ls=":")]  # several baselines: ax.plot(x, y, **BASES[i]); readable in black and white
for k, v in theme.T.items(): matplotlib.colors.get_named_colors_mapping()[k] = v
EDGE = dict(edgecolor="#222222", linewidth=.9)
plt.rcParams.update({"font.family": SERIF, "mathtext.fontset": "stix", "font.size": 17, "axes.labelsize": 18, "legend.fontsize": 16, "legend.frameon": False,
    "axes.linewidth": 1.1, "xtick.direction": "in", "ytick.direction": "in", "xtick.major.size": 5, "ytick.major.size": 5, "axes.axisbelow": True, "hatch.linewidth": .8})
def fig(w, h, *a, **k): return plt.subplots(*a, figsize=(w / 100, h / 100), layout="constrained", **k)
def clean(ax): ax.spines[["top", "right"]].set_visible(False)
def bar_labels(ax, bars, fmt="{:.1f}", dy=1.0): [ax.text(b.get_x() + b.get_width() / 2, b.get_height() + dy, fmt.format(b.get_height()), ha="center", va="bottom", fontsize=15) for b in bars]
def save(f, path): f.savefig(path, dpi=250, facecolor="white"); plt.close(f)
