"""Figures complémentaires pour les slides, tracées à partir de results/summary.json (même style que le notebook).

    python slides/make_slide_figures.py
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = Path(__file__).resolve().parents[1]
summary = ROOT / "results" / "summary.json"
if not summary.exists():
    summary = ROOT / "results" / "summary_cpu.json"
d = json.loads(summary.read_text().replace("NaN", "null"))
rob = d["rf_robustness"]
before, after = rob["biaisée"], rob["débiaisée (sans var. sensibles + reweighing)"]

RED, GREEN = "#C8553D", "#2A7F62"
plt.rcParams.update({"font.size": 11, "axes.spines.top": False, "axes.spines.right": False})

metrics = ["SPD_age", "EOD_age", "SPD_sex", "EOD_sex"]
labels = ["SPD âge", "EOD âge", "SPD sexe", "EOD sexe"]
x = np.arange(len(metrics))
fig, ax = plt.subplots(figsize=(8.7, 4.6))
for off, res, col, lab in [(-0.19, before, RED, "Biaisée (avant)"), (0.19, after, GREEN, "Débiaisée (après)")]:
    vals = [res[f"{m}_mean"] for m in metrics]
    errs = [res[f"{m}_std"] for m in metrics]
    bars = ax.bar(x + off, vals, 0.38, color=col, label=lab, yerr=errs, capsize=3, error_kw={"lw": 0.8, "ecolor": "#5B6770"})
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v - 0.012 if v < 0 else v + 0.006, f"{v:+.2f}".replace(".", ","),
                ha="center", va="top" if v < 0 else "bottom", fontsize=10)
ax.axhline(0, color="black", lw=0.8)
ax.set_xticks(x, labels)
ax.set_ylabel("Écart défavorisé − favorisé (0 = équité)")
ax.set_title("Forêt aléatoire : moyenne sur 10 découpages (± écart-type)")
ax.legend(frameon=False, loc="lower right")
plt.tight_layout()
out = ROOT / "figures" / "rf_robustness.png"
plt.savefig(out, dpi=150, bbox_inches="tight")
print("Écrit :", out)
