import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
ax.plot([0, 2], [0, 0], color="k")
for x, label in [(0, "~"), (2.3, ""), (2.7, "")]:
    ax.add_patch(plt.Circle((x, 0), 0.3, fill=False, lw=2))
    ax.text(x, 0, label, ha="center", va="center")
ax.plot([3, 4], [0, 0], color="k")
ax.plot([4, 4], [-1.2, 1.2], color="k", lw=5)
for i in [-0.8, 0, 0.8]:
    ax.arrow(4, i, 1.2, 0, head_width=0.15, color="k")
ax.text(-0.3, 0.55, "Grid")
ax.text(1.45, 0.55, "Transformer")
ax.text(4.3, 1.1, "Feeders")
ax.set_aspect("equal")
ax.axis("off")
ax.set_title("Single-line diagram", loc="left")
