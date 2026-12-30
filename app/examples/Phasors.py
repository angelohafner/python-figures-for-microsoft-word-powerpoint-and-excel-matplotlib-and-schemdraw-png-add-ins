import numpy as np
import matplotlib.pyplot as plt

# Balanced positive-sequence phase voltages, normalized.
fig, ax = plt.subplots(figsize=(5.6, 4.0))
theta = np.linspace(0, 2 * np.pi, 361)
ax.plot(np.cos(theta), np.sin(theta), ":", color="0.6", lw=1)
ax.axhline(0, color="0.8", lw=1)
ax.axvline(0, color="0.8", lw=1)
colors = plt.rcParams["axes.prop_cycle"].by_key()["color"]
for name, angle, color in zip("ABC", [0, -120, 120], colors):
    x, y = np.cos(np.deg2rad(angle)), np.sin(np.deg2rad(angle))
    ax.annotate("", xy=(x, y), xytext=(0, 0),
                arrowprops=dict(arrowstyle="-|>", color=color, lw=2.5))
    ax.text(1.2*x, 1.2*y, f"{name}  {angle}°", ha="center", va="center", color=color)
ax.set(aspect="equal", xlim=(-1.55, 1.55), ylim=(-1.25, 1.25))
ax.axis("off")
