import numpy as np
import matplotlib.pyplot as plt

# Replace these illustrative RMS components with your measurements.
order = np.array([3, 5, 7, 9, 11, 13])
fundamental = 100.0
rms = np.array([1.5, 7.2, 4.8, 0.7, 2.9, 1.9])
percent = 100 * rms / fundamental
thd = np.linalg.norm(percent)
fig, ax = plt.subplots(figsize=(6.4, 3.6))
bars = ax.bar(order, percent, width=1.1)
ax.bar_label(bars, fmt="%.1f", padding=3)
ax.set(xlabel="Harmonic order", ylabel="% of fundamental",
       xticks=order, ylim=(0, max(percent)*1.30))
ax.set_title(f"THD = {thd:.2f}%", loc="right")
ax.set_axisbelow(True)
ax.grid(axis="y", alpha=0.2)
