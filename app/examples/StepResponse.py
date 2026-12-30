import numpy as np
import matplotlib.pyplot as plt

# Unit step for a canonical underdamped second-order system.
wn = 6.0  # natural angular frequency, rad/s
t = np.linspace(0, 4, 1200)
fig, ax = plt.subplots(figsize=(6.4, 3.6))
for zeta in (0.2, 0.5, 0.8):
    wd = wn * np.sqrt(1 - zeta**2)
    y = 1 - np.exp(-zeta * wn * t) * (
        np.cos(wd * t) + zeta * wn / wd * np.sin(wd * t))
    ax.plot(t, y, label=rf"$\zeta = {zeta}$")
ax.axhline(1, ls=":", color="0.45", lw=1)
ax.set(xlabel="Time (s)", ylabel="Normalized output", xlim=(0, 4))
ax.legend(ncol=3, loc="lower right", frameon=False)
ax.grid(alpha=0.22)
