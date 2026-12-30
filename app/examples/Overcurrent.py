import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
# Illustrative inverse-time family, for visualization only
T = 0.15  # Time multiplier
x = np.geomspace(1.1, 20, 500)
for k, b, name in [(0.14, 0.02, "Inverse"), (13.5, 1, "Very inverse"), (80, 2, "Extremely inverse")]:
    ax.loglog(x, T*k/(x**b-1), label=name)
ax.legend(fontsize=9)
ax.set(xlabel="Current / pickup", ylabel="Operating time (s)")
ax.set_title("Overcurrent relay curves", loc="left")
ax.grid(alpha=0.22)
