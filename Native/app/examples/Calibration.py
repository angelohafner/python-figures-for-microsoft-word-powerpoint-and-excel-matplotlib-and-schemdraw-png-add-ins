import numpy as np
import matplotlib.pyplot as plt

# Linear fit to example sensor measurements.
x = np.array([0, 1, 2, 3, 4, 5, 6, 7, 8])
y = np.array([0.2, 0.8, 1.4, 1.8, 2.6, 3.0, 3.4, 4.1, 4.6])
slope, offset = np.polyfit(x, y, 1)
fig, ax = plt.subplots(figsize=(6.4, 3.6))
ax.scatter(x, y, s=42, label="Measurements")
ax.plot(x, slope*x + offset, "--", label=f"Fit: {slope:.3f}x {offset:+.3f}")
ax.set(xlabel="Pressure (kPa)", ylabel="Sensor output (V)")
ax.legend(frameon=False)
ax.grid(alpha=0.2)
