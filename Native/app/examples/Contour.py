import numpy as np
import matplotlib.pyplot as plt

# Illustrative temperature distribution over a flat plate.
x, y = np.linspace(-3, 3, 241), np.linspace(-2, 2, 161)
X, Y = np.meshgrid(x, y)
T = 25 + 42*np.exp(-(X+1)**2-Y**2) + 24*np.exp(-(X-1.2)**2-(Y-0.5)**2)
fig, ax = plt.subplots(figsize=(6.4, 4.0))
field = ax.contourf(X, Y, T, levels=14)
ax.contour(X, Y, T, levels=7, colors="white", linewidths=0.65)
fig.colorbar(field, ax=ax, label="Temperature (°C)")
ax.set(xlabel="x (cm)", ylabel="y (cm)", aspect="equal")
