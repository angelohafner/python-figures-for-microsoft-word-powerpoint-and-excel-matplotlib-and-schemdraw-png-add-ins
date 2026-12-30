import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
Hc = 42  # Coercive field [A/m]
Bs = 1.55  # Saturation [T]
h = np.linspace(-300, 300, 500)
# Illustrative two-branch model
for sign in (-1, 1):
    ax.plot(h, Bs*np.tanh((h + sign*Hc)/65))
ax.set(xlabel="Magnetic field (A/m)", ylabel="Flux density (T)")
ax.set_title("Magnetization loop", loc="left")
ax.grid(alpha=0.22)
