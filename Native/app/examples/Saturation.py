import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
knee = 1.15  # Knee point [pu]
flux = np.linspace(0, 1.45, 500)
# Illustrative piecewise-linear magnetizing characteristic
current = 0.03*flux + 1.8*np.maximum(flux-knee, 0)
ax.plot(current, flux)
ax.axhline(knee, ls="--", color="gray", label="Knee")
ax.legend()
ax.set(xlabel="Excitation current (pu)", ylabel="Flux linkage (pu)")
ax.set_title("Transformer saturation", loc="left")
ax.grid(alpha=0.22)
