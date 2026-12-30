import numpy as np
import matplotlib.pyplot as plt

# Reproducible synthetic resistance measurements.
rng = np.random.default_rng(42)
values = rng.normal(loc=100, scale=1.2, size=600)
fig, ax = plt.subplots(figsize=(6.4, 3.6))
ax.hist(values, bins=22, edgecolor="white", alpha=0.85)
ax.axvline(values.mean(), color="0.2", ls="--", label="Mean")
ax.set(xlabel="Resistance (Ω)", ylabel="Count")
ax.legend(frameon=False)
