import numpy as np
import matplotlib.pyplot as plt

# Three sinusoidal phase-to-neutral voltages.
f, rms = 60, 127
t = np.linspace(0, 2/f, 900)
fig, ax = plt.subplots(figsize=(6.4, 3.6))
for label, angle in zip("ABC", [0, -120, 120]):
    v = np.sqrt(2) * rms * np.sin(2*np.pi*f*t + np.deg2rad(angle))
    ax.plot(t*1000, v, label=label)
ax.set(xlabel="Time (ms)", ylabel="Voltage (V)", xlim=(0, 2000/f))
ax.legend(ncol=3, frameon=False, loc="lower center", bbox_to_anchor=(0.5, 1))
ax.grid(alpha=0.24)
