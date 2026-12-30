import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
V = 127  # Phase RMS [V]
deg = np.linspace(0, 360, 1000)
phases = [np.sqrt(2)*V*np.sin(np.deg2rad(deg+k)) for k in (0,120,-120)]
for wave in phases:
    ax.plot(deg, wave, alpha=0.6)
ax.plot(deg, np.ptp(phases, axis=0), label="DC output", lw=2)
ax.legend(loc="lower right")
ax.set(xlabel="Angle (degrees)", ylabel="Voltage (V)")
ax.set_title("Three-phase bridge rectifier", loc="left")
ax.grid(alpha=0.22)
