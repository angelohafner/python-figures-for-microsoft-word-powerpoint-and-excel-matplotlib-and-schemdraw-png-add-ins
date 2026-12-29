import numpy as np
import matplotlib.pyplot as plt

C = 100e-6
t = np.linspace(0, 0.8, 500)
fig, ax = plt.subplots(figsize=(7, 3.6))

for R, color in [(1000, "teal"), (2000, "darkorange")]:
    tau = R * C
    v = 5 * (1 - np.exp(-t / tau))
    ax.plot(t, v, lw=3, color=color,
            label=f"{R} ohms")
    ax.scatter(tau, 5*(1-np.exp(-1)), color=color)

ax.axhline(3.16, ls=":", color="gray")
ax.set(xlabel="Time (s)", ylabel="Voltage (V)",
       xlim=(0, 0.8), ylim=(0, 5.3))
ax.legend(loc="lower right")
ax.grid(alpha=0.15)
plt.show()
