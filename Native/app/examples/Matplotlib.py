import numpy as np
import matplotlib.pyplot as plt

# Voltage across a charging capacitor
R = 1000  # Resistance [Ω]
C = 100e-6  # Capacitance [F]
V = 5  # Supply [V]
tau = R * C
t = np.linspace(0, 5 * tau, 500)
v = V * (1 - np.exp(-t / tau))

fig, ax = plt.subplots(figsize=(6.4, 3.6))
ax.plot(t, v, color="#00796b", lw=2.5)
ax.fill_between(t, v, alpha=0.08, color="#00796b")
ax.axvline(tau, color="#d97706", ls="--")
ax.scatter([tau], [V*(1-np.exp(-1))],
           color="#d97706", zorder=3)
ax.text(1.06*tau, 0.58*V, rf"$\tau$ = {tau*1000:g} ms",
        color="#a34b07")
ax.set(xlabel="Time (s)", ylabel="Voltage (V)",
       xlim=(0, 5*tau), ylim=(0, 1.06*V))
ax.set_title("Capacitor charging", loc="left",
             weight="bold", pad=12)
ax.spines[["top", "right"]].set_visible(False)
ax.grid(axis="y", alpha=0.2)
ax.set_axisbelow(True)
plt.show()
