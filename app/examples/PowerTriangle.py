import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
P = 8  # Active power [kW]
Q = 6  # Reactive power [kvar]
S = np.hypot(P, Q)
ax.plot([0, P], [0, 0], lw=3, label=f"P = {P:g} kW")
ax.plot([P, P], [0, Q], lw=3, label=f"Q = {Q:g} kvar")
ax.plot([0, P], [0, Q], lw=3, label=f"S = {S:g} kVA")
ax.legend(loc="upper left", fontsize=9)
ax.margins(0.12)
ax.set(xlabel="Active power (kW)", ylabel="Reactive power (kvar)")
ax.set_title("Power triangle", loc="left")
ax.grid(alpha=0.22)
