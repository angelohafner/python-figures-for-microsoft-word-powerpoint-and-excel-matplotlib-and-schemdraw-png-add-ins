import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
smax = 0.22  # Slip at maximum torque
Tmax = 2.4  # Maximum torque [pu]
s = np.linspace(1, 0, 600)
ax.plot(1-s, 2*Tmax*s*smax/(s*s+smax*smax))
ax.axvline(1-smax, color="gray", ls="--")
ax.set(xlabel="Speed (pu)", ylabel="Torque (pu)")
ax.set_title("Induction motor torque", loc="left")
ax.grid(alpha=0.22)
