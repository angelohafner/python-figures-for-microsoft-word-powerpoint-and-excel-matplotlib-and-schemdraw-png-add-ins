import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
R = 12  # Resistance [Ω]
L = 0.02  # Inductance [H]
C = 10e-6  # Capacitance [F]
V = 40  # Step [V]
a = R/(2*L)
b = np.sqrt(a*a - 1/(L*C) + 0j)
t = np.linspace(0, 0.02, 800)
i = V/L*np.exp(-a*t)*(np.sinh(b*t)/b if b else t)
ax.plot(t*1000, i.real)
ax.set(xlabel="Time (ms)", ylabel="Current (A)")
ax.set_title("Series RLC transient", loc="left")
ax.grid(alpha=0.22)
