import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
Vb = 0.75  # Phase B magnitude [pu]
a = np.exp(2j*np.pi/3)
v = np.array([1, a**2*Vb, a])
transform = np.array([[1, 1, 1], [1, a, a*a], [1, a*a, a]])
seq = transform @ v / 3
bars = ax.bar(["Zero", "Positive", "Negative"], abs(seq))
ax.bar_label(bars, fmt="%.3f", padding=3)
ax.margins(y=0.2)
ax.set(xlabel="Sequence", ylabel="Magnitude (pu)")
ax.set_title("Symmetrical components", loc="left")
ax.grid(alpha=0.22)
