import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
gain = 2
w = np.logspace(-3, 3, 900)
g = gain / ((1+1j*w)*(1+0.2j*w))
ax.plot(g.real, g.imag, label="Positive frequency")
ax.plot(g.real, -g.imag, "--", label="Negative frequency")
ax.plot(-1, 0, "x", ms=10)
ax.set_aspect("equal", adjustable="datalim")
ax.legend(fontsize=8)
ax.set(xlabel="Real", ylabel="Imaginary")
ax.set_title("Nyquist plot", loc="left")
ax.grid(alpha=0.22)
