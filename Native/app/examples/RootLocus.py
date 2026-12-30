import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
# Closed-loop roots of s² + 2a s + K = 0.
a = 2
K = np.linspace(0, 24, 1200)
for sign in (-1, 1):
    s = -a + sign*np.sqrt(a*a-K+0j)
    ax.plot(s.real, s.imag)
ax.plot([-2*a, 0], [0, 0], "x", ms=10)
ax.axvline(0, lw=0.8, color="gray")
ax.set(xlabel="Real part", ylabel="Imaginary part")
ax.set_title("Root locus", loc="left")
ax.grid(alpha=0.22)
