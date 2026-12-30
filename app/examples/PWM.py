import numpy as np
import matplotlib.pyplot as plt

# Sinusoidal PWM. Frequencies in Hz, modulation index between 0 and 1.
f, carrier, m = 50, 750, 0.8
t = np.linspace(0, 1/f, 10001)
ref = m * np.sin(2*np.pi*f*t)
tri = 4 * np.abs((carrier*t) % 1 - 0.5) - 1
gate = (ref >= tri).astype(int)
fig, (top, bottom) = plt.subplots(2, 1, sharex=True, figsize=(6.4, 4.2))
top.plot(t*1000, tri, color="0.55", lw=1, label="Carrier")
top.plot(t*1000, ref, label="Reference")
top.legend(ncol=2, frameon=False, loc="lower center", bbox_to_anchor=(0.5, 1))
top.set_ylabel("Amplitude")
bottom.step(t*1000, gate, where="post")
bottom.set(xlabel="Time (ms)", ylabel="Gate", yticks=[0, 1], xlim=(0, 1000/f))
