import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
f = 60  # Frequency [Hz]
I = 10  # RMS current [kA]
tau = 0.045  # DC time constant [s]
t = np.linspace(0, 0.16, 1400)
dc = np.sqrt(2)*I*np.exp(-t/tau)
ax.plot(t*1000, dc - np.sqrt(2)*I*np.cos(2*np.pi*f*t))
ax.plot(t*1000, dc, "--", label="DC component")
ax.legend()
ax.set(xlabel="Time (ms)", ylabel="Current (kA)")
ax.set_title("Asymmetric fault current", loc="left")
ax.grid(alpha=0.22)
