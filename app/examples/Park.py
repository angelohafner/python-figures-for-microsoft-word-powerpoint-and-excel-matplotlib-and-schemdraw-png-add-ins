import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
f = 60  # Frequency [Hz]
t = np.linspace(0, 0.04, 600)
theta = 2*np.pi*f*t
a, b, c = [np.cos(theta+k) for k in (0, -2*np.pi/3, 2*np.pi/3)]
ab = (2*a-b-c)/3 + 1j*(b-c)/np.sqrt(3)
dq = ab*np.exp(-1j*theta)
for y, name in zip([ab.real, ab.imag, dq.real, dq.imag], ["α", "β", "d", "q"]):
    ax.plot(t*1000, y, label=name)
ax.legend(ncol=4, loc="lower center", fontsize=9)
ax.set_ylim(-1.4, 1.15)
ax.set(xlabel="Time (ms)", ylabel="Amplitude (pu)")
ax.set_title("Clarke and Park transforms", loc="left")
ax.grid(alpha=0.22)
