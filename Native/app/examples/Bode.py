import numpy as np
import matplotlib.pyplot as plt

# Frequency response of an ideal first-order RC low-pass filter.
R, C = 1000, 1e-6
fc = 1 / (2 * np.pi * R * C)
f = np.geomspace(fc / 100, fc * 100, 700)
H = 1 / (1 + 1j * f / fc)
fig, (mag, phase) = plt.subplots(2, 1, sharex=True, figsize=(6.4, 4.5))
mag.semilogx(f, 20 * np.log10(abs(H)))
phase.semilogx(f, np.angle(H, deg=True))
for ax in (mag, phase):
    ax.axvline(fc, ls="--", color="0.4", lw=1)
    ax.grid(which="both", alpha=0.18)
mag.set_ylabel("Gain (dB)")
mag.set_title(f"Cutoff frequency  {fc:.1f} Hz", loc="left")
phase.set(xlabel="Frequency (Hz)", ylabel="Phase (°)", yticks=[-90, -45, 0])
