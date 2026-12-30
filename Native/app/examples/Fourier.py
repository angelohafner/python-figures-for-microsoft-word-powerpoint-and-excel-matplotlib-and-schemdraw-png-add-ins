import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
f = 60  # Fundamental [Hz]
fs = 2400  # Sample rate [Hz]
t = np.arange(fs)/fs
x = np.sin(2*np.pi*f*t) + 0.2*np.sin(6*np.pi*f*t)
amp = 2*abs(np.fft.rfft(x))/len(x)
freq = np.fft.rfftfreq(len(x), 1/fs)
ax.stem(freq[amp>0.01], amp[amp>0.01])
ax.set_xlim(0, 360)
ax.set(xlabel="Frequency (Hz)", ylabel="Peak amplitude")
ax.set_title("Fourier spectrum", loc="left")
ax.grid(alpha=0.22)
