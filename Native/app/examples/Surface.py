import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7), subplot_kw={"projection": "3d"})
scale = 1  # Radial frequency
x = np.linspace(-6, 6, 65)
X, Y = np.meshgrid(x, x)
Z = np.sinc(scale*np.hypot(X, Y)/np.pi)
ax.plot_surface(X, Y, Z, cmap="viridis", linewidth=0)
ax.set_zlabel("Amplitude")
ax.set(xlabel="X", ylabel="Y")
ax.set_title("3D surface", loc="left")
