import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
Vin = 12  # Input voltage [V]
D = np.linspace(0.05, 0.8, 150)
ax.plot(D, D*Vin, label="Buck")
ax.plot(D, Vin/(1-D), label="Boost")
ax.legend()
ax.set(xlabel="Duty ratio", ylabel="Ideal output voltage (V)")
ax.set_title("Buck and boost converters", loc="left")
ax.grid(alpha=0.22)
