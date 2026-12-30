import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
m = 0.82  # Modulation index
pulses = 17  # Carrier ratio
Vdc = 400  # DC voltage [V]
t = np.linspace(0, 1, 4001)
ref = m*np.sin(2*np.pi*t)
carrier = 4*abs((t*pulses)%1-0.5)-1
ax.plot(t, Vdc*np.where(ref>carrier, 1, -1), lw=0.9)
ax.plot(t, Vdc*ref, lw=2, label="Reference")
ax.set_ylim(-1.1*Vdc, 1.1*Vdc)
ax.set(xlabel="Fundamental cycles", ylabel="Bridge voltage (V)")
ax.set_title("Bipolar SPWM inverter", loc="left")
ax.grid(alpha=0.22)
