import numpy as np
import matplotlib.pyplot as plt

fig, ax = plt.subplots(figsize=(6.4, 3.7))
DATA = [
    ["Time (s)", "Voltage (V)"],
    [0, 0], [1, 3.16], [2, 4.32], [3, 4.75], [4, 4.91],
]
x, y = zip(*DATA[1:])
ax.plot(x, y, "o-")
ax.set(xlabel=DATA[0][0], ylabel=DATA[0][1])
ax.set_title("Measurement table", loc="left")
