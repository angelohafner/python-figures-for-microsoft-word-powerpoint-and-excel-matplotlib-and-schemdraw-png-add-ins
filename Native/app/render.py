"""Render an explicitly requested local script, then export only the pixels."""
import os
import sys
from pathlib import Path
import runpy

os.environ["MPLBACKEND"] = "Agg"
import matplotlib.pyplot as plt
import schemdraw
from PIL import Image

schemdraw.use("matplotlib")
plt.show = lambda *args, **kwargs: None
schemdraw.Drawing.show = lambda self, *args, **kwargs: None
job = Path.cwd()
output = job / "figure.png"
dpi = int(sys.argv[1])
transparent = sys.argv[2] == "yes"
plt.rcParams.update({"savefig.dpi": dpi, "savefig.transparent": transparent})
scope = runpy.run_path(str(job / "source.py"), run_name="__main__",
                       init_globals={"OUTPUT": str(output), "DPI": dpi, "TRANSPARENT": transparent})
os.chdir(job)
if not output.exists():
    files = list(job.glob("*.png"))
    if len(files) == 1:
        output = files[0]
    elif len(files) > 1:
        raise ValueError("Several PNG files found. Save the desired one to OUTPUT.")
    elif plt.get_fignums():
        plt.gcf().savefig(output, dpi=dpi, bbox_inches="tight", pad_inches=0.10,
                          transparent=transparent)
    else:
        drawings = [v for v in scope.values() if isinstance(v, schemdraw.Drawing)]
        if not drawings:
            raise ValueError("Create a plot, a Schemdraw drawing, or save a PNG to OUTPUT.")
        drawings[-1].save(str(output), dpi=dpi, transparent=transparent)

with Image.open(output, formats=["PNG"]) as image:
    if image.width * image.height > 40000000:
        raise ValueError("Image too large. Reduce the figure size or DPI.")
    pixels = image.convert("RGBA")
    pixels.info.clear()
    pixels.save(job / "result.png", dpi=(dpi, dpi))
