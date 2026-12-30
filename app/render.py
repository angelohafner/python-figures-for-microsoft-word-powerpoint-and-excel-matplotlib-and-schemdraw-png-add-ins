"""Render an explicitly requested local script, and export a PNG plus a matching SVG when available."""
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
# Pair each Matplotlib PNG with a vector export of that exact figure. This
# also covers Schemdraw's Matplotlib backend and scripts that close figures.
from matplotlib.figure import Figure
from io import BytesIO
from hashlib import sha256

save_figure = Figure.savefig
vectors = {}


def save_pair(fig, fname, *args, **kwargs):
    result = save_figure(fig, fname, *args, **kwargs)
    if isinstance(fname, (str, os.PathLike)):
        path = Path(fname).resolve()
        if path.parent == job and path.suffix.lower() == ".png":
            vectors.pop(path, None)
            try:
                opts = {k: v for k, v in kwargs.items() if k not in
                        ("format", "backend", "metadata", "pil_kwargs")}
                stream = BytesIO()
                save_figure(fig, stream, format="svg", **opts)
                vectors[path] = (sha256(path.read_bytes()).digest(), stream.getvalue())
            except Exception as error:
                print("SVG unavailable:", error, file=sys.stderr)
    return result


Figure.savefig = save_pair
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

pair = vectors.get(output.resolve())
if pair and pair[0] == sha256(output.read_bytes()).digest():
    (job / "result.svg").write_bytes(pair[1])

with Image.open(output, formats=["PNG"]) as image:
    if image.width * image.height > 40000000:
        raise ValueError("Image too large. Reduce the figure size or DPI.")
    pixels = image.convert("RGBA")
    pixels.info.clear()
    pixels.save(job / "result.png", dpi=(dpi, dpi))
