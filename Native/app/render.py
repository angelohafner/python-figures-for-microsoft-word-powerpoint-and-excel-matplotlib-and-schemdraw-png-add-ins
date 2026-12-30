"""Render an explicitly requested local script, and export a PNG plus a matching SVG when available."""
import os
import sys
from pathlib import Path
import runpy
import re
import base64
from io import BytesIO
from hashlib import sha256

os.environ["MPLBACKEND"] = "Agg"
import matplotlib.pyplot as plt
import schemdraw
from PIL import Image, ImageOps
from matplotlib.figure import Figure

schemdraw.use("matplotlib")
plt.show = lambda *args, **kwargs: None
schemdraw.Drawing.show = lambda self, *args, **kwargs: None
job = Path.cwd()
output = job / "figure.png"
dpi = int(sys.argv[1])
transparent = sys.argv[2] == "yes"
# The editor passes only a built-in identifier, never a style file or URL.
style = sys.argv[3] if len(sys.argv) > 3 else "original"
profiles = {
    "original": {},
    "journal": {"font.family": "serif", "mathtext.fontset": "stix",
                "font.size": 10, "lines.linewidth": 1.25, "axes.linewidth": 0.75,
                "xtick.direction": "in", "ytick.direction": "in", "legend.frameon": False},
    "report": {"font.size": 12, "axes.titleweight": "bold", "axes.grid": True,
               "axes.axisbelow": True, "grid.alpha": 0.22, "lines.linewidth": 2,
               "axes.spines.top": False, "axes.spines.right": False},
    "slides": {"font.size": 15, "axes.titleweight": "bold", "lines.linewidth": 3,
               "lines.markersize": 8, "axes.spines.top": False, "axes.spines.right": False,
               "legend.fontsize": 12, "legend.frameon": False},
    "grayscale": {"image.cmap": "Greys", "lines.linewidth": 1.8,
                  "axes.prop_cycle": plt.cycler(color=["0.1", "0.42", "0.62", "0.25"],
                                                linestyle=["-", "--", "-.", ":"])},
}
plt.rcParams.update(profiles[style])
if style in ("journal", "report", "slides"):
    plt.rcParams["axes.prop_cycle"] = plt.cycler(
        color=["#006d77", "#bd5520", "#3957a5", "#78518c", "#508434", "#a83354"])
    schemdraw.config(fontsize={"journal": 11, "report": 14, "slides": 18}[style],
                     lw={"journal": 1.25, "report": 2, "slides": 3}[style])
plt.rcParams.update({"savefig.dpi": dpi, "savefig.transparent": transparent})
# Pair each Matplotlib PNG with a vector export of that exact figure. This
# also covers Schemdraw's Matplotlib backend and scripts that close figures.

save_figure = Figure.savefig
vectors = {}


def gray_pixels(image):
    rgba = image.convert("RGBA")
    result = ImageOps.grayscale(rgba).convert("RGBA")
    result.putalpha(rgba.getchannel("A"))
    return result


def gray_svg(data):
    # Matplotlib emits hex colors in inline styles. Leave link IDs alone.
    def color(match):
        red, green, blue = bytes.fromhex(match[2].decode())
        tone = round(.299 * red + .587 * green + .114 * blue)
        return match[1] + (f"{tone:02x}" * 3).encode()

    def raster(match):
        with Image.open(BytesIO(base64.b64decode(match[2]))) as img:
            out = BytesIO()
            gray_pixels(img).save(out, format="PNG")
            return match[1] + base64.b64encode(out.getvalue())

    data = re.sub(rb'((?:fill|stroke|color)\s*:\s*#)([0-9A-Fa-f]{6})\b', color, data)
    return re.sub(rb'(data:image/png;base64,)([a-zA-Z0-9+/=\s]+)', raster, data)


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
                svg = stream.getvalue()
                if style == "grayscale":
                    svg = gray_svg(svg)
                vectors[path] = (sha256(path.read_bytes()).digest(), svg)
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
    pixels = gray_pixels(image) if style == "grayscale" else image.convert("RGBA")
    pixels.info.clear()
    pixels.save(job / "result.png", dpi=(dpi, dpi))
