"""Render an explicitly requested local script, and export a PNG plus a matching SVG when available."""
import os
import json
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
    "ieee": {"font.family":"serif", "font.size":9, "lines.linewidth":1, "mathtext.fontset":"stix", "legend.frameon":False},
    "thesis": {"font.family":"serif", "font.size":12, "lines.linewidth":1.8, "axes.grid":True, "grid.alpha":0.18},
    "latex": {"font.family":"serif", "font.serif":["DejaVu Serif"], "mathtext.fontset":"cm", "axes.formatter.use_mathtext":True},
    "accessible": {"axes.prop_cycle":plt.cycler(color=["#0072B2","#D55E00","#009E73","#CC79A7"],linestyle=["-","--","-.",":"]), "lines.linewidth":2.3},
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


def pdf_bytes(fig, opts):
    # Render from the same figure while it still exists, including explicit savefig/close.
    from matplotlib.backends.backend_pdf import RendererPdf
    import numpy as np
    check, draw = RendererPdf.check_gc, RendererPdf.draw_image

    def gray(c):
        if c is None:
            return None
        value = .299*c[0] + .587*c[1] + .114*c[2]
        return (value, value, value) + tuple(c[3:])

    def gray_context(self, gc, fillcolor=None):
        new = self.new_gc()
        new.copy_properties(gc)
        if gc.get_rgb() is not None:
            new.set_foreground(gray(gc.get_rgb()), isRGBA=True)
        check(self, new, gray(fillcolor))

    def gray_image(self, gc, x, y, im, *args, **kwargs):
        pixels = np.asarray(gray_pixels(Image.fromarray(im)))
        draw(self, gc, x, y, pixels, *args, **kwargs)

    stream = BytesIO()
    try:
        if style == "grayscale":
            RendererPdf.check_gc, RendererPdf.draw_image = gray_context, gray_image
        save_figure(fig, stream, format="pdf", **opts)
        return stream.getvalue()
    finally:
        RendererPdf.check_gc, RendererPdf.draw_image = check, draw


def apply_appearance(fig, cfg):
    """Apply only explicit user choices to 2D plots, before the three exports."""
    from matplotlib.ticker import MultipleLocator, StrMethodFormatter
    from matplotlib.text import Text
    presets = {"Science": ["#00796b", "#cb552d", "#4a60a7", "#842e74"],
               "Accessible": ["#0072B2", "#D55E00", "#009E73", "#CC79A7", "#E69F00"],
               "Mono": ["#161616", "#717171", "#aaa"]}
    def opt(key):
        v = cfg.get(key)
        return None if v in (None, "", "Keep") else v
    def size(key):
        x = opt(key)
        if x and not 0 < float(x) <= 200:
            raise ValueError(key + " must be between 0 and 200.")
        return float(x) if x else None
    ratio = opt("Ratio")
    if ratio:
        w = fig.get_figwidth()
        fig.set_figheight(w / {"Square": 1, "Standard": 4/3, "Wide": 16/9}[ratio])
    background = opt("Background")
    if background:
        fig.set_facecolor(background)
    for ax in fig.axes:
        if ax.name != "rectilinear" or ax.get_label() == "<colorbar>":
            continue
        if background:
            ax.set_facecolor(background)
        if opt("Title"):
            for loc in ("left", "center", "right"):
                ax.set_title("", loc=loc)
            ax.set_title(opt("Title"), loc=(opt("TitlePosition") or "center").lower())
        palette = presets.get(opt("Palette"), [])
        for i, line in enumerate(ax.get_lines()):
            if palette:
                line.set_color(palette[i % len(palette)])
            if opt("LineColor"):
                line.set_color(opt("LineColor"))
            if size("LineWidth"):
                line.set_linewidth(size("LineWidth"))
            if opt("Line"):
                line.set_linestyle({"Solid": "-", "Dash": "--", "Dot": ":", "DashDot": "-."}[opt("Line")])
            if opt("Marker"):
                line.set_marker({"Circle":"o","Square":"s","Triangle":"^","Cross":"x","None":"None"}[opt("Marker")])
            if size("MarkerSize"):
                line.set_markersize(size("MarkerSize"))
            if opt("MarkerFill"):
                line.set_markerfacecolor(opt("MarkerFill"))
        for key, axis in [("X", ax.xaxis), ("Y", ax.yaxis)]:
            if opt(key+"Label"):
                axis.set_label_text(opt(key+"Label"))
            if opt(key+"Scale"):
                getattr(ax, "set_"+key.lower()+"scale")(opt(key+"Scale").lower())
            lim = getattr(ax, "get_"+key.lower()+"lim")()
            lo, hi = [float(opt(key+k)) if opt(key+k) else lim[j] for j,k in enumerate(("Min","Max"))]
            if opt(key+"Min") or opt(key+"Max"):
                if lo >= hi or (axis.get_scale()=="log" and lo<=0):
                    raise ValueError(key+" limits are not valid for this scale.")
                getattr(ax, "set_"+key.lower()+"lim")(lo,hi)
            if opt(key+"Step"):
                step = float(opt(key+"Step"))
                if axis.get_scale()!="linear" or step<=0 or abs(hi-lo)/step>300:
                    raise ValueError("Use linear axes and at most 300 ticks.")
                axis.set_major_locator(MultipleLocator(step))
            if opt("Decimals") or opt("Notation"):
                n = int(opt("Decimals") or 2)
                if not 0 <= n <= 10:
                    raise ValueError("Use 0 to 10 decimal places.")
                axis.set_major_formatter(StrMethodFormatter("{x:."+str(n)+("e" if opt("Notation")=="Scientific" else "f")+"}"))
        if opt("Grid"):
            ax.grid(False, which="both")
            if opt("Grid") != "Off":
                if opt("Grid") in ("Both","Minor"):
                    ax.minorticks_on()
                ax.grid(True, which=opt("Grid").lower(), color=opt("GridColor") or "0.7",
                        alpha=float(opt("GridAlpha") or "0.4"))
        legend = ax.get_legend()
        if opt("Legend")=="Hide":
            if legend:
                legend.remove()
        elif opt("Legend") or opt("LegendBorder") or opt("LegendSize") or opt("Columns"):
            handles, names = ax.get_legend_handles_labels()
            if handles:
                location = {"UpperRight":"upper right","UpperLeft":"upper left","LowerRight":"lower right",
                            "LowerLeft":"lower left","Best":"best"}.get(opt("Legend"),"best")
                cols = int(opt("Columns") or 1)
                if not 1 <= cols <= 20:
                    raise ValueError("Use between 1 and 20 legend columns.")
                ax.legend(handles, names, loc=location, ncols=cols, frameon=opt("LegendBorder")!="Hide")
    for text in fig.findobj(Text):
        if opt("Font"):
            text.set_fontfamily(opt("Font"))
        if size("FontSize"):
            text.set_fontsize(size("FontSize"))
        if opt("Weight"):
            text.set_fontweight(opt("Weight").lower())
    if size("LegendSize"):
        for ax in fig.axes:
            if ax.legend_:
                for text in ax.legend_.get_texts():
                    text.set_fontsize(size("LegendSize"))


config_path = job / "appearance.json"
appearance = json.loads(config_path.read_text(encoding="utf-8-sig")) if config_path.exists() else {}


def save_pair(fig, fname, *args, **kwargs):
    if appearance:
        apply_appearance(fig, appearance)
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
                vectors[path] = (sha256(path.read_bytes()).digest(), svg, None)
                try:
                    vectors[path] = (vectors[path][0], svg, pdf_bytes(fig, opts))
                except Exception as error:
                    print("PDF unavailable:", error, file=sys.stderr)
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
    if pair[2]:
        (job / "result.pdf").write_bytes(pair[2])

with Image.open(output, formats=["PNG"]) as image:
    if image.width * image.height > 40000000:
        raise ValueError("Image too large. Reduce the figure size or DPI.")
    pixels = gray_pixels(image) if style == "grayscale" else image.convert("RGBA")
    pixels.info.clear()
    pixels.save(job / "result.png", dpi=(dpi, dpi))
