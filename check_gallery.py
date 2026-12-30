from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from PIL import Image, ImageChops

APP = Path(__file__).resolve().parent / "app"
STYLES = ("original", "journal", "report", "slides", "grayscale", "ieee", "thesis", "latex", "accessible")


def check(job):
    example, style = job
    with tempfile.TemporaryDirectory() as directory:
        folder = Path(directory)
        shutil.copyfile(example, folder / "source.py")
        subprocess.run([sys.executable, "-I", "-B", "-X", "utf8", str(APP / "render.py"),
                        "95", "yes", style], cwd=folder, check=True, timeout=120)
        pdf = (folder / "result.pdf").read_bytes()
        assert pdf.startswith(b"%PDF-") and pdf.rstrip().endswith(b"%%EOF")
        svg = (folder / "result.svg").read_bytes()
        assert ET.fromstring(svg).tag.endswith("}svg")
        with Image.open(folder / "result.png") as image:
            assert image.width > 50 and image.height > 50
            image.load()
            if style == "grayscale":
                red, green, blue = image.convert("RGB").split()
                for channel in [green, blue]:
                    assert not ImageChops.difference(red, channel).getbbox()
                for value in re.findall(rb"(?:fill|stroke|color)\s*:\s*#([a-fA-F0-9]{6})", svg):
                    assert value[:2] == value[2:4] == value[4:6]
        return example.stem + " " + style


if __name__ == "__main__":
    examples = sorted((APP / "examples").glob("*.py"))
    assert len(examples) == 30
    for example in examples:
        with Image.open(example.with_suffix(".png")) as thumbnail:
            thumbnail.verify()
    jobs = [(example, style) for example in examples for style in STYLES]
    with ThreadPoolExecutor(max_workers=2) as pool:
        for result in pool.map(check, jobs):
            print("PASS", result, flush=True)
    print(len(jobs), "PNG, SVG and PDF sets passed")
