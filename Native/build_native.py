"""Build on Windows after Build.ps1. Requires pyOpenVBA 6.6.3."""
from pathlib import Path
import re
import shutil
import subprocess
from zipfile import ZipFile, ZIP_DEFLATED

from pyopenvba import ExcelFile, WordFile, PowerPointFile

HERE = Path(__file__).resolve().parent
MODULE = "PythonFiguresNative"
SOURCE = (HERE / (MODULE + ".bas")).read_text(encoding="ascii").replace("\n", "\r\n")
HOSTS = [(ExcelFile, "PFExcel.xlam"), (WordFile, "PFWord.dotm"),
         (PowerPointFile, "PFSlides.pptm")]


def build():
    # Each PFNativeClick branch must dispatch to an existing macro.
    methods = set(re.findall(r"Public Sub (PF\w+)\(", SOURCE))
    actions = set(re.findall(r'Case "pfNative\w+": (PF\w+)', SOURCE))
    if actions - methods:
        raise ValueError("Missing macros: " + ", ".join(sorted(actions - methods)))
    for host, name in HOSTS:
        path = HERE / name
        with host(path) as doc:
            if doc.vba_modules()[MODULE].strip() != SOURCE.strip():
                doc.set_module(MODULE, SOURCE)
                doc.save(path)
    subprocess.run([shutil.which("pwsh.exe") or "powershell.exe", "-NoProfile", "-File", str(HERE / "Ribbon.ps1")],
                   cwd=HERE, check=True)

    # Keep PowerPoint's add-in container and refresh the two generated parts.
    ppam = HERE / "PythonFigures.ppam"
    temp = ppam.with_suffix(".tmp")
    parts = {"ppt/vbaProject.bin", "customUI/customUI.xml"}
    with ZipFile(ppam) as old, ZipFile(HERE / "PythonFigures.pptm") as new, ZipFile(temp, "w") as out:
        if not parts.issubset(old.namelist()):
            raise ValueError("Incomplete PowerPoint add-in template")
        for item in old.infolist():
            origin = new if item.filename in parts else old
            out.writestr(item, origin.read(item.filename))
    temp.replace(ppam)

    files = ["PythonFiguresNative.bas", "PrepareEditor.cmd", "PrepareEditor.ps1",
             "Runtime.ps1", "README.md"]
    for host, base in HOSTS:
        name = "PythonFigures" + Path(base).suffix.replace(".pptm", ".ppam")
        with host(HERE / name) as doc:
            if doc.vba_modules()[MODULE].strip() != SOURCE.strip():
                raise ValueError("Unexpected VBA source in " + name)
        with ZipFile(HERE / name) as package:
            if b'Edit Figure' not in package.read("customUI/customUI.xml"):
                raise ValueError("Missing Edit Figure in " + name)
        files.append(name)
    examples = sorted("examples/" + p.name for p in (HERE.parent / "app/examples").iterdir()
                      if p.suffix in (".py", ".png"))
    for file in ["ICSharpCode.AvalonEdit.dll", "AvalonEdit-LICENSE.txt", "Help.html", "FigureStudio.exe", "render.py","figure_tools.py"] + examples:
        name = "app/" + file
        shutil.copyfile(HERE.parent / name, HERE / name)
        files.append(name)
    path = HERE.parent / "downloads/PythonFigures-Native-Office.zip"
    with ZipFile(path, "w", ZIP_DEFLATED) as out:
        for name in files:
            out.write(HERE / name, name)
    with ZipFile(path) as result:
        if result.testzip() is not None:
            raise ValueError("Corrupted archive")
    print(path)


if __name__ == "__main__":
    build()
