# Python Figures for Microsoft Word, PowerPoint and Excel

Write Python in an English-language editor, preview the result, and insert an editable SVG or PNG in a document, slide or worksheet. Each edition embeds the script and preview settings with each picture. Readers can view the picture without installing Python or the add-ins.

| [Matplotlib example](app/examples/Matplotlib.py) | [Schemdraw example](app/examples/Schemdraw.py) |
| --- | --- |
| ![Matplotlib plot](previews/Matplotlib.png) | ![Schemdraw circuit](previews/Schemdraw.png) |

## Install both add-ins on Windows

**[Download Office-Addins-Setup.exe](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/Office-Addins-Setup.exe)**

Installer **1.2** adds **Iguana LaTeX** to Word and **Python Figures** to Word, PowerPoint and Excel. Both repositories offer the same file. Run it once per Windows account.

1. Use Windows 10 or 11 x64, 64-bit desktop Office and .NET Framework 4.8. Save your work and close all three Office apps.
2. Verify the download before opening it. This release is unsigned. Follow your organization's software policy. In PowerShell, run the following command from the download folder and compare the result with the SHA-256 below.

   ~~~powershell
   Get-FileHash .\Office-Addins-Setup.exe -Algorithm SHA256
   ~~~

   SHA-256: **680E00E9199751DDADFE1DC63B9765395D4DE8509C68BB628B2CCDBAECAF1253**

3. Open the installer, choose **Next → Install** and stay online. Setup downloads about 108 MB of verified dependencies, including a private Python runtime, Matplotlib, Schemdraw, Tectonic and Poppler. No separate Python or LaTeX setup is required.
4. Choose **Open the tutorial examples folder** if desired, then **Finish**. You can also find **Tutorial examples** in the Start menu.
5. Open a blank Word document and check both tabs. Try **Iguana LaTeX → New Formula** in Quick mode. Turn Quick mode off for TikZ and CircuitikZ. The first full render may download more packages. In **Python Figures**, choose **Matplotlib**, press **F5**, then choose **Insert Figure**. Only run trusted code.

If a tab is missing, restart Office and check **File → Options → Add-ins → COM Add-ins → Go**. To uninstall, close Office and remove **Iguana LaTeX and Python Figures** from Windows Installed apps. Setup replaces earlier COM registrations but leaves standalone files in place. To return to a separate COM edition after removal, run its installer again. Disable duplicate native templates if needed.

[Installer source, build instructions and tests](installer/BUILD.md)

## Edit and copy Python figures

**Python Figures 1.2** (COM and native VBA editions) stores the Python script, DPI and transparency with each picture. You can close the file and edit the figure later without a separate `.py` file. Readers can view the picture without the add-in.

### What changed in Python Figures 1.2

- **Vector graphics.** Press **F5** to preview a plot or circuit. **Insert as SVG** is selected when Matplotlib or Schemdraw produces a vector version. Clear it to insert a PNG. **Save SVG** and **Save PNG** export separate files. Scripts that produce only pixels use PNG automatically. Photos and raster layers remain pixels inside SVG.
- **Sizing in Office.** Choose **Insert Figure**, then drag a corner handle in Word, PowerPoint or Excel. New pictures start at 12 cm wide when space allows. **Update Figure** keeps the width you set and adjusts the height to the new proportions.
- **Editor.** Python syntax highlighting and line numbers are on by default. Use **A− / A+** or **Ctrl + mouse wheel** to zoom the code. Use **− / +** and **Fit** to inspect the preview. Zoom affects only the editor.
- **Copy code.** Select one picture and choose **Python Figures → Copy Python Code** to copy the embedded script without running it. Inside the editor, **Copy Code** copies the current text, including unsaved edits.

Both editions read scripts embedded by 1.1. To continue working with an older Office installation that cannot edit SVG, clear **Insert as SVG** before inserting or updating a picture. The Office file keeps the editable script. Exported SVG and PNG files are for viewing and sharing.

### Edit a figure

1. Select one picture. In Word, use **In Line with Text**. In Excel, select the picture itself so its sizing handles appear.
2. Choose **Python Figures → Edit Figure**. Review the restored script before running it. Opening the editor does not run Python.
3. Change the code and press **F5** to preview. Choose **Update Figure**, then save the Office file.

Try the built-in **Matplotlib** example. Insert the figure, reopen it with **Edit Figure** and change the resistance from `1000` to `2000` ohms. Change the fixed label from `100 ms` to `200 ms` to match. Press **F5** and check the time axis before updating.

### Copy between Word, PowerPoint and Excel

1. Select the picture and press **Ctrl+C**. In Excel, copying a cell range or using **Copy as Picture** can discard the script.
2. In the destination, click in the Word document, select a PowerPoint slide or choose an Excel cell. Press **Ctrl+V** using the default paste option.
3. Select the pasted picture and choose **Python Figures → Edit Figure**. Each copy has its own code. Editing the copy leaves the original unchanged.

Updates replace the picture, so check any animations, effects or links afterward.

### COM and VBA compatibility

**Python Figures 1.2 uses the same picture format in both editions.** You can create a figure with COM and edit it with native VBA, or start with VBA and edit with COM. Only one edition needs to be active in each application.

For example, copy a picture from PowerPoint running COM and paste it into Word running VBA. In Word, select the picture, choose **Python Figures → Edit Figure**, review the code, press **F5** and choose **Update Figure**. Save the document. A colleague using COM can reopen the updated figure without a separate `.py` file.

**All 36 automated tests passed** in desktop Office for Windows. The first two result columns cover the 18 cross-edition tests. The last two cover the same workflows within a single edition. Each arrow points from the edition that created the figure to the one that edited it.

| Created in | Edited in | COM → VBA | VBA → COM | COM → COM | VBA → VBA |
| --- | --- | :---: | :---: | :---: | :---: |
| Word | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Word | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Word | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |

The tests used copies of the original files within the same application and normal copy and paste between applications. One PowerPoint-to-Excel paste needed a retry. Each test resized the original picture to 271 points (about 9.56 cm), saved and reopened the destination, checked the script, DPI and transparency, and edited the Matplotlib plot. After saving and reopening again, the new script and settings were intact, the SVG paths had changed and the width was preserved.

The tests called the COM commands and VBA macros directly. Test adapters selected an automated editor and reported errors to the test runner. Ribbon clicks and Paste Special were outside the test scope.

**If the code is missing**, check that you have the updated add-in and editor. For VBA, run **PrepareEditor.cmd** from the latest native ZIP and reload the new add-ins. For an older PowerPoint figure that still opens in the editor, use **Edit Figure → F5 → Update Figure** in the original presentation once before copying. For a picture with no embedded script, use **Open .py** or paste the original code, preview and update it. Exporting a PNG, pasting as a bitmap or clearing the picture title can remove the script.

**Before sharing**, remove secrets from the script. Anyone with the file can recover it. External data files and imported packages must be available separately on the computer that runs the code. Only run scripts you trust.

[Watch the Windows installation tutorial on YouTube](https://youtu.be/yYLnxWQPEJs) · [Follow the hands-on RC circuit tutorial](https://youtu.be/GgJbzO8BhnE)

**[Watch the installation and usage tutorials on YouTube](https://www.youtube.com/playlist?list=PLVGxsPiT4zko)**

The playlist covers installation and walks you through an RC circuit report in Word, from numbering and cross-referencing equations to drawing the circuit with Schemdraw and plotting charging curves with Matplotlib.

## RC circuit tutorial files

**[Download all five example files (ZIP)](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/RC-examples.zip)** or follow along with the [hands-on tutorial on YouTube](https://youtu.be/GgJbzO8BhnE).

| Download | What to try |
| --- | --- |
| [RC-example.docx](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/examples/rc-circuit/RC-example.docx) | Open the finished Word report with a numbered equation, a cross-reference, the circuit and the comparison plot. |
| [RC-equation.tex](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/examples/rc-circuit/RC-equation.tex) | Paste the expression into **New Formula** in Iguana LaTeX and select **Quick mode**. |
| [RC-circuit.py](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/examples/rc-circuit/RC-circuit.py) | Draw the 5 V circuit with a 1 kΩ resistor and a 100 µF capacitor in Schemdraw. |
| [RC-baseline.py](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/examples/rc-circuit/RC-baseline.py) | Plot the capacitor voltage and locate the 100 ms time constant in Matplotlib. |
| [compare_rc.py](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/examples/rc-circuit/compare_rc.py) | Use **Edit Figure** to compare the charging curves for 1 kΩ and 2 kΩ. |

In Python Figures, choose **Open .py**, select a script and press **F5**. The Schemdraw example uses the `OUTPUT`, `DPI` and `TRANSPARENT` variables supplied by the add-in.

## Optional standalone native add-ins

**Native VBA 1.2** uses the same embedded script format as the COM edition. [Edit and copy figures](#edit-and-copy-python-figures) in either edition. To upgrade, close Office, replace the old add-ins and run **PrepareEditor.cmd** again, even if Python is already installed. The combined installer installs COM only.

**[Download the three add-ins and shared editor (ZIP)](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/PythonFigures-Native-Office.zip)**

1. Extract the entire ZIP to a permanent folder. On a new computer run **PrepareEditor.cmd** once. It sets up a private Python environment and the shared editor under `%LOCALAPPDATA%\PythonFigures`. Setup needs Windows x64, .NET Framework 4.8, curl.exe and internet access.
2. In each desktop application you want to use, open **File > Options > Add-ins**. Choose the entry below under **Manage**, then click **Go**.
3. Select the file and make sure the add-in is checked. The individual downloads below require the shared editor.

| Application | Manage | Action | Add-in |
| --- | --- | --- | --- |
| Word | Word Add-ins or Templates | Global templates and add-ins > Add | [PythonFigures.dotm](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/Native/PythonFigures.dotm) |
| PowerPoint | PowerPoint Add-ins | Add New | [PythonFigures.ppam](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/Native/PythonFigures.ppam) |
| Excel | Excel Add-ins | Browse | [PythonFigures.xlam](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/Native/PythonFigures.xlam) |

These files contain unsigned VBA macros. Follow your organization's macro policy. See the [native setup guide](Native/README.md) for details. If the COM edition is connected, the native tab stays hidden. Use one edition per application.

## Alternative COM installation

[Download the COM edition (ZIP)](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/PythonFigures-Office.zip)


Extract the entire ZIP to a local folder, close Office, and run **Install.cmd**. Open the **Python Figures** tab. Tested with 64-bit Microsoft 365 on Windows and .NET Framework 4.8. The installer downloads an isolated CPython 3.13.12 distribution and binary wheels including Matplotlib, NumPy, Schemdraw, and Pillow. Installation needs internet access and curl.exe. It registers a per-user COM add-in and does not change the system Python or PATH.

**Run only scripts you trust.** Python runs as your Windows user and can read files, write files, access the network, and start other processes. This is not a sandbox. Opening an Office document does not run its contents as Python.

## Create a figure

1. Place the cursor in Word, select a slide in PowerPoint, or select the top-left destination cell in Excel.
2. Choose **Matplotlib** or **Schemdraw** to start with a working example. Paste your code or use **Open .py** to load UTF-8 source.
3. Choose a resolution and click **Run & Preview** or press **F5**. Fix errors shown below the preview before inserting.
4. Choose **Save SVG** or **Save PNG** to export the preview. Use **Save .py** if you want a separate copy of the script.
5. Click **Insert Figure**. Word inserts an inline picture at the end of the selection. PowerPoint centers it on the slide. Excel anchors a floating picture at the active cell.

## Python examples

~~~python
import matplotlib.pyplot as plt
plt.plot([1, 2, 3], [2, 4, 3], marker="o")
plt.ylabel("Voltage (V)")
plt.show()
~~~

~~~python
import schemdraw
import schemdraw.elements as elm
with schemdraw.Drawing(show=False) as d:
    d += elm.Resistor().label("R")
    d += elm.Capacitor().down().label("C")
d.save(OUTPUT, dpi=DPI, transparent=TRANSPARENT)
~~~

The renderer runs each preview in a fresh temporary directory, using the noninteractive Agg backend. It provides **OUTPUT** (absolute PNG filename), **DPI** (integer), and **TRANSPARENT** (boolean). Use absolute paths for input data. Relative files in the workspace disappear when the editor closes. Explicitly saving to OUTPUT works with other libraries such as Pillow. For example, use `fig.savefig(OUTPUT, dpi=DPI, transparent=TRANSPARENT, bbox_inches="tight")`. Explicit save options take precedence over the editor settings.

If OUTPUT is absent, the renderer accepts a single PNG saved in the working directory, the current Matplotlib figure, or the last Schemdraw drawing. To choose among multiple figures, save the intended one to OUTPUT. The editor limits previews to 40 megapixels and stops the main Python process after two minutes.

## Standalone COM maintenance and development

**Uninstall.cmd** unregisters the add-in from all three hosts. The local runtime and editor stay in %LOCALAPPDATA%\PythonFigures. Close Office before removing that folder if you no longer need it.

The editor uses [AvalonEdit 6.3.1.120](https://github.com/icsharpcode/AvalonEdit) under the [MIT license](app/AvalonEdit-LICENSE.txt).

**Build.ps1** compiles the C# files using the .NET Framework compiler. For integration tests, install the add-in, close Office, then run CheckOffice.exe with Word, PowerPoint, or Excel as its argument from the project directory. Each test saves and reopens sample files, checks the embedded script and preview settings, and verifies picture replacement.

## Build the native packages

Run `Build.ps1` first. With Python 3.10+ and `pyOpenVBA==6.6.3` installed in a development environment, run `python Native/build_native.py` on Windows. The builder updates the [VBA module](Native/PythonFiguresNative.bas) in the three templates, applies the ribbon, updates the existing PowerPoint add-in package and checks the embedded modules before producing the native ZIP. End users do not need the build dependency.
