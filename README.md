# Python Figures for Word, PowerPoint and Excel

Create a plot or circuit in Office, then reopen the picture to change the Python that drew it. The script travels with the picture, even when you copy it between applications. Anyone can view the document without Python.

**[Download the Windows installer](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/Office-Addins-Setup.exe)** · [Check requirements and SHA-256](#install-both-add-ins-on-windows) · [VBA edition](#optional-standalone-native-add-ins) · [COM only](#alternative-com-installation)

[New in 1.5.1](#number-sequences-and-cross-references) · [First figure](#create-a-figure) · [Edit and copy](#edit-and-copy-python-figures) · [Examples](#python-examples) · [Troubleshooting](#troubleshooting) · [Compatibility](#com-and-vba-compatibility)

> **Offline help in English and Portuguese**
>
> Choose **Python Figures → Help** in Office or press **F1** in the editor. The guide opens in your browser, works offline and includes examples you can copy. Use **Ctrl+F** to search or **Print / PDF** to save a copy.
>
> **Ajuda em português** · Abra **Help** na aba Python Figures ou pressione **F1** no editor. Se necessário, clique em **Português** no alto da página.

**Do I need to install Python?** The COM installer and the VBA setup helper (`PrepareEditor.cmd`) automatically prepare private Python environments with **NumPy, Matplotlib, Schemdraw and Pillow**. Stay online during setup. The 30 built-in examples need no manual Python installation. Your own scripts may require additional packages in the environment used by the add-in. Anyone can view the pictures in Office without installing Python.

## Create a figure

1. Place the cursor in Word, select a PowerPoint slide or click an Excel cell.
2. Choose **Python Figures → Matplotlib** for the capacitor plot below. Choose **Schemdraw** for a circuit. You can also paste a script or use **Open .py**.
3. Review the script, then press **F5**. For the plot below, check that the voltage approaches 5 V and the marker reads 100 ms.
4. Choose **Insert Figure**, resize it with a corner handle and save your Office file. The picture contains the script, style, output preference, DPI and transparency settings.

![Python Figures editor showing the Matplotlib source, a capacitor charging curve and the Insert as SVG option](previews/Editor.png)

**Run only code you trust.** F5 runs Python with your Windows permissions. Review shared scripts before running them. Anyone who receives the Office file can recover the code. Remove secrets and share any external data separately.

## Number sequences and cross-references

**Python Figures → Sequences** has four independent counters. You can use them anywhere in the main document, slide deck or workbook, even without a Python picture. Each button inserts **only the next number**. Choose the words, language, spacing and punctuation yourself.

| Button | Portuguese | Example you can write |
| --- | --- | --- |
| Table | Tabela | Table 1 – Component values |
| Figure | Figura | Figura 1 – Circuito RC |
| Chart | Gráfico | Chart 1 – Capacitor voltage |
| Exhibit | Quadro | Quadro 1 – Condições de ensaio |

1. In Word, type `Table ` with a trailing space. Click **Table** and type the description after the number. You can just as easily type `Tabela ` or `Tableau `.
2. To cite that item, type `see Table ` in your sentence. Click **Cross-reference**, search for the entry and confirm. The reference displays the number and does not advance the counter.
3. Choose **Update References** after inserting, removing or moving items. If you insert a table before the first one, the original table and its reference become **2**. The figure, chart and exhibit counters stay unchanged.

| Program | Where the number goes |
| --- | --- |
| Word | Put the cursor in the main text, including a table cell. Word uses native SEQ fields with the fixed names `Tabela`, `Figura`, `Gráfico` and `Quadro`. Linked REF fields use bookmarks. Iguana equations keep their own sequence. |
| PowerPoint | Click inside an ordinary text box without selecting text, or select the slide to create a movable number box. Use one number or reference per box. Keep the number intact when editing the words. Order follows slides, then top to bottom and left to right. Test links in Slide Show. |
| Excel | Select a single empty, unmerged cell with General format outside a structured Excel table. Put your label in the neighboring cell. The number is a numeric formula. References use cell formulas. Order follows sheet tabs, then rows and columns. |

The ribbon language is set in **Defaults**. Changing it leaves your typed words and sequences intact. When moving a picture to another file, recreate the numbering and references in that file. The Python code, embedded data and appearance travel with the picture.

**Upgrading from 1.5** · The automatic caption editor and list insertion commands have been removed. Existing captions, links and lists remain in saved files. **Update References** still refreshes them. A legacy caption using the same sequence name participates in that sequence. **Manage Figures** still lets you find, duplicate, edit and export Python pictures.

![Pick a sequence number by type, location or surrounding text](previews/Cite.png)

[Manage Figures](previews/Manage.png)

## Appearance and local history

**Appearance** changes 2D Matplotlib plots. Try LineWidth `2.5`, LineColor `#00796B` and Grid `Major`. Click **Apply**, then **F5**. Blank values and Keep follow the script. **Save as style** and **Load style** use JSON files. The picture stores the overrides. A standalone .py file contains the code and any embedded DATA list.

![2D plot settings in the Appearance dialog](previews/Appearance.png)

[**History**](previews/History.png) compares the current code with up to ten earlier revisions and available recovery drafts. **Restore to editor** loads a version for review. Run it and update the picture to commit the change. **Save copy .py** exports an earlier version. With history enabled, edited scripts and their data are saved locally every 20 seconds. Closing normally clears the current draft. After an interruption open History from any example. Matching figures can share history on the same PC. Disable and clear this history for sensitive work. Files are stored under `%LOCALAPPDATA%\PythonFigures\History`.

- **Ctrl+Space** or `ax.` opens static suggestions. **Ctrl+/** toggles line comments. Drag column headers in Data to move the X column to the left.
- **Style** adds IEEE, Thesis, LaTeX and Accessible. LaTeX uses Computer Modern math with no external TeX dependency. Check publication requirements separately.
- **Diagnostics → Run tests** checks the private Python, installed libraries, PNG, SVG and PDF rendering and registration settings.
- **Português** · Abra **Defaults**, marque **Português**, salve e reinicie o Office para traduzir os comandos principais. Pressione **F1** para abrir a ajuda em português.

## Parameters, data and personal library

**Change a value without searching the code.** Open **Matplotlib → Parameters**. Set R to 2000 and click **Apply + preview**. With the built-in 100 µF capacitor the marker moves from 100 ms to 200 ms. To edit without running the script, choose **Apply changes**. Parameters detects numeric assignments at the top level such as `R = 1000 # Resistance [Ω]`. Use the units in the code. Calculated expressions stay in Python.

![Changing a numeric value in Parameters](previews/Parameters.png)

### Plot Excel or CSV data

1. In Excel select a single rectangular range including its headings, then choose **Python Figures → From Data**. In Word or PowerPoint, choose **From Data → Import CSV / Excel** or **Paste table**.
2. Review the cells. Put X in the first column and a numeric series in each other column. Choose **Plot columns** to generate a script, review it and press **F5**. Choose **Insert Figure**.
3. Copy the picture to another document with **Ctrl+C** and **Ctrl+V**. Select it and choose **Edit Figure → Data**. Change a value or reimport the source file, click **Apply DATA**, press **F5** and choose **Update Figure**.

![Review and edit the table in Data](previews/Data.png)

CSV, TSV, XLSX and XLSM imports use stored values. Recalculate and save the workbook first. Macros and formulas do not run during import. Dates may appear as serial numbers. Choose up to 1,000 rows including headings, 32 columns and 18,000 bytes of generated Python table code. For larger workbooks, use an Excel selection.

The picture contains a snapshot. Editing the original file does not update a picture automatically. **Apply DATA** changes only the Python list. Use `DATA[0]` for headings and `DATA[1:]` for values in custom scripts. **Plot columns** replaces the script. See **Gallery → Measurement table** for a working example.

**Check data before sharing.** The Office picture, copied script, saved Python file and exported library can all contain imported values. Files opened directly by your own script remain external.

### Save and reuse a model

After previewing a plot, click **Save to Library**. Give it a name and description. **My Figures** shows thumbnails, favorites and recently used models. COM and VBA share `%LOCALAPPDATA%\PythonFigures\Library`. **Export ZIP** includes every saved model. **Import ZIP** adds copies. Review shared code before running it.

**Save PDF** exports compatible plots as vector graphics. Images within a plot retain their pixel resolution. Scripts that produce only bitmaps offer PNG. To keep editing later, save the Office file.

**Editor shortcuts** · Use **Ctrl+F** to find and **Ctrl+H** to replace exact text. Drag the divider between code and preview. **Dark code** switches the editor theme. **Format code** expands indentation tabs and removes trailing spaces after checking that the parsed code is unchanged. Indentation follows the preceding line. The editor selects the error line when Python identifies one in the script.

## Gallery, styles and defaults

Choose **Python Figures → Gallery** or click **Gallery** in the editor. Filter by topic or search for a term such as `Bode`. Select a preview to open its Python source. Review the code, choose a **Style** and press **F5**.

![Gallery showing the circuit, Bode, phasor, PWM and step response examples](previews/Gallery.png)

| Topic | Examples |
| --- | --- |
| Circuits | Capacitor charging, RC circuit, Voltage divider, Series RLC transient, Single-line diagram, Three-phase bridge rectifier, Buck and boost converters |
| Control | Bode plot, Step response, Nyquist plot, Root locus |
| Power | Voltage phasors, Sinusoidal PWM, Three-phase voltages, Harmonic spectrum, Power triangle, Magnetization loop, Transformer saturation, Asymmetric fault current, Symmetrical components, Clarke and Park transforms, Bipolar SPWM inverter, Overcurrent relay curves, Induction motor torque |
| Data | Sensor calibration, Resistance histogram, Temperature map, Fourier spectrum, 3D surface, Measurement table |

**Try it with a Bode plot.** Preview it with **Slides** for large labels and thick lines. Switch to **Journal** and press **F5** to see serif labels and finer lines. Choose **Report** for a light grid, **Grayscale** for gray output or **Original** to use the script’s own formatting. A script can override individual style settings. Grayscale also converts the final colors. Check the target journal’s requirements before publishing.

**Defaults** saves the style, DPI, transparency, SVG preference and editor text size for your Windows account. Choose **Save defaults** to apply them to new figures in all three applications, in both COM and VBA. To restore the original values, choose **Reset → Save defaults**.

**Edit Figure** restores each picture’s own settings. Use 1.5.1 at both ends to preserve the style and output preference when moving a figure. **Copy Python Code** and **Save .py** include the DATA list in the script. A standalone script may need its own formatting to match the Office preview.

[View the Defaults dialog](previews/Defaults.png)

## Edit and copy Python figures

### Edit a figure

1. Select one picture. In Word, use **In Line with Text**. In Excel, select the picture itself so its sizing handles appear.
2. Choose **Python Figures → Edit Figure**. Review the restored script before running it. Opening the editor does not run Python.
3. Change the code and press **F5** to preview. Choose **Update Figure**, then save the Office file.

In the 1.5.1 capacitor example, set R to 2000 in **Parameters**. The label updates automatically. In older scripts, edit the fixed label manually if needed.

### Copy between Word, PowerPoint and Excel

1. Select the picture and press **Ctrl+C**. In Excel, copying a cell range or using **Copy as Picture** can discard the script.
2. In the destination, click in the Word document, select a PowerPoint slide or choose an Excel cell. Press **Ctrl+V** using the default paste option.
3. Select the pasted picture and choose **Python Figures → Edit Figure**. Each copy has its own code. Editing the copy leaves the original unchanged.

Updates replace the picture, so check any animations, effects or links afterward.

### Commands and formats

| Goal | Command |
| --- | --- |
| Copy the stored script without running it | Select the picture and choose **Copy Python Code** on the ribbon. |
| Copy unsaved edits | Choose **Copy Code** inside the editor. Use **Save .py** for a separate script. |
| Enlarge a diagram | Keep **Insert as SVG** selected when available. Vector paths remain sharp. Embedded raster layers retain their original resolution. |
| Insert a bitmap | Clear **Insert as SVG**. Start with 300 DPI and enable **Transparent** for a colored background. |
| Export an image | Use **Save PDF**, **Save SVG** or **Save PNG**. Keep the Office file to edit the script later. |
| Zoom in the editor | **A− / A+** or **Ctrl + mouse wheel** changes the text size. **− / + / Fit** changes the preview. Neither changes the size in Office. |

Both editions read scripts embedded by 1.1, 1.2, 1.3 and 1.4. New figures start at 12 cm wide when space allows. Updates keep the width you set in Office and adjust the height to match the plot.

## Install both add-ins on Windows

**[Download Office-Addins-Setup.exe](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/Office-Addins-Setup.exe)**

Installer **1.5.2** adds **Iguana LaTeX 2.5** to Word and **Python Figures 1.5.1** to Word, PowerPoint and Excel. Both repositories offer the same file. Run it once per Windows account.

1. Use Windows 10 or 11 x64, 64-bit desktop Office and .NET Framework 4.8. Save your work and close all three Office apps.
2. Verify the download before opening it. This release is unsigned. Follow your organization's software policy. In PowerShell, run the following command from the download folder and compare the result with the SHA-256 below.

   ~~~powershell
   Get-FileHash .\Office-Addins-Setup.exe -Algorithm SHA256
   ~~~

   SHA-256: **12C4D2B803318AEFA37BF3CB8F8606B92768439C291EC3B8D5B519D0AF6A5AE9**

3. Open the installer, choose **Next → Install** and stay online. Setup downloads about 108 MB of verified dependencies, including a private Python runtime, Matplotlib, Schemdraw, Tectonic and Poppler. No separate Python or LaTeX setup is required.
4. Choose **Open the tutorial examples folder** if desired, then **Finish**. You can also find **Tutorial examples** in the Start menu.
5. Open a blank Word document and check both tabs. Try **Iguana LaTeX → New Formula** in Quick mode. Turn Quick mode off for TikZ and CircuitikZ. The first full render may download more packages. In **Python Figures**, choose **Matplotlib**, press **F5**, then choose **Insert Figure**. Only run trusted code.

To uninstall, close Office and remove **Iguana LaTeX and Python Figures** from Windows Installed apps. Setup replaces earlier COM registrations but leaves standalone files in place. To return to a separate COM edition after removal, run its installer again. Disable duplicate native templates if needed.

[Installer source, build instructions and tests](installer/BUILD.md)

## Optional standalone native add-ins

**Native VBA 1.5.1** uses the same embedded script format as the COM edition. [Edit and copy figures](#edit-and-copy-python-figures) in either edition. To upgrade, close Office, replace the old add-ins and run **PrepareEditor.cmd** again, even if Python is already installed. The combined installer installs COM only.

**[Download the three add-ins and shared editor (ZIP)](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins/raw/refs/heads/main/downloads/PythonFigures-Native-Office.zip)**

1. Extract the entire ZIP to a permanent folder. Run **PrepareEditor.cmd** once. It sets up a private Python environment and the shared editor under `%LOCALAPPDATA%\PythonFigures`. Setup needs Windows x64, .NET Framework 4.8, curl.exe and internet access.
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

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| The tab is missing | Restart Office. For COM, check **File → Options → Add-ins → COM Add-ins → Go**. For VBA, load the correct template and check that COM is inactive. |
| Help or the editor is missing | Update the complete package. For VBA, run **PrepareEditor.cmd** again and reload the new add-ins. |
| Edit Figure cannot find code | Select one picture. Update older tagged figures once in PowerPoint before copying. If no script was embedded, open or paste the original code and update once. |
| The pasted picture lost its script | Copy the original picture with **Ctrl+C** and use normal **Ctrl+V**. Avoid screenshots, bitmap paste and clearing the picture title. |
| Save SVG is unavailable | A script that outputs only pixels can still produce a PNG. Test the built-in Matplotlib example to check vector export. |
| Insert or Update is disabled | Press **F5** after changing the code, style, DPI or transparency. Check the last error line under the preview. |
| A file or module is missing | Use an absolute path for data. Check dependencies in the add-in’s private Python environment. |
| The render times out | Reduce the figure dimensions or DPI. Previews are limited to 40 megapixels and 120 seconds. |

## Python examples

| [Matplotlib example](app/examples/Matplotlib.py) | [Schemdraw example](app/examples/Schemdraw.py) |
| --- | --- |
| ![Matplotlib plot](previews/Matplotlib.png) | ![Schemdraw circuit](previews/Schemdraw.png) |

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

## Tutorials

[Watch the Windows installation tutorial on YouTube](https://youtu.be/yYLnxWQPEJs) · [Follow the hands-on RC circuit tutorial](https://youtu.be/GgJbzO8BhnE)

**[Watch the installation and usage tutorials on YouTube](https://www.youtube.com/playlist?list=PLVGxsPiT4zko)**

> **Using the RC video with version 1.5.1** · The circuit and equations still apply. Use **Insert Figure** in place of **Insert PNG**. To change an existing picture, select **Edit Figure**, press **F5** after editing, then choose **Update Figure**. Drag a corner in Office to resize. Saving a separate `.py` file is optional. The current editor supports both SVG and PNG.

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

Open **Python Figures → Matplotlib** or **Schemdraw**, choose **Open .py**, select a script and press **F5**. The Schemdraw example uses the `OUTPUT`, `DPI` and `TRANSPARENT` variables supplied by the add-in.

## COM and VBA compatibility

**Python Figures 1.5.1 uses the same picture format in both editions.** You can create a figure with COM and edit it with native VBA, or start with VBA and edit with COM. Only one edition needs to be active in each application.

For example, copy a picture from PowerPoint running COM and paste it into Word running VBA. In Word, select the picture, choose **Python Figures → Edit Figure**, review the code, press **F5** and choose **Update Figure**. Save the document. A colleague using COM can reopen the updated figure without a separate `.py` file.

**All 36 automated picture editing tests passed** in the 1.5 compatibility run on desktop Office for Windows. The first two result columns cover the 18 cross-edition tests. The last two cover the same workflows within a single edition. Each arrow points from the edition that created the figure to the one that edited it.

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

Two VBA pastes from PowerPoint needed a second attempt, one into Word and one into Excel. The tests opened a copy of the original file within the same application and used normal copy and paste between applications. Each test resized the original picture to 271 points (about 9.56 cm), saved and reopened the destination, then checked the code and settings. The edit changed R from 2 to 3 kΩ using the parameter editor logic, updated the embedded table from 5 to 4 V, switched from Journal to Report, raised the resolution from 160 to 170 DPI and turned off transparency. After saving and reopening, the new code and settings were intact, the SVG paths had changed and the width was preserved.

**Copy Python Code** also passed in each of the six application and edition combinations. Separately, all 30 gallery examples rendered in all nine styles, producing 270 sets of PNG, SVG and PDF files.

The tests called COM commands and VBA macros directly with the shared editor. Both Excel editions started from a selected range. Test adapters selected an automated editor and reported errors to the test runner. Ribbon clicks and Paste Special were outside the test scope.

### Number sequence tests in Python Figures 1.5.1

| Windows desktop application | COM insertions | VBA insertions | Number references |
| --- | --- | --- | --- |
| Word | 4 of 4 | 4 of 4 | 2 of 2 |
| PowerPoint | 4 of 4 | 4 of 4 | 2 of 2 |
| Excel | 4 of 4 | 4 of 4 | 2 of 2 |

In each application, tests called the installed COM handlers and loaded VBA macros directly. COM created the first number in each of the four sequences. VBA continued each sequence at 2 in the same file. Both editions inserted a number reference and refreshed it. The 24 numbers and six references were checked in the saved Office files. Separate tests covered reordering, saving and reopening. The tests exercised the commands and reference picker without clicking the ribbon.

Version 1.5.1 also refreshed six files from 1.5 using the other edition in the same application. All 36 earlier link destinations, figure lists and embedded Python sources passed a second check of the saved files.

### Earlier caption compatibility tests in Python Figures 1.5

These results document the previous caption workflow. Version 1.5.1 uses the number sequences described above.

| Same file reopened in the other edition | COM → VBA | VBA → COM |
| --- | --- | --- |
| Word | ✅ Pass | ✅ Pass |
| PowerPoint | ✅ Pass | ✅ Pass |
| Excel | ✅ Pass | ✅ Pass |

In these six additional tests the first edition created a caption, six linked references and a list of figures. The other edition edited the Python code and data, renamed the ID, changed the caption and inserted a numbered figure ahead of it. After refreshing, saving and reopening the file, the original figure was **Figura 2**. The list, six reference formats and all **36 hyperlink destinations** were checked in the saved Office files. Test adapters supplied dialog values to the shared reference engine.

The tests used one file at a time. Numbering and references belong to each destination file. In a separate Word test, chapter numbers (1.1 and 1-1), Roman numerals, duplicate ID detection and exclusion from the list also passed.

## Standalone COM maintenance and development

**Uninstall.cmd** unregisters the add-in from all three hosts. The local runtime and editor stay in %LOCALAPPDATA%\PythonFigures. Close Office before removing that folder if you no longer need it.

The editor uses [AvalonEdit 6.3.1.120](https://github.com/icsharpcode/AvalonEdit) under the [MIT license](app/AvalonEdit-LICENSE.txt).

**Build.ps1** compiles the C# files using the .NET Framework compiler. For integration tests, install the add-in, close Office, then run CheckOffice.exe with Word, PowerPoint, or Excel as its argument from the project directory. Each test saves and reopens sample files, checks the embedded script and preview settings, and verifies picture replacement.

Run `python check_gallery.py` with the rendering dependencies installed to test all 270 example and style combinations. Run `python check_tools.py` to test parameters and tabular imports. The gallery test checks PNG, SVG and PDF output and verifies gray levels for the Grayscale style.

To test the Word reference dialogs, close Word, run `.\Build.ps1` and then `.\app\CheckReferences.exe` from this directory. It verifies number insertion, a forward reference and the picture manager. Close all three Office apps before running `.\app\CheckSequences.exe` to test the four counters, links and reordering in each program. It saves test files under the local temporary directory.

## Build the native packages

Run `Build.ps1` first. With Python 3.10+ and `pyOpenVBA==6.6.3` installed in a development environment, run `python Native/build_native.py` on Windows. The builder updates the [VBA module](Native/PythonFiguresNative.bas) in the three templates, applies the ribbon, updates the existing PowerPoint add-in package and checks the embedded modules before producing the native ZIP. End users do not need the build dependency.
