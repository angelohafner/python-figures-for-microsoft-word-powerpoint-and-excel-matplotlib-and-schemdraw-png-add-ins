# Python Figures 1.5.1 for Windows Office (VBA)

Use the native add-in for each Office application. The three add-ins use one shared local editor and Python installation. They do not require COM registration.

[Install](#before-you-start) · [New in 1.5.1](#number-sequences-and-cross-references) · [Create and edit](#create-and-edit) · [Copy between applications](#copy-between-word-powerpoint-and-excel) · [Troubleshooting](#troubleshooting) · [Test results](#com-and-vba-compatibility)

**Offline guide** · Choose **Python Figures → Help** or press **F1** in the editor. The guide includes instructions for the gallery and styles, two Python snippets, a worked RC circuit exercise, shortcuts and fixes for common problems. You can also open `app/Help.html` directly from the extracted ZIP.

**Ajuda em português** · Pressione **F1** no editor e escolha **Português**. Use **Ctrl+F** para buscar um assunto ou **Imprimir / PDF** para salvar o guia.

**Do I need to install Python?** The COM installer and the VBA setup helper (`PrepareEditor.cmd`) automatically prepare private Python environments with **NumPy, Matplotlib, Schemdraw and Pillow**. Stay online during setup. The 30 built-in examples need no manual Python installation. Your own scripts may require additional packages in the environment used by the add-in. Anyone can view the pictures in Office without installing Python.

## Before you start

**Updating an existing installation?** Close Office and the editor. Extract the complete new ZIP and run **PrepareEditor.cmd** again. It reuses the existing native Python runtime and updates the shared editor. Replace all three add-ins or load them from the new folder. To switch to the native ribbon, uncheck Python Figures under File > Options > Add-ins > Manage > COM Add-ins > Go in each host, then restart it. While the COM edition is connected, the native tab stays hidden to avoid duplicates.

For a first installation, extract the full ZIP to a permanent folder. Run PrepareEditor.cmd once to download the private Python environment and copy the editor into %LOCALAPPDATA%\PythonFigures. This step requires internet access, curl.exe, and Windows x64 with .NET Framework 4.8. No Office add-in registration is performed by the helper.

## Load from Office

Open File > Options > Add-ins. At the bottom choose the appropriate Manage option and click Go.

- Word: Word Add-ins or Templates > Global templates and add-ins > Add > PythonFigures.dotm.
- PowerPoint: PowerPoint Add-ins > Add New > PythonFigures.ppam.
- Excel: Excel Add-ins > Browse > PythonFigures.xlam.

Confirm the selection and make sure the add-in is checked. Keep the files in place. If Word unloads the template after exiting, select it again under Global templates and add-ins.

These add-ins contain unsigned VBA macros. Follow your organization's macro policy. Only use files and Python code you trust. Python runs with your Windows account permissions.

## Create and edit

1. Choose **Python Figures → Matplotlib** or **Schemdraw**. Use the example, paste code or choose **Open .py**.
2. Review the script, press **F5** and choose **Insert Figure**. Save the Office file. The picture carries the script, style, output preference, DPI and transparency. Saving a separate Python file is optional.
3. Select one picture and choose **Edit Figure**. Review and edit the restored code, press **F5**, then choose **Update Figure**. Save again. The editor runs Python only when you request a preview.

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

## Appearance and local history

**Appearance** changes 2D Matplotlib plots. Try LineWidth `2.5`, LineColor `#00796B` and Grid `Major`. Click **Apply**, then **F5**. Blank values and Keep follow the script. **Save as style** and **Load style** use JSON files. The picture stores the overrides. A standalone .py file contains the code and any embedded DATA list.

**History** compares the current code with up to ten earlier revisions and available recovery drafts. **Restore to editor** loads a version for review. Run it and update the picture to commit the change. **Save copy .py** exports an earlier version. With history enabled, edited scripts and their data are saved locally every 20 seconds. Closing normally clears the current draft. After an interruption open History from any example. Matching figures can share history on the same PC. Disable and clear this history for sensitive work. Files are stored under `%LOCALAPPDATA%\PythonFigures\History`.

- **Ctrl+Space** or `ax.` opens static suggestions. **Ctrl+/** toggles line comments. Drag column headers in Data to move the X column to the left.
- **Style** adds IEEE, Thesis, LaTeX and Accessible. LaTeX uses Computer Modern math with no external TeX dependency. Check publication requirements separately.
- **Diagnostics → Run tests** checks the private Python, installed libraries, PNG, SVG and PDF rendering and registration settings.
- **Português** · Abra **Defaults**, marque **Português**, salve e reinicie o Office para traduzir os comandos principais. Pressione **F1** para abrir a ajuda em português.

## Parameters, data and personal library

**Change a value without searching the code.** Open **Matplotlib → Parameters**. Set R to 2000 and click **Apply + preview**. With the built-in 100 µF capacitor the marker moves from 100 ms to 200 ms. To edit without running the script, choose **Apply changes**. Parameters detects numeric assignments at the top level such as `R = 1000 # Resistance [Ω]`. Use the units in the code. Calculated expressions stay in Python.

### Plot Excel or CSV data

1. In Excel select a single rectangular range including its headings, then choose **Python Figures → From Data**. In Word or PowerPoint, choose **From Data → Import CSV / Excel** or **Paste table**.
2. Review the cells. Put X in the first column and a numeric series in each other column. Choose **Plot columns** to generate a script, review it and press **F5**. Choose **Insert Figure**.
3. Copy the picture to another document with **Ctrl+C** and **Ctrl+V**. Select it and choose **Edit Figure → Data**. Change a value or reimport the source file, click **Apply DATA**, press **F5** and choose **Update Figure**.

CSV, TSV, XLSX and XLSM imports use stored values. Recalculate and save the workbook first. Macros and formulas do not run during import. Dates may appear as serial numbers. Choose up to 1,000 rows including headings, 32 columns and 18,000 bytes of generated Python table code. For larger workbooks, use an Excel selection.

The picture contains a snapshot. Editing the original file does not update a picture automatically. **Apply DATA** changes only the Python list. Use `DATA[0]` for headings and `DATA[1:]` for values in custom scripts. **Plot columns** replaces the script. See **Gallery → Measurement table** for a working example.

**Check data before sharing.** The Office picture, copied script, saved Python file and exported library can all contain imported values. Files opened directly by your own script remain external.

### Save and reuse a model

After previewing a plot, click **Save to Library**. Give it a name and description. **My Figures** shows thumbnails, favorites and recently used models. COM and VBA share `%LOCALAPPDATA%\PythonFigures\Library`. **Export ZIP** includes every saved model. **Import ZIP** adds copies. Review shared code before running it.

**Save PDF** exports compatible plots as vector graphics. Images within a plot retain their pixel resolution. Scripts that produce only bitmaps offer PNG. To keep editing later, save the Office file.

**Editor shortcuts** · Use **Ctrl+F** to find and **Ctrl+H** to replace exact text. Drag the divider between code and preview. **Dark code** switches the editor theme. **Format code** expands indentation tabs and removes trailing spaces after checking that the parsed code is unchanged. Indentation follows the preceding line. The editor selects the error line when Python identifies one in the script.

## Gallery, styles and defaults

Choose **Python Figures → Gallery** or click **Gallery** in the editor. Filter by topic or search for a term such as `Bode`. Select a preview to open its Python source. Review the code, choose a **Style** and press **F5**.

| Topic | Examples |
| --- | --- |
| Circuits | Capacitor charging, RC circuit, Voltage divider, Series RLC transient, Single-line diagram, Three-phase bridge rectifier, Buck and boost converters |
| Control | Bode plot, Step response, Nyquist plot, Root locus |
| Power | Voltage phasors, Sinusoidal PWM, Three-phase voltages, Harmonic spectrum, Power triangle, Magnetization loop, Transformer saturation, Asymmetric fault current, Symmetrical components, Clarke and Park transforms, Bipolar SPWM inverter, Overcurrent relay curves, Induction motor torque |
| Data | Sensor calibration, Resistance histogram, Temperature map, Fourier spectrum, 3D surface, Measurement table |

**Try it with a Bode plot.** Preview it with **Slides** for large labels and thick lines. Switch to **Journal** and press **F5** to see serif labels and finer lines. Choose **Report** for a light grid, **Grayscale** for gray output or **Original** to use the script’s own formatting. A script can override individual style settings. Grayscale also converts the final colors. Check the target journal’s requirements before publishing.

**Defaults** saves the style, DPI, transparency, SVG preference and editor text size for your Windows account. Choose **Save defaults** to apply them to new figures in all three applications, in both COM and VBA. To restore the original values, choose **Reset → Save defaults**.

**Edit Figure** restores each picture’s own settings. Use 1.5.1 at both ends to preserve the style and output preference when moving a figure. **Copy Python Code** and **Save .py** include the DATA list in the script. A standalone script may need its own formatting to match the Office preview.

## Copy between Word, PowerPoint and Excel

Select the picture itself, press **Ctrl+C**, choose the destination and press **Ctrl+V**. In Word use **In Line with Text**. In Excel select the picture by its border, not the cells underneath it. PowerPoint accepts a single picture on a slide.

Use **Python Figures → Edit Figure** on the pasted picture. The copy is independent. The same steps work in all six directions and use the COM edition's picture format.

- Keep the picture title intact. Bitmap paste, screenshots and PNG export can discard the code.
- For older PowerPoint figures with code in a tag, update once in PowerPoint before copying. For older pictures with no code, paste or open the original script once and update.
- Do not include secrets. Recipients can recover the script. External data and additional packages must be available separately to render again.
- The editor supplies `OUTPUT`, `DPI` and `TRANSPARENT`. Use absolute paths for external files. A standard Matplotlib plot needs no explicit save command.

The add-ins already include the module in `PythonFiguresNative.bas`. No manual import is required.

## Editor controls and formats

- **Vector graphics.** Press **F5** to preview a plot or circuit. With the initial defaults, **Insert as SVG** is selected when Matplotlib or Schemdraw produces a vector version. Clear it to insert a PNG. **Save PDF**, **Save SVG** and **Save PNG** export separate files. Scripts that produce only pixels use PNG automatically. Photos and raster layers remain pixels inside SVG.
- **Sizing in Office.** Choose **Insert Figure**, then drag a corner handle in Word, PowerPoint or Excel. New pictures start at 12 cm wide when space allows. **Update Figure** keeps the width you set and adjusts the height to the new proportions.
- **Editor.** Python syntax highlighting and line numbers are on by default. Use **A− / A+** or **Ctrl + mouse wheel** to zoom the code. Use **− / +** and **Fit** to inspect the preview. Zoom affects only the editor.
- **Copy code.** Select one picture and choose **Python Figures → Copy Python Code** to copy the embedded script without running it. Inside the editor, **Copy Code** copies the current text, including unsaved edits.

Both editions read scripts embedded by 1.1, 1.2, 1.3 and 1.4. To continue working with an older Office installation that cannot edit SVG, clear **Insert as SVG** before inserting or updating a picture. The Office file keeps the editable script. Exported SVG and PNG files are for viewing and sharing.

[RC circuit video](https://youtu.be/GgJbzO8BhnE)

> **Using the RC video with version 1.5.1** · The circuit and equations still apply. Use **Insert Figure** in place of **Insert PNG**. To change an existing picture, select **Edit Figure**, press **F5** after editing, then choose **Update Figure**. Drag a corner in Office to resize. Saving a separate `.py` file is optional. The current editor supports both SVG and PNG.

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
