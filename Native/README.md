# Python Figures 1.3 for Windows Office (VBA)

Use the native add-in for each Office application. The three add-ins use one shared local editor and Python installation. They do not require COM registration.

[Install](#before-you-start) · [New in 1.3](#gallery-styles-and-defaults) · [Create and edit](#create-and-edit) · [Copy between applications](#copy-between-word-powerpoint-and-excel) · [Troubleshooting](#troubleshooting) · [Test results](#com-and-vba-compatibility)

**Offline guide** · Choose **Python Figures → Help** or press **F1** in the editor. The guide includes instructions for the gallery and styles, two Python snippets, a worked RC circuit exercise, shortcuts and fixes for common problems. You can also open `app/Help.html` directly from the extracted ZIP.

**Ajuda em português** · Pressione **F1** no editor e escolha **Português**. Use **Ctrl+F** para buscar um assunto ou **Imprimir / PDF** para salvar o guia.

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

## Gallery, styles and defaults

Choose **Python Figures → Gallery** or click **Gallery** in the editor. Filter by topic or search for a term such as `Bode`. Select a preview to open its Python source. Review the code, choose a **Style** and press **F5**.

| Topic | Examples |
| --- | --- |
| Circuits | Capacitor charging, RC circuit, voltage divider |
| Control | Bode plot, step response |
| Power | Voltage phasors, sinusoidal PWM, three-phase voltages, harmonic spectrum |
| Data | Sensor calibration, resistance histogram, temperature map |

**Try it with a Bode plot.** Preview it with **Slides** for large labels and thick lines. Switch to **Journal** and press **F5** to see serif labels and finer lines. Choose **Report** for a light grid, **Grayscale** for gray output or **Original** to use the script’s own formatting. A script can override individual style settings. Grayscale also converts the final colors. Check the target journal’s requirements before publishing.

**Defaults** saves the style, DPI, transparency, SVG preference and editor text size for your Windows account. Choose **Save defaults** to apply them to new figures in all three applications, in both COM and VBA. To restore the original values, choose **Reset → Save defaults**.

**Edit Figure** restores each picture’s own settings. Use 1.3 at both ends to preserve the style and output preference when moving a figure. **Copy Python Code** and **Save .py** give you just the script. A standalone script may need its own formatting to match the Office preview.

## Copy between Word, PowerPoint and Excel

Select the picture itself, press **Ctrl+C**, choose the destination and press **Ctrl+V**. In Word use **In Line with Text**. In Excel select the picture by its border, not the cells underneath it. PowerPoint accepts a single picture on a slide.

Use **Python Figures → Edit Figure** on the pasted picture. The copy is independent. The same steps work in all six directions and use the COM edition's picture format.

- Keep the picture title intact. Bitmap paste, screenshots and PNG export can discard the code.
- For older PowerPoint figures with code in a tag, update once in PowerPoint before copying. For older pictures with no code, paste or open the original script once and update.
- Do not include secrets. Recipients can recover the script. External data and additional packages must be available separately to render again.
- The editor supplies `OUTPUT`, `DPI` and `TRANSPARENT`. Use absolute paths for external files. A standard Matplotlib plot needs no explicit save command.

The add-ins already include the module in `PythonFiguresNative.bas`. No manual import is required.

## Editor controls and formats

- **Vector graphics.** Press **F5** to preview a plot or circuit. With the initial defaults, **Insert as SVG** is selected when Matplotlib or Schemdraw produces a vector version. Clear it to insert a PNG. **Save SVG** and **Save PNG** export separate files. Scripts that produce only pixels use PNG automatically. Photos and raster layers remain pixels inside SVG.
- **Sizing in Office.** Choose **Insert Figure**, then drag a corner handle in Word, PowerPoint or Excel. New pictures start at 12 cm wide when space allows. **Update Figure** keeps the width you set and adjusts the height to the new proportions.
- **Editor.** Python syntax highlighting and line numbers are on by default. Use **A− / A+** or **Ctrl + mouse wheel** to zoom the code. Use **− / +** and **Fit** to inspect the preview. Zoom affects only the editor.
- **Copy code.** Select one picture and choose **Python Figures → Copy Python Code** to copy the embedded script without running it. Inside the editor, **Copy Code** copies the current text, including unsaved edits.

Both editions read scripts embedded by 1.1 and 1.2. To continue working with an older Office installation that cannot edit SVG, clear **Insert as SVG** before inserting or updating a picture. The Office file keeps the editable script. Exported SVG and PNG files are for viewing and sharing.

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

**Python Figures 1.3 uses the same picture format in both editions.** You can create a figure with COM and edit it with native VBA, or start with VBA and edit with COM. Only one edition needs to be active in each application.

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

The tests opened a copy of the original file within the same application and used normal copy and paste between applications. One paste from Excel (VBA) to Word (COM) needed a second attempt. Each test resized the original picture to 271 points (about 9.56 cm), saved and reopened the destination, then checked the code and settings. The edit changed the resistance from 2 to 3 kΩ, switched from Journal to Report, raised the resolution from 160 to 170 DPI and turned off transparency. After saving and reopening, the new code and settings were intact, the SVG paths had changed and the width was preserved.

**Copy Python Code** also passed in each of the six application and edition combinations. Separately, all 12 gallery examples rendered in all five styles, producing 60 PNG and SVG pairs.

The tests called the COM commands and VBA macros directly. Test adapters selected an automated editor and reported errors to the test runner. Ribbon clicks and Paste Special were outside the test scope.
