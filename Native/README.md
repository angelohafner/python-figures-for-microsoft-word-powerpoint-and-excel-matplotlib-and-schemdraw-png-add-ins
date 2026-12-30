# Python Figures 1.1 for Windows Office (VBA)

Use the native add-in for each Office application. The three add-ins use one shared local editor and Python installation. They do not require COM registration.

## Before you start

**Upgrading from 1.0?** Close Office and the editor. Extract the complete new ZIP and run **PrepareEditor.cmd** again. It reuses the existing native Python runtime and updates the shared editor. Replace all three add-ins or load them from the new folder. To switch to the native ribbon, uncheck Python Figures under File > Options > Add-ins > Manage > COM Add-ins > Go in each host, then restart it. While the COM edition is connected, the native tab stays hidden to avoid duplicates.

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
2. Review the script, press **F5** and choose **Insert PNG**. Save the Office file. The picture carries the script, DPI and transparency. Saving a separate Python file is optional.
3. Select one picture and choose **Edit Figure**. Review and edit the restored code, press **F5**, then choose **Update Figure**. Save again. The editor runs Python only when you request a preview.

## Copy between Word, PowerPoint and Excel

Select the picture itself, press **Ctrl+C**, choose the destination and press **Ctrl+V**. In Word use **In Line with Text**. In Excel select the picture by its border, not the cells underneath it. PowerPoint accepts a single picture on a slide.

Use **Python Figures → Edit Figure** on the pasted picture. The copy is independent. The same steps work in all six directions and use the COM edition's picture format.

- Keep the picture title intact. Bitmap paste, screenshots and PNG export can discard the code.
- For older PowerPoint figures with code in a tag, update once in PowerPoint before copying. For older pictures with no code, paste or open the original script once and update.
- Do not include secrets. Recipients can recover the script. External data and additional packages must be available separately to render again.
- The editor supplies `OUTPUT`, `DPI` and `TRANSPARENT`. Use absolute paths for external files. A standard Matplotlib plot needs no explicit save command.

The add-ins already include the module in `PythonFiguresNative.bas`. No manual import is required.
