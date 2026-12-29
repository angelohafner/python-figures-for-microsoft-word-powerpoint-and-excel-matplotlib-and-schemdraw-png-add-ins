# Python Figures for Windows Office

Use the native add-in for each Office application. The three add-ins use one shared local editor and Python installation. They do not require COM registration.

## Before you start

If Python Figures is already installed on this computer, keep its editor and Python environment. To switch to the native ribbon, uncheck Python Figures under File > Options > Add-ins > Manage > COM Add-ins > Go in each host, then restart it. While the COM edition is connected, the native tab stays hidden to avoid duplicates.

On another PC, extract the full ZIP to a permanent folder. Run PrepareEditor.cmd once to download the private Python environment and copy the editor into %LOCALAPPDATA%\PythonFigures. This step requires internet access, curl.exe, and Windows x64 with .NET Framework 4.8. No Office add-in registration is performed by the helper.

## Load from Office

Open File > Options > Add-ins. At the bottom choose the appropriate Manage option and click Go.

- Word: Word Add-ins or Templates > Global templates and add-ins > Add > PythonFigures.dotm.
- PowerPoint: PowerPoint Add-ins > Add New > PythonFigures.ppam.
- Excel: Excel Add-ins > Browse > PythonFigures.xlam.

Confirm the selection and make sure the add-in is checked. Keep the files in place. If Word unloads the template after exiting, select it again under Global templates and add-ins.

These add-ins contain unsigned VBA macros. Follow your organization's macro policy. Only use files and Python code you trust. Python runs with your Windows account permissions.

## Use

Select the Python Figures tab. Choose Matplotlib or Schemdraw, then paste your own code or use Open .py. Press F5 to render a preview. Use Save .py if you want to edit your script later. Choose Insert PNG to embed only the picture. Word inserts it inline, PowerPoint centers it on the slide, and Excel positions it at the active cell.

Use Replace PNG on one selected embedded picture to generate a replacement. Open the saved script again. The picture contains no Python source. The editor supports OUTPUT, DPI and TRANSPARENT for explicit file export. A regular Matplotlib plot can be captured without a save command. Use absolute paths for input data.

PythonFiguresNative.bas is included for inspection only. Each add-in already contains the macro module.
