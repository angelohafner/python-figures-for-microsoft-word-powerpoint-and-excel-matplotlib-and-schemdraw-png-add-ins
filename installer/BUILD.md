# Building the combined Windows installer

Installer 1.5.2 pairs Iguana LaTeX 2.5 with Python Figures 1.5.1. The Iguana build includes the optional Word template alongside the COM files. Rebuild the template after changing its embedded VBA project.

Use Windows x64, Windows PowerShell or PowerShell 7, the .NET Framework 4.8 compiler and Inno Setup 6.7.3. The installer uses the existing COM projects from both repositories.

1. Clone [Iguana LaTeX](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references) and [Python Figures](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins). Use their checked-in binaries or run the respective build scripts first.
2. Open the installer directory in either clone. Run the following command with your actual paths.

~~~powershell
.\Build.ps1 -Iguana C:\src\Iguana -Figures C:\src\Figures -ISCC 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'
~~~

The output is dist\Office-Addins-Setup.exe. The build compiles a suite-specific FigureStudio.exe to use the adjacent private Python runtime. It embeds both COM add-ins, both editors, 30 Python scripts with PNG thumbnails, the RC tutorial files, Guide.txt and the bilingual offline guide from the Python Figures app/Help.html file. FigureStudio uses AvalonEdit 6.3.1.120 for .NET Framework 4.6.2. Its DLL and MIT license are included in the Python Figures app folder. The packages.lock file lists names, source URLs, SHA-256 hashes and uncompressed sizes. Setup verifies downloads before extraction. A new release of the PDF tools may require updating the path in Suite.iss.

## Testing

Run `python check_tools.py` in the Python Figures source folder to verify the CSV, Excel and parameter tools.

In the Python Figures repository, run `python check_gallery.py` with the rendering dependencies installed. This checks all 30 examples with the nine styles, including the PNG, SVG and PDF output for each combination.

Add -Sandbox to the build command to generate a separate test installer with isolated Office registry entries. Run it and then use the following command from this directory.

~~~powershell
.\Verify.ps1 -Root "$env:LOCALAPPDATA\OfficeScienceSuiteTest" -Prefix 'OfficeScienceSetupTest\Software\'
~~~

Uninstall the test edition from Windows Installed apps. For end-to-end checks, install the production edition, close Office and run the commands below. CheckHosts.ps1 uses the generated Studio.local.cs, starts the desktop Office applications, tests the COM connections and exercises the rendering and insertion code in temporary documents.

~~~powershell
.\Verify.ps1 -Root "$env:LOCALAPPDATA\OfficeScienceSuite"
.\CheckHosts.ps1 -Iguana C:\src\Iguana -Figures C:\src\Figures
~~~

To check Python Figures 1.5.1 sequence dialogs and fields, close Word, switch to the Python Figures source folder and run `.\Build.ps1` followed by `.\app\CheckReferences.exe`. The test closes its temporary document without saving.

The installer uses Inno Setup by Jordan Russell and Martijn Laan. It retrieves dependencies directly from the providers named in Guide.txt. The release is unsigned. No Office security policy changes are needed.
