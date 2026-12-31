$ErrorActionPreference='Stop'
& "$PSScriptRoot\Runtime.ps1"
$dest=Join-Path $env:LOCALAPPDATA 'PythonFigures\app'
New-Item -ItemType Directory -Force -Path "$dest\examples" | Out-Null
Get-ChildItem "$PSScriptRoot\app\examples" -File | Where-Object Extension -in '.py','.png' | Copy-Item -Destination "$dest\examples" -Force
foreach($file in 'ICSharpCode.AvalonEdit.dll','AvalonEdit-LICENSE.txt','Help.html','FigureStudio.exe','render.py','figure_tools.py'){
    Copy-Item -LiteralPath "$PSScriptRoot\app\$file" -Destination "$dest\$file" -Force
}
Set-Content -LiteralPath "$dest\native-editor-1.5.1.txt" -Value 'Python Figures 1.5.1' -Encoding ASCII
Write-Host 'Editor ready. Load the native add-in from your Office application.'
