$ErrorActionPreference='Stop'
& "$PSScriptRoot\Runtime.ps1"
$dest=Join-Path $env:LOCALAPPDATA 'PythonFigures\app'
New-Item -ItemType Directory -Force -Path "$dest\examples" | Out-Null
foreach($file in 'FigureStudio.exe','render.py','examples\Matplotlib.py','examples\Schemdraw.py'){
    Copy-Item -LiteralPath "$PSScriptRoot\app\$file" -Destination "$dest\$file" -Force
}
Write-Host 'Editor ready. Load the native add-in from your Office application.'
