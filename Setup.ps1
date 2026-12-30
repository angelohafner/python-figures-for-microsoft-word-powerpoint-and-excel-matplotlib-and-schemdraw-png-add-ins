param([switch]$Remove)
$ErrorActionPreference='Stop'
$id='PythonFigures.Connect'
$guid='{554764AF-2CE0-4353-88B8-B20386EB5313}'
$base='HKCU:\Software\Classes'
$cls="$base\CLSID\$guid"
$keys=@('Word','PowerPoint','Excel') | ForEach-Object {"HKCU:\Software\Microsoft\Office\$_\Addins\$id"}
$dest=Join-Path $env:LOCALAPPDATA 'PythonFigures\app'
if($Remove){
    foreach($key in @($keys)+@($cls,"$base\$id")){
        if(Test-Path -LiteralPath $key){Remove-Item -LiteralPath $key -Recurse -Force}
    }
    Write-Host 'Add-in unregistered. Restart Office. The private Python environment and editor remain in %LOCALAPPDATA%\PythonFigures.'
    return
}
& "$PSScriptRoot\Runtime.ps1"
New-Item -ItemType Directory -Force -Path "$dest\examples" | Out-Null
Get-ChildItem "$PSScriptRoot\app\examples" -File | Where-Object Extension -in '.py','.png' | Copy-Item -Destination "$dest\examples" -Force
foreach($file in 'PythonFigures.dll','ICSharpCode.AvalonEdit.dll','AvalonEdit-LICENSE.txt','Help.html','FigureStudio.exe','render.py','figure_tools.py'){
    Copy-Item -LiteralPath "$PSScriptRoot\app\$file" -Destination "$dest\$file" -Force
}
$dll=Join-Path $dest 'PythonFigures.dll'
function Set-FigureRegistration($key,$value){
    New-Item -Path $key -Force | Out-Null
    Set-Item -LiteralPath $key -Value $value
}
Set-FigureRegistration "$base\$id" 'Python Figures'
Set-FigureRegistration "$base\$id\CLSID" $guid
Set-FigureRegistration $cls 'Python Figures'
Set-FigureRegistration "$cls\ProgID" $id
$server="$cls\InprocServer32"
Set-FigureRegistration $server 'mscoree.dll'
Set-ItemProperty $server ThreadingModel Both
Set-ItemProperty $server Class FigureConnect
Set-ItemProperty $server Assembly ([Reflection.AssemblyName]::GetAssemblyName($dll).FullName)
Set-ItemProperty $server RuntimeVersion 'v4.0.30319'
Set-ItemProperty $server CodeBase ([uri]$dll).AbsoluteUri
foreach($key in $keys){
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty $key FriendlyName 'Python Figures'
    Set-ItemProperty $key Description 'Render Python plots and circuits as editable SVG or PNG pictures.'
    New-ItemProperty $key LoadBehavior -PropertyType DWord -Value 3 -Force | Out-Null
}
Write-Host 'Installed. Restart Word, Excel and PowerPoint to see Python Figures.'
