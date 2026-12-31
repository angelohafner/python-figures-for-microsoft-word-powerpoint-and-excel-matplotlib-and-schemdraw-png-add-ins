param([string]$Iguana="$PSScriptRoot\..\github-readme",[string]$Figures="$PSScriptRoot\..\PythonFigures\GitHub")
$ErrorActionPreference='Stop'
$root="$env:LOCALAPPDATA\OfficeScienceSuite"
if(Get-Process WINWORD,EXCEL,POWERPNT -ErrorAction Ignore){throw 'Close Office first'}
$dir=New-Item -Type Directory -Path "$PSScriptRoot\checks-$([guid]::NewGuid())"
$compiler="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
Push-Location $dir
try{
 Copy-Item "$Iguana\demo.tex","$Iguana\Circuito.png" .
 $src=Get-Content "$Iguana\TestWord.cs" -Raw -Encoding UTF8
 $src.Replace('"bin\\Editor.exe"','@"'+$root+'\Iguana\Editor.exe"')|Set-Content TestWord.cs -Encoding UTF8
 & $compiler /nologo /codepage:65001 /out:WordTest.exe "$Iguana\Iguana.cs" TestWord.cs
 if($LASTEXITCODE){throw 'Compile Word test'}
 & .\WordTest.exe
 if($LASTEXITCODE){throw 'Word test'}
 New-Item -ItemType Directory app|Out-Null
 Copy-Item "$root\Figures\examples" app -Recurse
 Copy-Item "$root\Figures\render.py","$root\Figures\figure_tools.py" app
 (Get-Content "$PSScriptRoot\Studio.local.cs" -Raw -Encoding UTF8).Replace('Path.GetFullPath(Path.Combine(AppDir,"..","Python","python.exe"))','@"'+$root+'\Python\python.exe"')|Set-Content TestStudio.cs -Encoding UTF8
 Copy-Item "$root\Figures\ICSharpCode.AvalonEdit.dll" app
$wpf="$env:windir\Microsoft.NET\Framework64\v4.0.30319\WPF"
$editorRefs=@("/r:System.Web.Extensions.dll","/r:System.IO.Compression.dll","/r:System.IO.Compression.FileSystem.dll","/r:System.Xaml.dll","/r:$wpf\WindowsBase.dll","/r:$wpf\PresentationCore.dll","/r:$wpf\PresentationFramework.dll","/r:$wpf\WindowsFormsIntegration.dll","/r:app\ICSharpCode.AvalonEdit.dll")
 & $compiler @editorRefs /nologo /codepage:65001 /main:EditorTest /out:app\CheckStudio.exe TestStudio.cs "$Figures\Gallery.cs" "$Figures\Workspace.cs" "$Figures\Library.cs" "$Figures\Office.cs" "$Figures\References.cs" "$Figures\ReferenceUI.cs" "$Figures\Sequences.cs" "$Figures\Features.cs" "$Figures\CheckStudio.cs"
 if($LASTEXITCODE){throw 'Compile editor test'}
 & $compiler /nologo /codepage:65001 /out:TestFigures.exe "$Figures\Office.cs" "$Figures\CheckOffice.cs"
 if($LASTEXITCODE){throw 'Compile Python test'}
 foreach($name in 'Word','Excel','PowerPoint'){
  & .\TestFigures.exe $name
  if($LASTEXITCODE){throw "$name test"}
 }
}finally{Pop-Location}

