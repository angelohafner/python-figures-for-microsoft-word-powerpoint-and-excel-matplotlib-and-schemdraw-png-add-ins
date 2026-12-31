param(
 [string]$Iguana="$PSScriptRoot\..\github-readme",
 [string]$Figures="$PSScriptRoot\..\PythonFigures\GitHub",
 [string]$ISCC="$PSScriptRoot\compiler\tools\ISCC.exe",
 [switch]$Sandbox
)
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$src=Join-Path $PSScriptRoot 'payload'
New-Item -ItemType Directory -Force "$src\Iguana","$src\Figures\examples","$src\Examples" | Out-Null
Copy-Item "$Iguana\IguanaLaTeX.dotm" "$src\Iguana\IguanaLaTeX.dotm" -Force
foreach($n in 'Editor.exe','Iguana.dll','LICENSE.txt','WpfMath.dll','WpfMath.Shared.dll'){Copy-Item "$Iguana\bin\$n" "$src\Iguana" -Force}
foreach($n in 'ICSharpCode.AvalonEdit.dll','AvalonEdit-LICENSE.txt','Help.html','PythonFigures.dll','render.py','figure_tools.py'){Copy-Item "$Figures\app\$n" "$src\Figures\$n" -Force}
Get-ChildItem "$Figures\app\examples" -File | Where-Object Extension -in '.py','.png' | Copy-Item -Destination "$src\Figures\examples" -Force
foreach($n in 'RC-example.docx','RC-equation.tex','RC-baseline.py','RC-circuit.py','compare_rc.py'){Copy-Item "$Iguana\examples\rc-circuit\$n" "$src\Examples" -Force}
$code=Get-Content "$Figures\Studio.cs" -Encoding UTF8 -Raw
$code=$code -replace 'Path.Combine\(Environment.GetFolderPath\(Environment.SpecialFolder.LocalApplicationData\),\s*"PythonFigures","python313","python.exe"\)','Path.GetFullPath(Path.Combine(AppDir,"..","Python","python.exe"))'
if($code -notmatch 'Path.Combine\(AppDir,"\.\.","Python","python.exe"\)'){throw "Unexpected Studio.cs"}
$code=$code.Replace('-I -X utf8', '-I -B -X utf8')
Set-Content Studio.local.cs $code -Encoding UTF8
$wpf="$env:windir\Microsoft.NET\Framework64\v4.0.30319\WPF"
$editorRefs=@("/r:System.Web.Extensions.dll","/r:System.IO.Compression.dll","/r:System.IO.Compression.FileSystem.dll","/r:System.Xaml.dll","/r:$wpf\WindowsBase.dll","/r:$wpf\PresentationCore.dll","/r:$wpf\PresentationFramework.dll","/r:$wpf\WindowsFormsIntegration.dll","/r:payload\Figures\ICSharpCode.AvalonEdit.dll")
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" @editorRefs /nologo /codepage:65001 /target:winexe /out:payload\Figures\FigureStudio.exe Studio.local.cs "$Figures\Gallery.cs" "$Figures\Workspace.cs" "$Figures\Library.cs" "$Figures\Office.cs" "$Figures\References.cs" "$Figures\ReferenceUI.cs" "$Figures\Sequences.cs" "$Figures\Features.cs"
if($LASTEXITCODE){throw "Compilation failed"}
@('python313.zip','.','packages','import site')|Set-Content python313._pth -Encoding ascii
$files=foreach($row in Get-Content packages.lock){
 $n,$url,$hash,$size=$row.Split('|')
 if($hash -notmatch '^[0-9a-f]{64}$' -or $url -notmatch '^https://(github.com|www.python.org|files.pythonhosted.org)/'){throw 'Invalid dependency'}
 $dir=switch($n){'Python'{'Python'} 'Tectonic'{'TeX'} 'Poppler'{'PDF'} default{'Python\packages'}}
 'Source: "'+$url+'"; DestName: "'+$n+'.zip"; DestDir: "{app}\'+$dir+'"; ExternalSize: '+$size+'; Hash: "'+$hash+'"; Flags: external download extractarchive ignoreversion recursesubdirs createallsubdirs'
}
$files | Set-Content dependencies.iss -Encoding ascii
$reg=foreach($item in @(
 @('IguanaWord.Connect','94809F6F-6782-4732-B7AF-5AE889C48706','Iguana LaTeX','Connect','Iguana','Iguana\Iguana.dll','Word'),
 @('PythonFigures.Connect','554764AF-2CE0-4353-88B8-B20386EB5313','Python Figures','FigureConnect','PythonFigures','Figures\PythonFigures.dll','Word,PowerPoint,Excel'))){
 $id,$guid,$title,$class,$assembly,$relative,$hosts=$item
 $cls='{{'+$guid+'}'
 $prefix='Root: HKCU; Subkey: "{#RootPath}Software\Classes\'
 $key=$prefix+$id
 $ck=$prefix+'CLSID\'+$cls
 $key+'"; ValueType: string; ValueData: "'+$title+'"; Flags: uninsdeletekey'
 $key+'\CLSID"; ValueType: string; ValueData: "'+$cls+'"'
 $ck+'"; ValueType: string; ValueData: "'+$title+'"; Flags: uninsdeletekey'
 $ck+'\ProgID"; ValueType: string; ValueData: "'+$id+'"'
 $server=$ck+'\InprocServer32"; ValueType: string; '
 $server+'ValueData: "mscoree.dll"'
 $server+'ValueName: "ThreadingModel"; ValueData: "Both"'
 $server+'ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"'
 $server+'ValueName: "Class"; ValueData: "'+$class+'"'
 $server+'ValueName: "Assembly"; ValueData: "'+$assembly+', Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"'
 $server+'ValueName: "CodeBase"; ValueData: "{code:FileUri|'+$relative+'}"'
 foreach($hostName in $hosts.Split(',')){
  $ak='Root: HKCU; Subkey: "{#RootPath}Software\Microsoft\Office\'+$hostName+'\Addins\'+$id+'"; '
  $ak+'ValueType: string; ValueName: "FriendlyName"; ValueData: "'+$title+'"; Flags: uninsdeletekey'
  $ak+'ValueType: string; ValueName: "Description"; ValueData: "'+$title+' for Microsoft '+$hostName+'"'
  $ak+'ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"'
 }
}
$reg | Set-Content registration.iss -Encoding ascii
$argsCompiler=@('/Qp')
if($Sandbox){$argsCompiler+='/DSandbox'}
& $ISCC @argsCompiler Suite.iss
if($LASTEXITCODE){throw "Setup compilation failed"}

