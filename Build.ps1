$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$csc="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$wpf="$env:windir\Microsoft.NET\Framework64\v4.0.30319\WPF"
$editorRefs=@("/r:System.Web.Extensions.dll","/r:System.IO.Compression.dll","/r:System.IO.Compression.FileSystem.dll","/r:System.Xaml.dll","/r:$wpf\WindowsBase.dll","/r:$wpf\PresentationCore.dll","/r:$wpf\PresentationFramework.dll","/r:$wpf\WindowsFormsIntegration.dll","/r:app\ICSharpCode.AvalonEdit.dll")
& $csc @editorRefs /nologo /codepage:65001 /target:winexe /out:app\FigureStudio.exe Studio.cs Gallery.cs Workspace.cs Library.cs Office.cs References.cs ReferenceUI.cs Sequences.cs Features.cs
if($LASTEXITCODE){throw 'Editor compilation failed'}
& $csc /nologo /codepage:65001 /target:library /out:app\PythonFigures.dll Office.cs
if($LASTEXITCODE){throw 'Office add-in compilation failed'}
& $csc /nologo /codepage:65001 /out:CheckOffice.exe Office.cs CheckOffice.cs
if($LASTEXITCODE){throw 'Test compilation failed'}
& $csc @editorRefs /nologo /codepage:65001 /main:EditorTest /out:app\CheckStudio.exe Studio.cs Gallery.cs Workspace.cs Library.cs Office.cs References.cs ReferenceUI.cs Sequences.cs Features.cs CheckStudio.cs
if($LASTEXITCODE){throw 'Preview test compilation failed'}
& $csc @editorRefs /nologo /codepage:65001 /main:ReferenceSmoke /out:app\CheckReferences.exe Studio.cs Gallery.cs Workspace.cs Library.cs Office.cs References.cs ReferenceUI.cs Sequences.cs Features.cs CheckReferences.cs
if($LASTEXITCODE){throw 'Reference test compilation failed'}
& $csc @editorRefs /nologo /codepage:65001 /main:SequenceChecks /out:app\CheckSequences.exe Studio.cs Gallery.cs Workspace.cs Library.cs Office.cs References.cs ReferenceUI.cs Sequences.cs Features.cs CheckSequences.cs
if($LASTEXITCODE){throw 'Sequence test compilation failed'}
