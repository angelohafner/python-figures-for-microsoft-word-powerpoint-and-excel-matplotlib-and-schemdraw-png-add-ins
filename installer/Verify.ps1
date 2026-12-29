param([string]$Root,[string]$Prefix)
$ErrorActionPreference='Stop'
$Root=(Resolve-Path $Root).Path
$keys=Get-ChildItem ("HKCU:\Software\"+$Prefix+"Microsoft\Office\*\Addins\*")|Where-Object PSChildName -in 'IguanaWord.Connect','PythonFigures.Connect'
if($keys.Count -ne 4){throw 'Registration count'}
foreach($k in $keys){
 if((Get-ItemProperty $k.PSPath).LoadBehavior -ne 3){throw 'Not configured to load'}
 $cls=(Get-Item ("HKCU:\Software\"+$Prefix+"Classes\"+$k.PSChildName+"\CLSID")).GetValue('')
 $path=([uri](Get-ItemProperty ("HKCU:\Software\"+$Prefix+"Classes\CLSID\"+$cls+"\InprocServer32")).CodeBase).LocalPath
 if(!$path.StartsWith($Root) -or !(Test-Path $path)){throw "Wrong assembly $path"}
 "$($k.PSChildName) -> $path"
}
foreach($file in Get-ChildItem "$Root\Examples\*.py"){
 $work=New-Item -Type Directory -Path ("verify-"+[guid]::NewGuid())
 Copy-Item $file.FullName "$work\source.py"
 Push-Location $work
 try{ & "$Root\Python\python.exe" -I -B -X utf8 "$Root\Figures\render.py" 300 no
 if($LASTEXITCODE){throw 'Python failed'}
 "$($file.Name) $((Get-Item result.png).Length) bytes"
 }finally{Pop-Location}
}
foreach($op in 'Quick','Circuit'){
 $work=New-Item -Type Directory -Path ("verify-"+[guid]::NewGuid())
 if($op -eq 'Quick'){New-Item "$work\quick" -Type File|Out-Null;$source=Get-Content "$Root\Examples\RC-equation.tex" -Raw}else{$source=Get-Content ..\github-readme\Circuito.tex -Raw}
 ("14"+[char]10+$source)|Set-Content "$work\input" -Encoding UTF8
 $p=Start-Process "$Root\Iguana\Editor.exe" -ArgumentList ('"'+$work.FullName+'" --test') -WindowStyle Hidden -PassThru -Wait
 if($p.ExitCode){Get-Content "$work\error" -ErrorAction Ignore;throw 'LaTeX render failed'}
 "$op $((Get-Item "$work\formula.png").Length) bytes"
}
