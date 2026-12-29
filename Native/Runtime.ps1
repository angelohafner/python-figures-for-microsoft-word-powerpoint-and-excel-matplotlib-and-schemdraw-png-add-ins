$ErrorActionPreference='Stop'
$homeDir=Join-Path $env:LOCALAPPDATA 'PythonFigures'
$runtime=Join-Path $homeDir 'python313'
$python=Join-Path $runtime 'python.exe'
function Get-FigureDependency($url,$target,$digest){
    & curl.exe --fail --silent --show-error --location --retry 2 $url -o $target
    if($LASTEXITCODE -or (Get-FileHash $target).Hash -ne $digest){throw "Download verification failed for $url"}
}
if(!(Test-Path "$runtime\ready.txt")){
    $work=New-Item -ItemType Directory -Path (Join-Path $env:TEMP ("Figures-"+[guid]::NewGuid()))
    Get-FigureDependency 'https://www.python.org/ftp/python/3.13.12/python-3.13.12-embed-amd64.zip' "$work\python.zip" '76F238F606250C87C6BEAC75DCCD35EE99070A13490555936ABB6CB64ECCE3D0'
    Get-FigureDependency 'https://files.pythonhosted.org/packages/44/3c/d717024885424591d5376220b5e836c2d5293ce2011523c9de23ff7bf068/pip-25.3-py3-none-any.whl' "$work\pip.zip" '9655943313a94722b7774661c21049070f6bbb0a1516bf02f7c8d5d9201514cd'
    Expand-Archive "$work\python.zip" $runtime -Force
    Expand-Archive "$work\pip.zip" "$runtime\packages" -Force
    @('python313.zip','.','packages','import site') | Set-Content "$runtime\python313._pth" -Encoding ascii
    & $python -m pip --isolated install --disable-pip-version-check --only-binary=:all: --target "$runtime\packages" --upgrade --no-compile 'matplotlib==3.10.8' 'schemdraw==0.22' 'numpy==2.3.5' 'pillow==12.2.0'
    if($LASTEXITCODE){throw 'Python dependency installation failed.'}
    & $python -c "import matplotlib, schemdraw, numpy, PIL; print(matplotlib.__version__,schemdraw.__version__)"
    if($LASTEXITCODE){throw 'Python dependency check failed.'}
    Set-Content "$runtime\ready.txt" 'Python Figures 1.0'
    if($work.FullName -eq (Join-Path $env:TEMP $work.Name) -and $work.Name -like 'Figures-*'){Remove-Item -LiteralPath $work.FullName -Recurse -Force}
}
