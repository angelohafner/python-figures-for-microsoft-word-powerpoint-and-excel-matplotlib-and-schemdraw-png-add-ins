$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
Add-Type -AssemblyName System.IO.Compression.FileSystem
$xml=@'
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">
  <ribbon><tabs><tab id="pfNativeTab" label="Python Figures" getVisible="PFNativeVisible">
    <group id="pfNativeNew" label="New figure">
      <button id="pfNativeGallery" label="Gallery" imageMso="PictureInsertFromFile" size="large" onAction="PFNativeClick" supertip="Choose from 30 examples before running Python."/>
      <button id="pfNativeData" label="From Data" imageMso="TableInsertGallery" size="large" onAction="PFNativeClick" supertip="Plot a CSV, workbook or selected Excel range. Values are embedded in the code."/>
      <button id="pfNativeLibrary" label="My Figures" imageMso="FileOpen" size="large" onAction="PFNativeClick" supertip="Browse your local library and favorites."/>
      <button id="pfNativePlot" label="Matplotlib" imageMso="ChartInsert" size="large" onAction="PFNativeClick" supertip="Open the Python editor with a plot example."/>
      <button id="pfNativeCircuit" label="Schemdraw" imageMso="ShapesInsertGallery" size="large" onAction="PFNativeClick" supertip="Draw a circuit with Python and insert the figure."/>
    </group>
    <group id="pfNativeUpdate" label="Selected picture">
      <button id="pfNativeReplace" label="Edit Figure" imageMso="PictureInsertFromFile" size="large" onAction="PFNativeClick" supertip="Edit the embedded Python code or supply a script for an older picture."/>
      <button id="pfNativeCopy" label="Copy Python Code" imageMso="Copy" size="large" onAction="PFNativeClick" supertip="Copy the script without running Python."/>
    </group>
    <group id="pfNativeLearn" label="Guide">
      <button id="pfNativeDefaults" label="Defaults" imageMso="FileProperties" size="large" onAction="PFNativeClick" supertip="Set preferences for new figures across Office."/>
      <button id="pfNativeHelp" label="Help" imageMso="Help" size="large" onAction="PFNativeClick" supertip="Open the offline guide in English or Portuguese. Press F1 in the editor."/>
    </group>
  </tab></tabs></ribbon>
</customUI>
'@
function Write-RibbonPart($name,$text){
    $e=$z.GetEntry($name)
    if($e){$e.Delete()}
    $writer=[IO.StreamWriter]::new($z.CreateEntry($name).Open(),[Text.UTF8Encoding]::new($false))
    $writer.Write($text)
    $writer.Dispose()
}
foreach($base in 'PFWord.dotm','PFSlides.pptm','PFExcel.xlam'){
    $out='PythonFigures'+[IO.Path]::GetExtension($base)
    Copy-Item $base $out -Force
    $z=[IO.Compression.ZipFile]::Open("$pwd\$out",'Update')
    try{
        $s=[IO.StreamReader]::new($z.GetEntry('_rels/.rels').Open())
        $rels=$s.ReadToEnd()
        $s.Dispose()
        Write-RibbonPart '_rels/.rels' $rels.Replace('</Relationships>','<Relationship Id="rPythonFigures" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>')
        Write-RibbonPart 'customUI/customUI.xml' $xml
        if($z.GetEntry('docProps/core.xml')){
            $s=[IO.StreamReader]::new($z.GetEntry('docProps/core.xml').Open())
            $core=$s.ReadToEnd()
            $s.Dispose()
            Write-RibbonPart 'docProps/core.xml' ($core -replace '<dc:creator>.*?</dc:creator>','<dc:creator>Python Figures</dc:creator>' -replace '<cp:lastModifiedBy>.*?</cp:lastModifiedBy>','<cp:lastModifiedBy/>')
        }
    }finally{$z.Dispose()}
}

