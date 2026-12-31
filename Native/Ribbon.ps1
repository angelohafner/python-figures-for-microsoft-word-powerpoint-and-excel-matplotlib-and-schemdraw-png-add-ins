$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
Add-Type -AssemblyName System.IO.Compression.FileSystem
$xml=@'
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">
  <ribbon><tabs><tab id="pfNativeTab" label="Python Figures" getVisible="PFNativeVisible">
    <group id="pfNativeNew" label="New figure">
      <button id="pfNativeGallery" tag="Gallery|Galeria" getLabel="PFCommandLabel" imageMso="PictureInsertFromFile" size="large" onAction="PFNativeClick" supertip="Choose from 30 examples before running Python."/>
      <button id="pfNativeData" tag="From Data|Criar com dados" getLabel="PFCommandLabel" imageMso="TableInsertGallery" size="large" onAction="PFNativeClick" supertip="Plot a CSV, workbook or selected Excel range. Values are embedded in the code."/>
      <button id="pfNativeLibrary" tag="My Figures|Minhas figuras" getLabel="PFCommandLabel" imageMso="FileOpen" size="large" onAction="PFNativeClick" supertip="Browse your local library and favorites."/>
      <button id="pfNativePlot" tag="Matplotlib|Matplotlib" getLabel="PFCommandLabel" imageMso="ChartInsert" size="large" onAction="PFNativeClick" supertip="Open the Python editor with a plot example."/>
      <button id="pfNativeCircuit" tag="Schemdraw|Schemdraw" getLabel="PFCommandLabel" imageMso="ShapesInsertGallery" size="large" onAction="PFNativeClick" supertip="Draw a circuit with Python and insert the figure."/>
    </group>
    <group id="pfNativeSelected" label="Selected picture">
      <button id="pfNativeReplace" tag="Edit Figure|Editar figura" getLabel="PFCommandLabel" imageMso="PictureInsertFromFile" size="large" onAction="PFNativeClick" supertip="Edit the embedded Python code or supply a script for an older picture."/>
      <button id="pfNativeCopy" tag="Copy Python Code|Copiar código Python" getLabel="PFCommandLabel" imageMso="Copy" size="large" onAction="PFNativeClick" supertip="Copy the script without running Python."/>
          <button id="pfNativeManage" tag="Manage Figures|Gerenciar figuras" getLabel="PFCommandLabel" imageMso="FileOpen" onAction="PFNativeClick"/>
          </group><group id="pfNativeSequences" tag="Sequences|Sequências" getLabel="PFCommandLabel">
          <button id="pfNativeSeqTable" tag="Table|Tabela" getLabel="PFCommandLabel" imageMso="TableInsertGallery" onAction="PFNativeClick"/>
          <button id="pfNativeSeqFigure" tag="Figure|Figura" getLabel="PFCommandLabel" imageMso="PictureInsertFromFile" onAction="PFNativeClick"/>
          <button id="pfNativeSeqChart" tag="Chart|Gráfico" getLabel="PFCommandLabel" imageMso="ChartInsert" onAction="PFNativeClick"/>
          <button id="pfNativeSeqExhibit" tag="Exhibit|Quadro" getLabel="PFCommandLabel" imageMso="Numbering" onAction="PFNativeClick"/>
          <button id="pfNativeCite" tag="Cross-reference|Referência cruzada" getLabel="PFCommandLabel" imageMso="HyperlinkInsert" onAction="PFNativeClick"/>
          <button id="pfNativeUpdate" tag="Update References|Atualizar referências" getLabel="PFCommandLabel" imageMso="RefreshAll" onAction="PFNativeClick"/>
    </group>
    <group id="pfNativeLearn" label="Guide">
      <button id="pfNativeDefaults" tag="Defaults|Preferências" getLabel="PFCommandLabel" imageMso="FileProperties" size="large" onAction="PFNativeClick" supertip="Set preferences for new figures across Office."/>
      <button id="pfNativeDiagnostics" tag="Diagnostics|Diagnóstico" getLabel="PFCommandLabel" imageMso="FileProperties" onAction="PFNativeClick"/>
      <button id="pfNativeHelp" tag="Help|Ajuda" getLabel="PFCommandLabel" imageMso="Help" size="large" onAction="PFNativeClick" supertip="Open the offline guide in English or Portuguese. Press F1 in the editor."/>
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

