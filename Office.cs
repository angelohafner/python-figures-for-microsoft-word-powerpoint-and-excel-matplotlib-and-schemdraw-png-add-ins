using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly:ComVisible(true)]
[Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2 {
    [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app,int mode,[MarshalAs(UnmanagedType.IDispatch)] object addin,[MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    [DispId(2)] void OnDisconnection(int mode,ref Array custom);
    [DispId(3)] void OnAddInsUpdate(ref Array custom);
    [DispId(4)] void OnStartupComplete(ref Array custom);
    [DispId(5)] void OnBeginShutdown(ref Array custom);
}
[Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonExtensibility {
    [DispId(1)] string GetCustomUI(string id);
}
[Guid("CC60EAB3-03D0-4A4C-9D01-CE0FB1BA1C07"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IFigureCommands {
    [DispId(216)] void PFDiagnostics(object control);
    [DispId(217)] void PFSeqTable(object control);
    [DispId(218)] void PFSeqFigure(object control);
    [DispId(219)] void PFSeqChart(object control);
    [DispId(220)] void PFSeqExhibit(object control);
    [DispId(211)] void PFCite(object control);
    [DispId(213)] void PFUpdate(object control);
    [DispId(215)] void PFManage(object control);
    [DispId(201)] void Plot(object control);
    [DispId(202)] void Circuit(object control);
    [DispId(208)] void FromData(object control);
    [DispId(209)] void Library(object control);
    [DispId(206)] void BrowseGallery(object control);
    [DispId(207)] void Defaults(object control);
    [DispId(205)] void FigureHelp(object control);
    [DispId(204)] void CopyCode(object control);
    [DispId(203)] void ReplaceFigure(object control);
}
[Guid("554764AF-2CE0-4353-88B8-B20386EB5313"),ProgId("PythonFigures.Connect"),
 ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IFigureCommands))]
public class FigureConnect : IFigureCommands, IDTExtensibility2, IRibbonExtensibility {
    dynamic app;
    bool busy;
    public void OnConnection(object host,int mode,object addin,ref Array custom){app=host;}
    public void OnDisconnection(int mode,ref Array custom){app=null;}
    public void OnAddInsUpdate(ref Array custom){}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){}
    public string GetCustomUI(string id){
        string ribbon=@"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
          <ribbon><tabs><tab id='pfMain' label='Python Figures'>
          <group id='pfCreate' label='New figure'>
          <button id='pfGallery' label='Gallery' imageMso='PictureInsertFromFile' size='large' onAction='BrowseGallery' supertip='Choose from 30 examples. Scripts run only after you request a preview.'/>
          <button id='pfData' label='From Data' imageMso='TableInsertGallery' size='large' onAction='FromData' supertip='Plot a CSV, workbook or selected range in Excel. Imported values are embedded in the code.'/>
          <button id='pfLibrary' label='My Figures' imageMso='FileOpen' size='large' onAction='Library' supertip='Browse your local library and favorites.'/>
          <button id='pfPlot' label='Matplotlib' imageMso='ChartInsert' size='large' onAction='Plot' supertip='Paste Python code or open a .py file. Preview the result, then insert an SVG or PNG.'/>
          <button id='pfCircuit' label='Schemdraw' imageMso='ShapesInsertGallery' size='large' onAction='Circuit' supertip='Start with a circuit example.'/>
          </group><group id='pfSelected' label='Selected picture'>
          <button id='pfReplace' label='Edit Figure' imageMso='PictureInsertFromFile' size='large' onAction='ReplaceFigure' supertip='Edit embedded Python or supply a script for an older picture. The original width is preserved.'/>
          <button id='pfCopyCode' label='Copy Python Code' imageMso='Copy' size='large' onAction='CopyCode' supertip='Copy the selected figure script without running Python.'/>
          <button id='pfManage' label='Manage Figures' imageMso='FileOpen' onAction='PFManage'/>
          </group><group id='pfSequences' label='Sequences'>
          <button id='pfSeqTable' label='Table' imageMso='TableInsertGallery' onAction='PFSeqTable'/>
          <button id='pfSeqFigure' label='Figure' imageMso='PictureInsertFromFile' onAction='PFSeqFigure'/>
          <button id='pfSeqChart' label='Chart' imageMso='ChartInsert' onAction='PFSeqChart'/>
          <button id='pfSeqExhibit' label='Exhibit' imageMso='Numbering' onAction='PFSeqExhibit'/>
          <button id='pfCite' label='Cross-reference' imageMso='HyperlinkInsert' onAction='PFCite'/>
          <button id='pfUpdate' label='Update References' imageMso='RefreshAll' onAction='PFUpdate'/>
          </group><group id='pfLearn' label='Guide'>
          <button id='pfDefaults' label='Defaults' imageMso='FileProperties' size='large' onAction='Defaults' supertip='Set the style, DPI, transparency, format and editor zoom for new figures.'/>
          <button id='pfDiagnostics' label='Diagnostics' imageMso='FileProperties' onAction='PFDiagnostics'/>
          <button id='pfHelp' label='Help' imageMso='Help' size='large' onAction='FigureHelp' supertip='Open the offline guide in English or Portuguese. Press F1 in the editor.'/>
          </group></tab></tabs></ribbon></customUI>";
        if(PFText.Pt)foreach(var row in PFText.Words)ribbon=ribbon.Replace("label='"+row.Key+"'","label='"+row.Value+"'");
        return ribbon;
    }
    public void FigureHelp(object c){
        try{
            string path=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"Help.html");
            if(!File.Exists(path))throw new FileNotFoundException("Help.html is missing. Reinstall Python Figures.");
            Process.Start(new ProcessStartInfo(path){UseShellExecute=true});
        }catch(Exception ex){MessageBox.Show(ex.Message,"Python Figures");}
    }
    public void PFDiagnostics(object c){
        try{
            string exe=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"FigureStudio.exe");
            using(Process.Start(new ProcessStartInfo(exe,"--diagnostics"){UseShellExecute=false})){}
        }catch(Exception ex){MessageBox.Show(ex.Message,"Python Figures");}
    }
    public void PFSeqTable(object control){RefCommand("SeqTable");}
    public void PFSeqFigure(object control){RefCommand("SeqFigure");}
    public void PFSeqChart(object control){RefCommand("SeqChart");}
    public void PFSeqExhibit(object control){RefCommand("SeqExhibit");}
    public void PFCite(object control){RefCommand("Cite");}
    public void PFUpdate(object control){RefCommand("Update");}
    public void PFManage(object control){RefCommand("Manage");}
    internal void RefCommand(string action){
        try{
            string name=app.Name;
            string host=name.Contains("Word")?"Word":name.Contains("PowerPoint")?"PowerPoint":"Excel";
            int handle=host=="Word"?(int)app.ActiveWindow.Hwnd:host=="PowerPoint"?0:(int)app.Hwnd;
            if(host=="PowerPoint")action+=" \""+app.ActivePresentation.Name+"\"";
            string exe=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"FigureStudio.exe");
            using(Process.Start(new ProcessStartInfo(exe,"--office "+host+" "+handle+" "+action){UseShellExecute=false})){}
        }catch(Exception ex){MessageBox.Show(ex.Message,"Python Figures");}
    }
    public void FromData(object c){Run("Data");}
    public void Library(object c){Run("Library");}
    public void BrowseGallery(object c){Run("Gallery");}
    public void Defaults(object c){
        try{
            string exe=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"FigureStudio.exe");
            using(Process.Start(new ProcessStartInfo(exe,"--defaults"){UseShellExecute=false})){}
        }catch(Exception ex){MessageBox.Show(ex.Message,"Python Figures");}
    }
    public void Plot(object c){Run("Matplotlib");}
    public void Circuit(object c){Run("Schemdraw");}
    public void CopyCode(object c){Run("Copy");}
    public void ReplaceFigure(object c){Run("Replace");}

    const string Tag="PYTHONFIGURES_V1", Prefix="PythonFigures:v1:";
    // PowerPoint uppercases tag values, so use case-independent hex there.
    static string ReadSource(dynamic pic,bool ppt){
        // Normal Office paste preserves Title across hosts, but drops PowerPoint tags.
        string title=pic.Title;
        if(title!=null && title.StartsWith(Prefix,StringComparison.Ordinal))
            return new System.Text.UTF8Encoding(false,true).GetString(Convert.FromBase64String(title.Substring(Prefix.Length)));
        if(ppt){
            string hex=pic.Tags.Item(Tag);
            if(string.IsNullOrEmpty(hex))return null;
            if(hex.Length%2!=0)throw new InvalidDataException("Incomplete Python figure data.");
            var bytes=new byte[hex.Length/2];
            for(int i=0;i<bytes.Length;i++)bytes[i]=Convert.ToByte(hex.Substring(i*2,2),16);
            return new System.Text.UTF8Encoding(false,true).GetString(bytes);
        }
        return null;
    }
    static void Embed(dynamic pic,bool ppt,string source){
        try{
            byte[] bytes=System.Text.Encoding.UTF8.GetBytes(source);
            if(ppt)pic.Tags.Add(Tag,BitConverter.ToString(bytes).Replace("-",""));
            pic.Title=Prefix+Convert.ToBase64String(bytes);
            if(ReadSource(pic,false)!=source)throw new InvalidDataException("Office did not retain the full script.");
        }catch{pic.Delete();throw;}
    }

    static void SaveSelection(dynamic range,string dir){
        if(range.Areas.Count!=1 || range.Rows.Count>1000 || range.Columns.Count>32)
            throw new InvalidOperationException("Select one range up to 1,000 rows by 32 columns.");
        if(range.Rows.Count<2 || range.Columns.Count<2)return;
        object[,] values=(object[,])range.Value2;
        using(var writer=new StreamWriter(Path.Combine(dir,"selection.tsv"),false,System.Text.Encoding.UTF8)){
            for(int i=1;i<=values.GetLength(0);i++){
                for(int j=1;j<=values.GetLength(1);j++){
                    object v=values[i,j];
                    if(v is ErrorWrapper || v is int)throw new Exception("Resolve Excel errors before importing.");
                    if(j>1)writer.Write('\t');
                    writer.Write("\""+Convert.ToString(v,System.Globalization.CultureInfo.InvariantCulture).Replace("\"","\"\"")+"\"");
                }
                writer.WriteLine();
            }
        }
    }

    internal void Run(string mode,Action<string> test=null){
        if(busy)return;
        busy=true;
        string dir=Path.Combine(Path.GetTempPath(),"PythonFigures-"+Guid.NewGuid().ToString("N"));
        try{
            string name=app.Name;
            bool word=name.Contains("Word"), ppt=name.Contains("PowerPoint"), replace=mode=="Replace" || mode=="Copy";
            dynamic target=null,old=null;
            float left=0,top=0,maxW=1400,maxH=1400;
            const string select="Select one picture to replace.";
            if(word){
                if(app.Documents.Count==0)throw new Exception("Open a Word document first.");
                target=app.Selection.Range.Duplicate;
                if(replace){
                    if(target.InlineShapes.Count!=1)throw new Exception("Select one inline picture.");
                    old=target.InlineShapes[1];
                    if(old.Type!=3 && old.Type!=17)throw new Exception(select);
                    target=old.Range.Duplicate;
                }
                target.Collapse(0);
                dynamic page=target.Sections[1].PageSetup;
                maxW=page.TextColumns[1].Width;
                maxH=page.PageHeight-page.TopMargin-page.BottomMargin;
                if((bool)target.Information[12]){
                    dynamic cell=target.Cells[1];
                    maxW=cell.Width-cell.LeftPadding-cell.RightPadding;
                }
            }else if(ppt){
                if(app.Presentations.Count==0 || app.ActivePresentation.Slides.Count==0)
                    throw new Exception("Open a presentation and select a slide.");
                target=app.ActiveWindow.View.Slide;
                maxW=app.ActivePresentation.PageSetup.SlideWidth;
                maxH=app.ActivePresentation.PageSetup.SlideHeight;
                if(replace){
                    if(app.ActiveWindow.Selection.Type!=2 || app.ActiveWindow.Selection.ShapeRange.Count!=1)
                        throw new Exception(select);
                    old=app.ActiveWindow.Selection.ShapeRange[1];
                }
            }else{
                if(app.Workbooks.Count==0)throw new Exception("Open a workbook first.");
                target=app.ActiveSheet;
                if(replace){
                    try{
                        dynamic shapes=app.Selection.ShapeRange;
                        if(shapes.Count!=1)throw new Exception(select);
                        old=shapes.Item(1);
                    }catch{throw new Exception(select);}
                }else{
                    left=(float)app.ActiveCell.Left;top=(float)app.ActiveCell.Top;
                }
            }
            if(replace && !word && old.Type!=13 && old.Type!=28)throw new Exception(select);
            Directory.CreateDirectory(dir);
            string data=Path.Combine(dir,"figure.txt");
            if(replace){
                string previous=ReadSource(old,ppt);
                if(previous!=null)File.WriteAllText(data,previous);
            }
            if(mode=="Data" && !word && !ppt)SaveSelection(app.Selection,dir);
            if(test!=null)test(dir);
            else{
                string exe=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"FigureStudio.exe");
                using(var p=Process.Start(new ProcessStartInfo(exe,"\""+dir+"\" "+mode){UseShellExecute=false})){
                    p.WaitForExit();
                    if(p.ExitCode==1)return;
                    if(p.ExitCode!=0)throw new Exception("The Python editor closed unexpectedly.");
                }
            }
            if(mode=="Copy")return;
            string source=File.ReadAllText(data);
            string file=Path.Combine(dir,"figure.png");
            float width=replace?(float)old.Width:120f*72f/25.4f;
            float aspect;
            using(var png=Image.FromFile(file))aspect=(float)png.Height/png.Width;
            string svg=Path.Combine(dir,"figure.svg");
            if(File.Exists(svg))file=svg;
            if(!replace)width=Math.Min(width,Math.Min(maxW,maxH/aspect));
            if(word){
                app.UndoRecord.StartCustomRecord("Python Figures");
                try{
                    dynamic pic=target.InlineShapes.AddPicture(file,false,true,target);
                    pic.LockAspectRatio=-1;
                    pic.Width=width;
                    pic.AlternativeText=replace?old.AlternativeText:"Python figure";
                    Embed(pic,ppt,source);
                    if(replace)old.Delete();
                    pic.Range.Select();
                }finally{app.UndoRecord.EndCustomRecord();}
            }else{
                if(replace){left=(float)old.Left;top=(float)old.Top;}
                else if(ppt){left=(maxW-width)/2;top=(maxH-width*aspect)/2;}
                dynamic pic=target.Shapes.AddPicture(file,0,-1,left,top,width,width*aspect);
                pic.LockAspectRatio=-1;
                pic.AlternativeText=replace?old.AlternativeText:"Python figure";
                Embed(pic,ppt,source);
                if(replace)old.Delete();
                pic.Select();
            }
        }catch(Exception ex){
            if(test!=null)throw;
            MessageBox.Show(ex.Message,"Python Figures",MessageBoxButtons.OK,MessageBoxIcon.Information);
        }finally{
            busy=false;
            try{if(Directory.Exists(dir))Directory.Delete(dir,true);}catch(IOException){}catch(UnauthorizedAccessException){}
        }
    }
}

internal static class PFText {
    public static readonly string Flag=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"PythonFigures","portuguese.txt");
    public static bool Pt{get{return File.Exists(Flag);}}
    public static readonly System.Collections.Generic.Dictionary<string,string> Words=new System.Collections.Generic.Dictionary<string,string>{
        {"Gallery","Galeria"},
        {"From Data","Criar com dados"},
        {"My Figures","Minhas figuras"},
        {"Edit Figure","Editar figura"},
        {"Copy Python Code","Copiar código Python"},
        {"Sequences","Sequências"},
        {"Table","Tabela"},
        {"Figure","Figura"},
        {"Chart","Gráfico"},
        {"Exhibit","Quadro"},
        {"Cross-reference","Referência cruzada"},
        {"Update References","Atualizar referências"},
        {"Manage Figures","Gerenciar figuras"},
        {"Defaults","Preferências"},
        {"Help","Ajuda"},
        {"New figure","Nova figura"},
        {"Selected picture","Imagem selecionada"},
        {"Guide","Guia"},
        {"References","Referências"},
        {"Diagnostics","Diagnóstico"},
        {"Appearance","Aparência"},
        {"History","Histórico"},
        {"Open .py","Abrir .py"},
        {"Save .py","Salvar .py"},
        {"Find","Localizar"},
        {"Copy Code","Copiar"},
        {"Data","Dados"},
        {"Parameters","Parâmetros"},
        {"Save to Library","Salvar modelo"},
        {"Style","Estilo"},
        {"Replace","Trocar"},
        {"Format code","Formatar"},
        {"Dark code","Escurecer"},
        {"Light code","Clarear"},
        {"Transparent","Transparente"},
        {"Run && Preview  ·  F5","Executar  ·  F5"},
        {"Stop","Parar"},
        {"Insert as SVG","Inserir como SVG"},
        {"Help · F1","Ajuda · F1"},
        {"Save PDF","Salvar PDF"},
        {"Save SVG","Salvar SVG"},
        {"Save PNG","Salvar PNG"},
        {"Cancel","Cancelar"},
        {"Insert Figure","Inserir figura"},
        {"Update Figure","Atualizar figura"},
        {"Fit","Ajustar"},
        {"Search","Buscar"},
        {"Example gallery","Galeria de exemplos"},
        {"Defaults for new figures","Preferências para novas figuras"},
        {"Figure style","Estilo da figura"},
        {"Resolution (DPI)","Resolução (DPI)"},
        {"Editor text size (px)","Fonte do editor (px)"},
        {"Transparent background","Fundo transparente"},
        {"Prefer SVG when available","Preferir SVG quando disponível"},
        {"Reset","Redefinir"},
        {"Save defaults","Salvar"},
        {"Label ID","Identificador"},
        {"Prefix","Prefixo"},
        {"Separator","Separador"},
        {"Position","Posição"},
        {"Alignment","Alinhamento"},
        {"Numbering","Numeração"},
        {"Include in list of figures","Incluir na lista de figuras"},
        {"Keep caption and picture together","Manter legenda e figura juntas"},
        {"Insert as hyperlink","Inserir como hiperlink"},
        {"Duplicate","Duplicar"},
        {"Export .py","Exportar .py"},
        {"Insert reference","Inserir referência"},
        {"Go to figure","Localizar figura"},
        {"Import CSV / Excel","Importar CSV / Excel"},
        {"Paste table","Colar tabela"},
        {"Remove row","Remover linha"},
        {"Apply DATA","Aplicar DATA"},
        {"Plot columns","Gerar gráfico"},
        {"Apply changes","Aplicar"},
        {"Apply + preview","Aplicar e executar"},
        {"Load style","Carregar estilo"},
        {"Save as style","Salvar estilo"},
        {"Apply","Aplicar"},
        {"Run tests","Testar"},
        {"Copy report","Copiar relatório"},
        {"Open folder","Abrir pasta"},
        {"Restore to editor","Restaurar"},
        {"Save copy .py","Salvar cópia .py"},
        {"Clear local history","Limpar histórico"},
        {"History & recovery","Histórico e recuperação"},
        {"Open","Abrir"},
        {"Delete","Excluir"},
        {"Favorite ★","Favorito ★"},
        {"Import ZIP","Importar ZIP"},
        {"Export ZIP","Exportar ZIP"},
        {"Find next","Próximo"},
        {"Replace all","Trocar tudo"},
        {"Find and replace","Localizar e substituir"}
    };
    public static string Get(string s){string label;return Pt && Words.TryGetValue(s,out label)?label:s;}
    public static void Translate(Control c){
        if(!Pt)return;
        if(c is Button || c is Label || c is CheckBox)c.Text=Get(c.Text);
        if(c is Form){
            int i=c.Text.LastIndexOf("/ ",StringComparison.Ordinal);
            if(i>=0)c.Text=c.Text.Substring(0,i+2)+Get(c.Text.Substring(i+2));
        }
        foreach(Control item in c.Controls)Translate(item);
    }
}
