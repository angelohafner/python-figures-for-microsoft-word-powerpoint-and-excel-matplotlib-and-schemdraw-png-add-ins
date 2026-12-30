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
        return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
          <ribbon><tabs><tab id='pfMain' label='Python Figures'>
          <group id='pfCreate' label='New figure'>
          <button id='pfGallery' label='Gallery' imageMso='PictureInsertFromFile' size='large' onAction='BrowseGallery' supertip='Choose from 30 examples. Scripts run only after you request a preview.'/>
          <button id='pfData' label='From Data' imageMso='TableInsertGallery' size='large' onAction='FromData' supertip='Plot a CSV, workbook or selected range in Excel. Imported values are embedded in the code.'/>
          <button id='pfLibrary' label='My Figures' imageMso='FileOpen' size='large' onAction='Library' supertip='Browse your local library and favorites.'/>
          <button id='pfPlot' label='Matplotlib' imageMso='ChartInsert' size='large' onAction='Plot' supertip='Paste Python code or open a .py file. Preview the result, then insert an SVG or PNG.'/>
          <button id='pfCircuit' label='Schemdraw' imageMso='ShapesInsertGallery' size='large' onAction='Circuit' supertip='Start with a circuit example.'/>
          </group><group id='pfUpdate' label='Selected picture'>
          <button id='pfReplace' label='Edit Figure' imageMso='PictureInsertFromFile' size='large' onAction='ReplaceFigure' supertip='Edit embedded Python or supply a script for an older picture. The original width is preserved.'/>
          <button id='pfCopyCode' label='Copy Python Code' imageMso='Copy' size='large' onAction='CopyCode' supertip='Copy the selected figure script without running Python.'/>
          </group><group id='pfLearn' label='Guide'>
          <button id='pfDefaults' label='Defaults' imageMso='FileProperties' size='large' onAction='Defaults' supertip='Set the style, DPI, transparency, format and editor zoom for new figures.'/>
          <button id='pfHelp' label='Help' imageMso='Help' size='large' onAction='FigureHelp' supertip='Open the offline guide in English or Portuguese. Press F1 in the editor.'/>
          </group></tab></tabs></ribbon></customUI>";
    }
    public void FigureHelp(object c){
        try{
            string path=Path.Combine(Path.GetDirectoryName(typeof(FigureConnect).Assembly.Location),"Help.html");
            if(!File.Exists(path))throw new FileNotFoundException("Help.html is missing. Reinstall Python Figures.");
            Process.Start(new ProcessStartInfo(path){UseShellExecute=true});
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
                    pic.AlternativeText="Python figure";
                    Embed(pic,ppt,source);
                    if(replace)old.Delete();
                    pic.Range.Select();
                }finally{app.UndoRecord.EndCustomRecord();}
            }else{
                if(replace){left=(float)old.Left;top=(float)old.Top;}
                else if(ppt){left=(maxW-width)/2;top=(maxH-width*aspect)/2;}
                dynamic pic=target.Shapes.AddPicture(file,0,-1,left,top,width,width*aspect);
                pic.LockAspectRatio=-1;
                pic.AlternativeText="Python figure";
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
