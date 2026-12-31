using System;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Diagnostics;
using System.ComponentModel;

internal enum PFScale { Keep, Linear, Log }
internal enum PFPosition { Keep, Left, Center, Right }
internal enum PFGrid { Keep, Off, Major, Minor, Both }
internal enum PFLegend { Keep, Hide, Best, UpperLeft, UpperRight, LowerLeft, LowerRight }
internal enum PFLines { Keep, Solid, Dash, Dot, DashDot }
internal enum PFPalette { Keep, Science, Accessible, Mono }
internal enum PFMarkers { Keep, None, Circle, Square, Triangle, Cross }
internal enum PFRatio { Keep, Square, Standard, Wide }
internal enum PFWeight { Keep, Normal, Bold }
internal enum PFNotation { Keep, Decimal, Scientific }
internal enum PFBorder { Keep, Show, Hide }
internal class Appearance {
    [Category("1. Text")]public string Font{get;set;}
    [Category("1. Text")]public string FontSize{get;set;}
    [Category("1. Text")]public PFWeight Weight{get;set;}
    [Category("1. Text")]public string Title{get;set;}
    [Category("1. Text")]public PFPosition TitlePosition{get;set;}
    [Category("2. Curves")]public PFPalette Palette{get;set;}
    [Category("2. Curves")]public string LineColor{get;set;}
    [Category("2. Curves")]public string LineWidth{get;set;}
    [Category("2. Curves")]public PFLines Line{get;set;}
    [Category("2. Curves")]public PFMarkers Marker{get;set;}
    [Category("2. Curves")]public string MarkerSize{get;set;}
    [Category("2. Curves")]public string MarkerFill{get;set;}
    [Category("3. Axes")]public string XLabel{get;set;}
    [Category("3. Axes")]public string YLabel{get;set;}
    [Category("3. Axes")]public PFScale XScale{get;set;}
    [Category("3. Axes")]public PFScale YScale{get;set;}
    [Category("3. Axes")]public string XMin{get;set;}
    [Category("3. Axes")]public string XMax{get;set;}
    [Category("3. Axes")]public string YMin{get;set;}
    [Category("3. Axes")]public string YMax{get;set;}
    [Category("3. Axes")]public string XStep{get;set;}
    [Category("3. Axes")]public string YStep{get;set;}
    [Category("3. Axes")]public PFNotation Notation{get;set;}
    [Category("3. Axes")]public string Decimals{get;set;}
    [Category("4. Grid")]public PFGrid Grid{get;set;}
    [Category("4. Grid")]public string GridColor{get;set;}
    [Category("4. Grid")]public string GridAlpha{get;set;}
    [Category("5. Legend")]public PFLegend Legend{get;set;}
    [Category("5. Legend")]public string LegendSize{get;set;}
    [Category("5. Legend")]public PFBorder LegendBorder{get;set;}
    [Category("5. Legend")]public string Columns{get;set;}
    [Category("6. Canvas")]public string Background{get;set;}
    [Category("6. Canvas"),Description("Square 1:1, Standard 4:3, Wide 16:9")]public PFRatio Ratio{get;set;}
    public string Pack(){
        var map=new Dictionary<string,string>();
        foreach(var p in GetType().GetProperties()){
            string v=Convert.ToString(p.GetValue(this,null)).Trim();
            if(v.Length>250 || v.Any(Char.IsControl))throw new ArgumentException("Use short, single-line values.");
            if(v!=""&&v!="Keep")map.Add(p.Name,v);
        }
        return map.Count==0?null:new JavaScriptSerializer().Serialize(map);
    }
    public static Appearance Parse(string json){
        var a=new Appearance();
        if(String.IsNullOrEmpty(json))return a;
        if(json.Length>24000)throw new InvalidDataException("Appearance is too large.");
        var dict=new JavaScriptSerializer().Deserialize<Dictionary<string,string>>(json);
        foreach(var p in a.GetType().GetProperties()){
            string v;
            if(!dict.TryGetValue(p.Name,out v))continue;
            if(p.PropertyType.IsEnum){
                if(!Enum.IsDefined(p.PropertyType,v))throw new ArgumentException("Unknown appearance setting.");
                p.SetValue(a,Enum.Parse(p.PropertyType,v),null);
            }else p.SetValue(a,v,null);
        }
        return a;
    }
}
internal class AppearanceDialog : ToolWindow {
    public string Result;
    public AppearanceDialog(string json):base("Appearance",570,604){
        Note("2D Matplotlib · Keep or leave blank to use the script. Colors accept names or #RRGGBB. Use a dot for decimals.",18,8,535,52);
        var grid=Place(new PropertyGrid{ToolbarVisible=false,HelpVisible=false,PropertySort=PropertySort.Categorized,
            SelectedObject=Appearance.Parse(json)},18,66,533,420);
        var root=Path.Combine(Path.GetDirectoryName(FigureDefaults.SettingsPath),"Styles");
        Directory.CreateDirectory(root);
        ActionButton("Load style",18,497,126,()=>{
            using(var open=new OpenFileDialog{InitialDirectory=root,Filter="Python Figures style|*.json"})
                if(open.ShowDialog(this)==DialogResult.OK)grid.SelectedObject=Appearance.Parse(File.ReadAllText(open.FileName));
        });
        ActionButton("Save as style",151,497,147,()=>{
            using(var save=new SaveFileDialog{InitialDirectory=root,Filter="Python Figures style|*.json",FileName="Style.json"})
                if(save.ShowDialog(this)==DialogResult.OK)File.WriteAllText(save.FileName,((Appearance)grid.SelectedObject).Pack()??"{}");
        });
        ActionButton("Reset",306,497,91,()=>grid.SelectedObject=new Appearance());
        CancelAt(279,550);
        ActionButton("Apply",375,550,176,()=>{
            Result=((Appearance)grid.SelectedObject).Pack();DialogResult=DialogResult.OK;
        },true);
    }
}
internal class Completion : ICSharpCode.AvalonEdit.CodeCompletion.ICompletionData {
    public System.Windows.Media.ImageSource Image{get{return null;}}
    public string Text{get;private set;}
    public object Content{get{return Text;}}
    public object Description{get;private set;}
    public double Priority{get{return 0;}}
    public Completion(string text,string hint){Text=text;Description=hint;}
    public void Complete(ICSharpCode.AvalonEdit.Editing.TextArea area,ICSharpCode.AvalonEdit.Document.ISegment segment,EventArgs e){
        area.Document.Replace(segment,Text);
    }
}

internal static class RevisionStore {
    internal static string Folder=Path.Combine(Path.GetDirectoryName(FigureDefaults.SettingsPath),"History");
    public static bool Enabled{get{return !File.Exists(Path.Combine(Folder,"off"));}}
    public static void Enable(bool on){
        Directory.CreateDirectory(Folder);
        string file=Path.Combine(Folder,"off");
        if(on)File.Delete(file);else File.WriteAllText(file,"");
    }
    public static string Hash(string s){
        using(var hash=System.Security.Cryptography.SHA256.Create())
            return BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(s))).Replace("-","");
    }
    public static void Save(string name,string text){
        if(!Enabled || text.Length>1000000)return;
        Directory.CreateDirectory(Folder);
        string file=Path.Combine(Folder,name+".pfig");
        string temp=file+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{
            File.WriteAllText(temp,text);
            if(File.Exists(file))File.Replace(temp,file,null);else File.Move(temp,file);
        }finally{if(File.Exists(temp))File.Delete(temp);}
    }
    public static void Commit(string before,string after){
        if(before==null||before==after||!Enabled)return;
        Save(Hash(after),before);
        foreach(var file in new DirectoryInfo(Folder).GetFiles("*.pfig").OrderByDescending(i=>i.LastWriteTimeUtc).Skip(100))
            if(!file.Name.StartsWith("draft-"))file.Delete();
    }
    public static IEnumerable<string> Previous(string text){
        var seen=new HashSet<string>();
        while(text!=null && seen.Count<10){
            string file=Path.Combine(Folder,Hash(text)+".pfig");
            if(!File.Exists(file)||!seen.Add(file))yield break;
            yield return file;
            text=File.ReadAllText(file);
        }
    }
}
internal class HistoryDialog : ToolWindow {
    public string Result;
    readonly ListBox versions=new ListBox{IntegralHeight=false};
    readonly List<string> paths=new List<string>();
    readonly TextBox before=new TextBox(),after=new TextBox();
    public HistoryDialog(string current,string original,string own):base("History & recovery",910,575){
        Directory.CreateDirectory(RevisionStore.Folder);
        var on=Place(new CheckBox{Text="Keep local history and auto-recovery drafts",Checked=RevisionStore.Enabled},20,8,670);
        on.CheckedChanged+=delegate{RevisionStore.Enable(on.Checked);};
        Note("Saved only on this PC, including the script and embedded data. Review the code before running a restored version.",20,40,870,42);
        Place(versions,20,86,870,106);
        Note("Selected version",20,196,425);Note("Current editor",465,196,425);
        foreach(var box in new[]{before,after}){
            box.Font=new Font("Consolas",10);box.Multiline=true;box.ReadOnly=true;box.BackColor=Color.White;
            box.WordWrap=false;box.ScrollBars=ScrollBars.Both;
        }
        Place(before,20,228,425,262);Place(after,465,228,425,262);
        after.Text=current.Replace("\r","").Replace("\n","\r\n");
        versions.SelectedIndexChanged+=delegate{
            if(versions.SelectedIndex<0)return;
            string file=paths[versions.SelectedIndex];
            try{
                Result=File.ReadAllText(file);
                before.Text=Studio.Decode(Result,new FigureDefaults()).Replace("\r","").Replace("\n","\r\n");
            }catch{Result=null;before.Text="Unavailable";}
        };
        foreach(var path in RevisionStore.Previous(original))AddFile(path,"Previous");
        foreach(var path in Directory.GetFiles(RevisionStore.Folder,"draft-*.pfig").OrderByDescending(f=>File.GetLastWriteTimeUtc(f))){
            if(Path.GetFileNameWithoutExtension(path)!=own)AddFile(path,"Recovery");
        }
        if(paths.Count>0)versions.SelectedIndex=0;else versions.Items.Add("No previous versions or other drafts.");
        ActionButton("Clear local history",20,514,190,()=>{
            if(MessageBox.Show(this,"Delete all saved versions and drafts on this PC?","History",MessageBoxButtons.YesNo)==DialogResult.Yes){
                foreach(string f in Directory.GetFiles(RevisionStore.Folder,"*.pfig"))File.Delete(f);
                Close();
            }
        });
        CancelAt(463,514);
        ActionButton("Save copy .py",557,514,146,()=>{
            if(Result==null)return;
            using(var d=new SaveFileDialog{FileName="restored.py",Filter="Python|*.py"})
                if(d.ShowDialog(this)==DialogResult.OK)File.WriteAllText(d.FileName,Studio.Decode(Result,new FigureDefaults()));
        });
        ActionButton("Restore to editor",714,514,176,()=>{if(Result!=null)DialogResult=DialogResult.OK;},true);
    }
    void AddFile(string path,string label){
        paths.Add(path);versions.Items.Add(label+"   ·   "+File.GetLastWriteTime(path).ToString("yyyy-MM-dd HH:mm:ss"));
    }
}
partial class Studio {
    string appearance,original;
    const string Look="# PythonFigures:1.5|";
    readonly string draft="draft-"+Guid.NewGuid().ToString("N");
    readonly Timer recovery=new Timer{Interval=20000};
    ICSharpCode.AvalonEdit.CodeCompletion.CompletionWindow suggestions;
    void ConfigureTools(){
        recovery.Tick+=delegate{
            if(!dirty || active!=null)return;
            try{RevisionStore.Save(draft,SerializeFigure());}catch(Exception ex){log.Text=ex.Message;}
        };
        recovery.Start();
        FormClosed+=delegate{
            recovery.Dispose();
            try{File.Delete(Path.Combine(RevisionStore.Folder,draft+".pfig"));}catch(IOException){}catch(UnauthorizedAccessException){}
        };
        code.TextArea.TextEntered+=(s,e)=>{if(e.Text==".")CompleteCode(false);};
        code.PreviewKeyDown+=(s,e)=>{
            if(active!=null||System.Windows.Input.Keyboard.Modifiers!=System.Windows.Input.ModifierKeys.Control)return;
            if(e.Key==System.Windows.Input.Key.Space){e.Handled=true;CompleteCode(true);}
            if(e.Key==System.Windows.Input.Key.OemQuestion){
                e.Handled=true;
                var doc=code.Document;
                int start=doc.GetLineByOffset(code.SelectionStart).LineNumber;
                int stop=doc.GetLineByOffset(code.SelectionStart+Math.Max(0,code.SelectionLength-1)).LineNumber;
                using(doc.RunUpdate()){
                    for(int i=stop;i>=start;i--){
                        var line=doc.GetLineByNumber(i);
                        if(doc.GetText(line).StartsWith("# "))doc.Remove(line.Offset,2);
                        else doc.Insert(line.Offset,"# ");
                    }
                }
            }
        };
    }
    void CompleteCode(bool manual){
        if(suggestions!=null||active!=null)return;
        int offset=code.CaretOffset;
        string text=code.Text.Substring(0,offset);
        var match=Regex.Match(text,@"([a-zA-Z_]\w*)\.(\w*)$");
        string obj=match.Groups[1].Value;
        string options="";
        if(obj=="np")options="array arange linspace logspace zeros ones mean std power exp sin cos tan pi sqrt loadtxt genfromtxt random linalg fft";
        else if(obj=="plt")options="subplots figure plot scatter bar stem xlabel ylabel title grid show legend tight_layout xlim ylim savefig";
        else if(obj=="fig")options="savefig add_subplot tight_layout suptitle subplots_adjust colorbar";
        else if(obj=="elm")options="Resistor Capacitor Inductor SourceV SourceI Ground Dot Line Diode Switch Transformer";
        else if(obj=="d")options="config draw save push pop move";
        else if(obj=="schemdraw")options="Drawing elements config";
        else if(obj.StartsWith("ax"))options="plot scatter bar stem step fill_between axhline axvline set_xlabel set_ylabel set_title set_xlim set_ylim set_xscale set_yscale set grid legend annotate text imshow hist";
        else if(!manual)return;
        var names=new HashSet<string>(options.Split(new[]{' '},StringSplitOptions.RemoveEmptyEntries));
        if(options==""){
            foreach(Match m in Regex.Matches(code.Text,@"\b[a-zA-Z_]\w*\b"))names.Add(m.Value);
            foreach(string item in new[]{"plt","np","print","range","import","schemdraw","DATA","OUTPUT","TRANSPARENT","DPI"})names.Add(item);
        }
        var win=new ICSharpCode.AvalonEdit.CodeCompletion.CompletionWindow(code.TextArea);
        suggestions=win;
        foreach(string name in names.OrderBy(s=>s).Take(300))
            win.CompletionList.CompletionData.Add(new Completion(name,obj==""?"Name in editor":obj+"."+name));
        win.Closed+=delegate{suggestions=null;};
        win.StartOffset=offset-Regex.Match(text,@"\w*$").Length;
        win.Show();
    }
    void EditAppearance(){
        using(var d=new AppearanceDialog(appearance)){
            if(d.ShowDialog(this)!=DialogResult.OK)return;
            appearance=d.Result;dirty=true;ResetImage();
        }
    }
    void Revisions(){
        using(var d=new HistoryDialog(code.Text,original,draft)){
            if(d.ShowDialog(this)==DialogResult.OK && Discard()){Restore(d.Result);dirty=true;}
        }
    }
    internal static string ReadLook(string script,FigureDefaults options){
        if(!script.StartsWith(Look,StringComparison.Ordinal))return script;
        int end=script.IndexOf('\n');if(end<0)return script;
        string encoded=script.Substring(Look.Length,end-Look.Length);
        if(encoded.Length>40000)throw new InvalidDataException("Invalid appearance.");
        if(encoded.Length>0)options.AppearanceJson=Appearance.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(encoded))).Pack();
        return script.Substring(end+1);
    }
}

internal sealed class DiagnosticsDialog:ToolWindow {
    internal readonly TextBox report;
    public DiagnosticsDialog():base("Diagnostics",690,440){
        report=Place(new TextBox{Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,WordWrap=false,
            BackColor=Color.White,Font=new Font("Consolas",10)},16,15,658,340);
        var check=ActionButton("Run tests",16,370,142,()=>{},true);
        check.Click+=async delegate{
            check.Enabled=false;report.Text="Testing the bundled environment…";
            try{report.Text=await System.Threading.Tasks.Task.Run(()=>Test());}
            catch(Exception e){report.Text=e.Message;}
            finally{if(!IsDisposed)check.Enabled=true;}
        };
        ActionButton("Copy report",170,370,145,()=>Clipboard.SetText(report.Text));
        ActionButton("Open folder",328,370,155,()=>Process.Start("explorer.exe","\""+AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\')+"\""));
        CancelAt(590,370);
        report.Text="Python Figures 1.5.1\r\n"+Studio.PythonPath()+"\r\n\r\nRun tests renders a built-in example only.";
    }
    internal static string Test(){
        var temp=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),"PF-test-"+Guid.NewGuid().ToString("N"))).FullName;
        string dir=AppDomain.CurrentDomain.BaseDirectory;
        try{
            File.WriteAllText(Path.Combine(temp,"source.py"),
                "import sys, matplotlib, PIL, schemdraw, numpy\nimport matplotlib.pyplot as plt\n"+
                "print('Python',sys.version.split()[0])\nfor m in [matplotlib, PIL, schemdraw, numpy]: print(m.__name__,m.__version__)\nplt.plot([0,1],[1,2])");
            var info=new ProcessStartInfo(Studio.PythonPath()," -I -B -X utf8 \""+Path.Combine(dir,"render.py")+"\" 96 no original"){
                WorkingDirectory=temp,UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true};
            var report=new StringBuilder("Python Figures 1.5.1\r\n"+Studio.PythonPath()+"\r\n");
            using(var proc=Process.Start(info)){
                var output=proc.StandardOutput.ReadToEndAsync();var err=proc.StandardError.ReadToEndAsync();
                if(!proc.WaitForExit(90000)){proc.Kill();throw new Exception("Timeout");}
                report.AppendLine(output.Result);report.AppendLine(err.Result);
                foreach(var format in new[]{"png","svg","pdf"})
                    report.AppendLine(format.ToUpperInvariant()+"   "+(File.Exists(Path.Combine(temp,"result."+format))?"OK":"Missing"));
            }
            foreach(var host in new[]{"Word","PowerPoint","Excel"}){
                var reg=Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Office\"+host+@"\Addins\PythonFigures.Connect","LoadBehavior",null);
                report.AppendLine(host+"   COM LoadBehavior = "+(reg??"not registered"));
            }
            report.AppendLine("VBA editor   "+(File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"PythonFigures","app","native-editor-1.5.1.txt"))?"prepared":"not prepared"));
            return report.ToString();
        }finally{try{Directory.Delete(temp,true);}catch(IOException){}}
    }
}
