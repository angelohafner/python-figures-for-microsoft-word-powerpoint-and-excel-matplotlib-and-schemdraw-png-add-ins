using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Text;

internal sealed class BrowseFigures : ToolWindow {
    readonly PictureBox thumbnail=new PictureBox{SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White};
    readonly ListBox list=new ListBox{IntegralHeight=false,HorizontalScrollbar=true};
    readonly TextBox search=new TextBox();
    readonly Label details;
    readonly ReferenceBook book;
    public FigureEntry Selected{get{return list.SelectedItem as FigureEntry;}}
    public string Choice;
    public BrowseFigures(ReferenceBook current):base("Manage Figures",780,495){
        book=current;
        Note("Search",20,15,80);Place(search,105,18,650);
        Place(list,20,60,460,220);
        Place(thumbnail,490,60,265,220);
        FormClosed+=delegate{if(thumbnail.Image!=null)thumbnail.Image.Dispose();};
        details=Note("",20,290,735,65);details.BackColor=Color.White;details.ForeColor=Teal;
        ActionButton("Duplicate",20,367,160,()=>Choose("Duplicate"));
        ActionButton("Export .py",190,367,154,()=>Choose("Export"));
        ActionButton("Edit Figure",354,367,160,()=>Choose("Edit"));
        ActionButton("Save to Library",524,367,231,()=>Choose("SaveModel"));
        CancelAt(485,432);
        var ok=ActionButton("Go to figure",580,432,175,()=>Choose("Locate"),true);
        AcceptButton=ok;
        list.DoubleClick+=delegate{ok.PerformClick();};
        list.SelectedIndexChanged+=delegate{Describe();};
        search.TextChanged+=delegate{Filter();};Filter();
    }
    void Describe(){
        var f=Selected;
        if(thumbnail.Image!=null){thumbnail.Image.Dispose();thumbnail.Image=null;}
        if(f==null){details.Text="No matches.";return;}
        thumbnail.Image=book.Thumbnail(f);
        string info="Picture";
        try{
            var code=f.Source;
            if(code!=null)info="Python"+(code.Contains("DATA = [")?"  ·  DATA":"")+
              (System.Text.RegularExpressions.Regex.IsMatch(code,@"\b(open|loadtxt|read_csv|read_excel|genfromtxt)\s*\(")?"  ·  Check external files":"");
        }catch{info="Unreadable code";}
        details.Text=info+(thumbnail.Image==null?"   ·   Preview unavailable":"")+"    "+f.Location+"\n"+f.Full;
    }
    void Filter(){
        list.Items.Clear();
        foreach(var f in book.Figures)if(f.ToString().IndexOf(search.Text.Trim(),StringComparison.OrdinalIgnoreCase)>=0)list.Items.Add(f);
        if(list.Items.Count>0)list.SelectedIndex=0;else Describe();
    }
    void Choose(string action){
        if(Selected==null)return;
        Choice=action;DialogResult=DialogResult.OK;
    }
}
internal static class OfficeCommand {
    delegate bool Visitor(IntPtr h,IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h,Visitor visit,IntPtr data);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h,StringBuilder name,int count);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd,uint id,ref Guid iid,[MarshalAs(UnmanagedType.Interface)]out object obj);
    sealed class Window : IWin32Window {
        public IntPtr Handle{get;set;}
    }
    internal static string PresentationName;
    internal static object Attach(string host,int handle){
        if(host!="Word" && host!="Excel" && host!="PowerPoint")throw new Exception("Unknown Office application.");
        if(host=="PowerPoint"){
            object slides=Marshal.GetActiveObject("PowerPoint.Application");
            CheckWindow((dynamic)slides,host,handle);
            return slides;
        }
        object app=null;
        EnumChildWindows(new IntPtr(handle),(h,p)=>{
            var cls=new StringBuilder(80);GetClassName(h,cls,80);
            if(cls.ToString()!="_WwG"&&cls.ToString()!="EXCEL7"&&cls.ToString()!="paneClassDC")return true;
            var iid=new Guid("00020400-0000-0000-C000-000000000046");
            object obj;
            if(AccessibleObjectFromWindow(h,0xfffffff0,ref iid,out obj)==0 && obj!=null){
                try{app=((dynamic)obj).Application;}catch(COMException){}
            }
            return app==null;
        },IntPtr.Zero);
        if(app==null)app=Marshal.GetActiveObject(host+".Application");
        CheckWindow((dynamic)app,host,handle);
        return app;
    }
    static void CheckWindow(dynamic app,string host,int handle){
        if(host=="PowerPoint"){
            if(!String.Equals((string)app.ActivePresentation.Name,PresentationName,StringComparison.OrdinalIgnoreCase))
                throw new Exception("Return to the original presentation and try again.");
            return;
        }
        int current=host=="Word"?(int)app.ActiveWindow.Hwnd:(int)app.Hwnd;
        if(current!=handle)throw new Exception("Return to the original Office window and try again.");
    }
    internal static void Run(string host,int handle,string action){
        object app=Attach(host,handle);
        var book=new ReferenceBook(app,host);
        var owner=new Window{Handle=new IntPtr(handle)};
        if(host=="PowerPoint"){
            foreach(var process in System.Diagnostics.Process.GetProcessesByName("POWERPNT"))
                using(process)if(process.MainWindowTitle.Contains(PresentationName))owner.Handle=process.MainWindowHandle;
        }
        FigureEntry target=null;
        if(owner.Handle==IntPtr.Zero)owner=null;
        if(action=="Manage"){
            using(var d=new BrowseFigures(book)){
                if(d.ShowDialog(owner)!=DialogResult.OK)return;
                target=d.Selected;action=d.Choice;
            }
        }
        CheckWindow((dynamic)app,host,handle);
        if(action.StartsWith("Seq",StringComparison.Ordinal))book.InsertNumber(action);
        else if(action=="Cite"){
            var choices=book.Choices();
            if(choices.Count==0)throw new Exception(PFText.Pt?"Insira um número em Sequências primeiro.":"Insert a number from Sequences first.");
            using(var d=new PickSequence(choices)){
                if(d.ShowDialog(owner)!=DialogResult.OK)return;
                CheckWindow((dynamic)app,host,handle);book.CiteNumber(d.Choice);
            }
        }
        else if(action=="Update")book.Update();
        else if(action=="Locate")book.Locate(target);
        else if(action=="Duplicate")book.Duplicate(target);
        else if(action=="SaveModel"){
            var source=target.Source;
            if(source==null)throw new Exception("This picture has no embedded Python script.");
            string name=ToolWindow.Ask(owner,"Save to Library","Model name",target.Spec==null?"Figure":target.Spec.Key);
            if(name==null)return;
            var desc=target.Spec==null?target.Location:target.Spec.Caption;
            using(var preview=book.Thumbnail(target))
            using(var image=new Bitmap(460,220)){
                using(var g=Graphics.FromImage(image)){
                    g.Clear(Color.White);
                    using(var font=new Font("Segoe UI",16))g.DrawString(name+"\n"+desc,font,Brushes.Teal,new RectangleF(15,14,430,193));
                }
                FigureLibrary.Save(FigureLibrary.Make(name,desc.Substring(0,Math.Min(desc.Length,160)),source,preview??image),FigureLibrary.Root);
            }
        }
        else if(action=="Edit"){
            if(target.Source==null)throw new Exception("This picture has no embedded Python script.");
            book.Locate(target);
            var plugin=new FigureConnect();Array custom=null;
            plugin.OnConnection(app,0,null,ref custom);
            plugin.Run("Replace");
        }else if(action=="Export"){
            if(target.Source==null)throw new Exception("This picture has no embedded Python script.");
            using(var dlg=new SaveFileDialog{Filter="Python|*.py",FileName="figure.py"})
                if(dlg.ShowDialog(owner)==DialogResult.OK)File.WriteAllText(dlg.FileName,Studio.Decode(target.Source,new FigureDefaults()));
        }
        if(book.Notice.Length>0)MessageBox.Show(owner,book.Notice,"Python Figures");
    }
}

internal sealed partial class ReferenceBook {
    // Read the cached Office image only. Never evaluate the figure or follow an external relationship.
    public Image Thumbnail(FigureEntry f){
        try{
            if(Word){
                byte[] data=f.Pic.Range.EnhMetaFileBits;
                using(var stream=new MemoryStream(data))
                using(var image=Image.FromStream(stream))return FitImage(image);
            }
            if(Slides){
                string tmp=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".png");
                try{
                    f.Pic.Export(tmp,2);
                    using(var image=Image.FromFile(tmp))return FitImage(image);
                }finally{if(File.Exists(tmp))File.Delete(tmp);}
            }
            string file=Doc.FullName;
            if(!Path.IsPathRooted(file)||file.StartsWith(@"\\")||!File.Exists(file))return null;
            string title=f.Pic.Title;
            if(f.Id==null && String.IsNullOrEmpty(title))return null;
            using(var stream=File.Open(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
            using(var archive=new System.IO.Compression.ZipArchive(stream,System.IO.Compression.ZipArchiveMode.Read)){
                foreach(var entry in archive.Entries){
                    if(!System.Text.RegularExpressions.Regex.IsMatch(entry.FullName,@"^xl/drawings/drawing\d+\.xml$")||entry.Length>8000000)continue;
                    var xml=new System.Xml.XmlDocument{XmlResolver=null};
                    using(var input=entry.Open())xml.Load(input);
                    foreach(System.Xml.XmlNode pic in xml.SelectNodes("//*[local-name()='pic']")){
                        var prop=pic.SelectSingleNode(".//*[local-name()='cNvPr']") as System.Xml.XmlElement;
                        if(prop==null || (f.Id!=null?!prop.GetAttribute("descr").EndsWith("[PF:"+f.Id+"]"):prop.GetAttribute("title")!=title))continue;
                        var blip=pic.SelectSingleNode(".//*[local-name()='blip']") as System.Xml.XmlElement;
                        if(blip==null)continue;
                        string rid=blip.GetAttribute("embed","http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        var rel=archive.GetEntry("xl/drawings/_rels/"+entry.Name+".rels");
                        if(rel==null||rel.Length>1000000)continue;
                        var refs=new System.Xml.XmlDocument{XmlResolver=null};
                        using(var input=rel.Open())refs.Load(input);
                        foreach(System.Xml.XmlElement link in refs.DocumentElement.ChildNodes){
                            if(link.GetAttribute("Id")!=rid||link.HasAttribute("TargetMode"))continue;
                            string path=link.GetAttribute("Target");
                            if(!path.StartsWith("../media/"))continue;
                            var bitmap=archive.GetEntry("xl/media/"+Path.GetFileName(path));
                            if(bitmap==null||bitmap.Length>10000000)continue;
                            using(var input=bitmap.Open())
                            using(var image=Image.FromStream(input))return FitImage(image);
                        }
                    }
                }
            }
        }catch(Exception){/* The list still works for unsaved or unsupported pictures. */}
        return null;
    }
    static Image FitImage(Image img){
        double scale=Math.Min(460.0/img.Width,280.0/img.Height);
        return new Bitmap(img,Math.Max(1,(int)(img.Width*scale)),Math.Max(1,(int)(img.Height*scale)));
    }
}
