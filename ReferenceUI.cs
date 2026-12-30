using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Text;

internal sealed class CaptionEditor : ToolWindow {
    readonly TextBox key=new TextBox(), text=new TextBox();
    readonly ComboBox prefix=new ComboBox(),separator=new ComboBox();
    readonly ComboBox where=new ComboBox(),align=new ComboBox(),scheme=new ComboBox();
    readonly CheckBox include=new CheckBox(),keep=new CheckBox();
    readonly Label preview;
    public CaptionSpec Value;
    public CaptionEditor(ReferenceBook book,FigureEntry f):base(f.Spec==null?"Number Figure":"Edit Caption",610,505){
        var s=f.Spec??new CaptionSpec();
        Note("Label ID",24,18,125);Place(key,165,20,417);key.Text=s.Key;
        Note("Caption",24,61,125);Place(text,165,63,417);text.Text=s.Caption;text.MaxLength=350;
        Note("Prefix",24,104,125);Place(prefix,165,106,195);
        prefix.Items.AddRange(new[]{"Figura","Figure","Gráfico","Chart","Diagrama","Circuito"});prefix.Text=s.Prefix;
        Note("Separator",375,104,101);Place(separator,481,106,101);
        separator.Items.AddRange(new[]{" – ",". ",": "," — "," - "," "});separator.Text=s.Separator;
        Note("Position",24,148,125);Place(where,165,150,417);
        where.Items.AddRange(new[]{"Below picture","Above picture"});where.SelectedIndex=s.Above?1:0;
        Note("Alignment",24,192,125);Place(align,165,194,417);
        align.Items.AddRange(new[]{"Left","Center","Right"});align.SelectedIndex=s.Align;
        Note("Numbering",24,236,125);Place(scheme,165,238,417);
        scheme.Items.AddRange(new[]{"1, 2, 3","I, II, III"});
        if(book.Word)scheme.Items.AddRange(new[]{"2.1, 2.2  ·  Heading 1","2-1, 2-2  ·  Heading 1"});
        scheme.SelectedIndex=s.Scheme;
        foreach(var c in new[]{where,align,scheme})c.DropDownStyle=ComboBoxStyle.DropDownList;
        Place(include,24,282,552);include.Text="Include in list of figures";include.Checked=s.Include;
        Place(keep,24,315,552);keep.Text="Keep caption and picture together";keep.Checked=s.Keep;keep.Visible=book.Word;
        preview=Note("",24,355,558,65);preview.ForeColor=Teal;preview.BackColor=Color.White;
        align.SelectedIndexChanged+=delegate{Preview();};
        foreach(Control c in new Control[]{text,prefix,separator,scheme})c.TextChanged+=delegate{Preview();};
        Preview();
        CancelAt(325,445);
        AcceptButton=ActionButton("Save caption",420,445,162,()=>{
            Value=new CaptionSpec{Key=key.Text.Trim(),Caption=text.Text.Trim(),Prefix=prefix.Text.Trim(),
                Separator=separator.Text,Above=where.SelectedIndex==1,Align=align.SelectedIndex,
                Scheme=scheme.SelectedIndex,Keep=keep.Checked,Include=include.Checked};
            Value.Validate(book.Word);
            if(book.Figures.Any(x=>x!=f && x.Spec!=null && String.Equals(x.Spec.Key,Value.Key,StringComparison.OrdinalIgnoreCase)))
                throw new Exception("That ID is already in use.");
            DialogResult=DialogResult.OK;
        },true);
    }
    void Preview(){
        preview.TextAlign=align.SelectedIndex==0?ContentAlignment.MiddleLeft:align.SelectedIndex==2?ContentAlignment.MiddleRight:ContentAlignment.MiddleCenter;
        preview.Text=prefix.Text+" "+new[]{"1","I","2.1","2-1"}[Math.Max(0,scheme.SelectedIndex)]+separator.Text+text.Text;
    }
}
internal sealed class BrowseFigures : ToolWindow {
    readonly PictureBox thumbnail=new PictureBox{SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White};
    readonly ListBox list=new ListBox{IntegralHeight=false,HorizontalScrollbar=true};
    readonly ComboBox format=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
    readonly CheckBox link=new CheckBox{Checked=true,Text="Insert as hyperlink"};
    readonly TextBox search=new TextBox();
    readonly Label details;
    readonly ReferenceBook book;
    readonly bool cite;
    public FigureEntry Selected{get{return list.SelectedItem as FigureEntry;}}
    public int Format{get{return format.SelectedIndex;}}
    public bool Link{get{return link.Checked;}}
    public string Choice;
    public BrowseFigures(ReferenceBook current,bool citing):base(citing?"Cross-reference":"Manage Figures",780,495){
        book=current;cite=citing;
        Note("Search",20,15,80);Place(search,105,18,650);
        Place(list,20,60,460,220);
        Place(thumbnail,490,60,265,220);
        FormClosed+=delegate{if(thumbnail.Image!=null)thumbnail.Image.Dispose();};
        details=Note("",20,290,735,65);details.BackColor=Color.White;details.ForeColor=Teal;
        if(cite){
            Place(format,20,371,433);Place(link,470,371,285);
            format.Items.AddRange(new[]{"Label + number","Fig. + number","Number","Full caption","Caption text",book.Word?"Page number":book.Slides?"Slide":"Worksheet"});
            format.SelectedIndex=0;
        }else{
            ActionButton("Caption",20,367,126,()=>Choose("Number"));
            ActionButton("Duplicate",154,367,128,()=>Choose("Duplicate"));
            ActionButton("Export .py",290,367,125,()=>Choose("Export"));
            ActionButton("Edit Figure",422,367,127,()=>Choose("Edit"));
            ActionButton("Save to Library",557,367,198,()=>Choose("SaveModel"));
        }
        CancelAt(485,432);
        var ok=ActionButton(cite?"Insert reference":"Go to figure",580,432,175,()=>Choose(cite?"Cite":"Locate"),true);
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
        foreach(var f in book.Figures)if((!cite || f.Spec!=null)&&f.ToString().IndexOf(search.Text.Trim(),StringComparison.OrdinalIgnoreCase)>=0)list.Items.Add(f);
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
        int format=0;bool link=true;
        if(owner.Handle==IntPtr.Zero)owner=null;
        if(action=="Cite" || action=="Manage"){
            if(action=="Cite"&&!book.Figures.Any(f=>f.Spec!=null))throw new Exception("Use Number Figure first.");
            using(var d=new BrowseFigures(book,action=="Cite")){
                if(d.ShowDialog(owner)!=DialogResult.OK)return;
                target=d.Selected;format=d.Format;link=d.Link;action=d.Choice;
            }
        }
        CheckWindow((dynamic)app,host,handle);
        if(action=="Number" || action=="Caption"){
            target=target??book.Selected();
            if(target==null)throw new Exception("Select a picture.");
            using(var d=new CaptionEditor(book,target)){
                if(d.ShowDialog(owner)!=DialogResult.OK)return;
                CheckWindow((dynamic)app,host,handle);book.SetCaption(target,d.Value);
            }
        }else if(action=="Cite")book.InsertRef(target,format,link);
        else if(action=="List")book.InsertList();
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
