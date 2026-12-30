using System;
using System.IO;
using System.IO.Compression;
using System.Drawing;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Web.Script.Serialization;

sealed class FigureLibrary : ToolWindow {
    public class Model {
        public string Name, Description, Figure, Thumbnail;
        public bool Favorite;
        public long Used;
        [ScriptIgnore] public string Id;
        public override string ToString(){return (Favorite?"★  ":"    ")+Name;}
        public Image Preview(){
            byte[] bytes=Convert.FromBase64String(Thumbnail);
            if(bytes.Length<24 || bytes.Length>500000 || bytes[0]!=137 || bytes[1]!=80 ||
               bytes[16]!=0 || bytes[17]!=0 || bytes[18]>2 || bytes[20]!=0 || bytes[21]!=0 || bytes[22]>2)
                throw new InvalidDataException("Invalid thumbnail.");
            using(var ms=new MemoryStream(bytes))
            using(var img=Image.FromStream(ms))return new Bitmap(img);
        }
    }
    static readonly JavaScriptSerializer json=new JavaScriptSerializer();
    internal static readonly string Root=Path.Combine(Path.GetDirectoryName(FigureDefaults.SettingsPath),"Library");
    public string Selection;
    readonly ListBox list=new ListBox{HorizontalScrollbar=true,IntegralHeight=false};
    readonly PictureBox preview=new PictureBox{SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White};
    readonly TextBox search=new TextBox();
    readonly ComboBox view=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList};
    readonly Label details;
    readonly List<Model> items=new List<Model>();
    Model Current{get{return list.SelectedItem as Model;}}
    internal static string Save(Model model,string root){
        Directory.CreateDirectory(root);
        if(model.Id==null)model.Id=Guid.NewGuid().ToString("N");
        string target=Path.Combine(root,model.Id+".json");
        string temp=target+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{
            File.WriteAllText(temp,json.Serialize(model));
            if(File.Exists(target))File.Replace(temp,target,null);else File.Move(temp,target);
        }finally{if(File.Exists(temp))File.Delete(temp);}
        return target;
    }
    internal static Model Read(string text){
        var m=json.Deserialize<Model>(text);
        if(m==null||String.IsNullOrWhiteSpace(m.Name)||m.Name.Length>160||
           m.Description==null||m.Description.Length>160||m.Figure==null||m.Figure.Length>250000)
            throw new InvalidDataException("Invalid model file.");
        Studio.Decode(m.Figure,new FigureDefaults());
        using(var image=m.Preview()){}
        return m;
    }
    public static Model Make(string name,string description,string figure,Image img){
        double scale=Math.Min(500.0/img.Width,300.0/img.Height);
        using(var bmp=new Bitmap(Math.Max(1,(int)(img.Width*scale)),Math.Max(1,(int)(img.Height*scale))))
        using(var ms=new MemoryStream()){
            using(var g=Graphics.FromImage(bmp)){
                g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.Clear(Color.White);g.DrawImage(img,0,0,bmp.Width,bmp.Height);
            }
            bmp.Save(ms,System.Drawing.Imaging.ImageFormat.Png);
            return new Model{Name=name,Description=description,Figure=figure,Thumbnail=Convert.ToBase64String(ms.ToArray()),Used=DateTime.UtcNow.Ticks};
        }
    }
    public static void Backup(string path,IEnumerable<Model> models){
        using(var file=File.Create(path))
        using(var archive=new ZipArchive(file,ZipArchiveMode.Create)){
            foreach(var item in models){
                var entry=archive.CreateEntry(item.Id+".json");
                using(var writer=new StreamWriter(entry.Open()))writer.Write(json.Serialize(item));
            }
        }
    }
    public static List<Model> Import(string path){
        var models=new List<Model>();
        using(var z=ZipFile.OpenRead(path)){
            if(z.Entries.Count>500 || z.Entries.Sum(i=>i.Length)>64000000)throw new InvalidDataException("Library too large.");
            foreach(var entry in z.Entries){
                if(entry.Length>1500000 || !entry.Name.EndsWith(".json"))throw new InvalidDataException("Unexpected library entry.");
                // No paths from the archive are extracted. Each import receives a new local ID.
                using(var reader=new StreamReader(entry.Open())){
                    var m=Read(reader.ReadToEnd());m.Id=null;models.Add(m);
                }
            }
        }
        return models;
    }
    public FigureLibrary():base("My Figures",820,520){
        Directory.CreateDirectory(Root);
        int skipped=0;
        foreach(var file in Directory.EnumerateFiles(Root,"*.json")){
            try{
                if(new FileInfo(file).Length>1500000)throw new InvalidDataException();
                var m=Read(File.ReadAllText(file));
                m.Id=Path.GetFileNameWithoutExtension(file);items.Add(m);
            }catch{skipped++;}
        }
        Note("Search",18,16,68);Place(search,89,18,374);
        Place(view,475,18,327);view.Items.AddRange(new[]{"Recent figures","Favorites","All by name"});view.SelectedIndex=0;
        Place(list,18,64,306,306);Place(preview,335,64,467,236);
        details=Note("",337,304,460,66);
        Note("Open a model to review its code. Export includes all saved models and their data.",18,383,778);
        ActionButton("Favorite ★",18,418,123,()=>{
            if(Current==null)return;
            var m=Current;m.Favorite=!m.Favorite;Save(m,Root);Filter(m);
        });
        ActionButton("Delete",148,418,83,()=>{
            var m=Current;
            if(m!=null&&MessageBox.Show(this,"Delete "+m.Name+" from this library?","My Figures",MessageBoxButtons.YesNo)==DialogResult.Yes){
                File.Delete(Path.Combine(Root,m.Id+".json"));items.Remove(m);Filter(null);
            }
        });
        ActionButton("Import ZIP",240,418,115,()=>{
            using(var d=new OpenFileDialog{Filter="Python Figures library|*.zip"}){
                if(d.ShowDialog(this)!=DialogResult.OK)return;
                var imported=Import(d.FileName);
                foreach(var m in imported){Save(m,Root);items.Add(m);}
                search.Clear();view.SelectedIndex=0;Filter(imported.FirstOrDefault());
            }
        });
        ActionButton("Export ZIP",364,418,115,()=>{
            if(items.Count==0)throw new Exception("Save a model first.");
            using(var d=new SaveFileDialog{Filter="Python Figures library|*.zip",FileName="Python-Figures.zip"})
                if(d.ShowDialog(this)==DialogResult.OK)Backup(d.FileName,items);
        });
        CancelAt(553,418);
        var open=ActionButton("Open",648,418,154,()=>{
            if(Current==null)return;
            Current.Used=DateTime.UtcNow.Ticks;Save(Current,Root);Selection=Current.Figure;DialogResult=DialogResult.OK;
        },true);
        Note(skipped==0?"To add a model, preview a figure in the editor and click Save to Library.":skipped+" unreadable model(s) were skipped.",18,470,780);
        AcceptButton=open;
        list.DoubleClick+=delegate{open.PerformClick();};
        list.SelectedIndexChanged+=delegate{ShowModel();};
        search.TextChanged+=delegate{Filter(null);};view.SelectedIndexChanged+=delegate{Filter(null);};
        Filter(null);
    }
    void Filter(Model selected){
        list.Items.Clear();
        foreach(var m in view.SelectedIndex==2?items.OrderBy(i=>i.Name):items.OrderByDescending(i=>i.Used)){
            if(view.SelectedIndex==1&&!m.Favorite)continue;
            if((m.Name+" "+m.Description).IndexOf(search.Text,StringComparison.OrdinalIgnoreCase)>=0)list.Items.Add(m);
        }
        if(list.Items.Count>0)list.SelectedIndex=Math.Max(0,selected==null?0:list.Items.IndexOf(selected));
        else ShowModel();
    }
    void ShowModel(){
        var old=preview.Image;preview.Image=null;if(old!=null)old.Dispose();
        details.Text=Current==null?"No matching models.":Current.Name+"\n"+Current.Description;
        if(Current!=null)preview.Image=Current.Preview();
    }
    protected override void Dispose(bool disposing){
        if(disposing && preview.Image!=null)preview.Image.Dispose();
        base.Dispose(disposing);
    }
}

partial class Studio {
    void SaveModel(){
        if(image==null){log.Text="Press F5 to preview the model before saving.";return;}
        string name=ToolWindow.Ask(this,"Save to Library","Model name","My figure");
        if(name==null)return;
        string description=ToolWindow.Ask(this,"Save to Library","Description",style.Text+" · "+dpi.Value+" DPI");
        if(description==null)return;
        FigureLibrary.Save(FigureLibrary.Make(name,description,SerializeFigure(),picture.Image),FigureLibrary.Root);
        log.Text="Saved "+name+" in My Figures.";
    }
    void OpenModel(){
        using(var d=new FigureLibrary()){
            if(d.ShowDialog(this)!=DialogResult.OK || !Discard())return;
            Restore(d.Selection);
        }
    }
}
