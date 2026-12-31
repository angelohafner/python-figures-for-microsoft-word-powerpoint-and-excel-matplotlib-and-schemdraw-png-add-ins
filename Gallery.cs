using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

internal sealed class ExampleGallery : Form {
    internal sealed class Sample {
        public readonly string Name, Title, Category, Terms;
        public Sample(string name,string title,string category,string terms){
            Name=name;Title=title;Category=category;Terms=terms;
        }
        public bool Matches(string category,string query){
            return (category=="All topics" || category==Category)
                && (Title+" "+Category+" "+Name+" "+Terms).IndexOf(query.Trim(),StringComparison.OrdinalIgnoreCase)>=0;
        }
    }
    internal static readonly Sample[] Samples={
        new Sample("Matplotlib","Capacitor charging","Circuits","RC voltage time constant capacitor carga"),
        new Sample("Schemdraw","RC circuit","Circuits","schematic resistor capacitor circuito"),
        new Sample("Bode","Bode plot","Control","frequency response low-pass filter gain phase filtro"),
        new Sample("Phasors","Voltage phasors","Power","three-phase fasores tensão"),
        new Sample("PWM","Sinusoidal PWM","Power","carrier pulses modulation modulação"),
        new Sample("StepResponse","Step response","Control","damping transient second order degrau"),
        new Sample("ThreePhase","Three-phase voltages","Power","sinusoids waveform trifásico tensões"),
        new Sample("Divider","Voltage divider","Circuits","schemdraw resistor schematic divisor de tensão"),
        new Sample("Harmonics","Harmonic spectrum","Power","THD harmonic distortion harmônicas"),
        new Sample("Calibration","Sensor calibration","Data","linear regression fit scatter calibração"),
        new Sample("Histogram","Resistance histogram","Data","statistics distribution measurements histograma"),
        new Sample("Contour","Temperature map","Data","field contour thermal heatmap temperatura"),
        new Sample("Nyquist","Nyquist plot","Control","frequency stability estabilidade"),
        new Sample("RootLocus","Root locus","Control","poles lugar raízes"),
        new Sample("PowerTriangle","Power triangle","Power","potência ativa reativa fator"),
        new Sample("Magnetization","Magnetization loop","Power","hysteresis magnetic histerese"),
        new Sample("Saturation","Transformer saturation","Power","saturação transformador"),
        new Sample("RLC","Series RLC transient","Circuits","transitório amortecimento"),
        new Sample("Fault","Asymmetric fault current","Power","curto circuito assimétrico"),
        new Sample("Sequence","Symmetrical components","Power","sequência componentes simétricas"),
        new Sample("Fourier","Fourier spectrum","Data","FFT frequência espectro"),
        new Sample("Park","Clarke and Park transforms","Power","alpha beta dq transformadas"),
        new Sample("SPWM","Bipolar SPWM inverter","Power","inversor modulação"),
        new Sample("Overcurrent","Overcurrent relay curves","Power","sobrecorrente relé proteção"),
        new Sample("SingleLine","Single-line diagram","Circuits","diagrama unifilar"),
        new Sample("Rectifier","Three-phase bridge rectifier","Circuits","retificador trifásico"),
        new Sample("Converters","Buck and boost converters","Circuits","conversor elevador abaixador"),
        new Sample("Motor","Induction motor torque","Power","motor indução torque"),
        new Sample("Surface","3D surface","Data","superfície três dimensões"),
        new Sample("Measurements","Measurement table","Data","csv excel dados medições")
    };
    static readonly Color Ink=Color.FromArgb(22,54,70), Teal=Color.FromArgb(0,102,100);
    readonly FlowLayoutPanel list=new FlowLayoutPanel {AutoScroll=true,WrapContents=true,TabIndex=2};
    readonly ComboBox topics=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList,TabIndex=1};
    readonly TextBox search=new TextBox{TabIndex=0,AccessibleName="Search examples"};
    readonly Label empty=new Label {Text="No examples found. Try a different topic or keyword.",AutoSize=true};
    readonly Label count=new Label {AutoSize=true,ForeColor=Teal};
    public string Selection { get; private set; }

    sealed class Tile : Button {
        public readonly Sample Item;
        readonly Image preview;
        bool hot;
        public Tile(Sample item,string folder){
            Item=item;AccessibleName=item.Title+" / "+item.Category;Cursor=Cursors.Hand;
            FlatStyle=FlatStyle.Flat;BackColor=Color.White;
            string path=Path.Combine(folder,item.Name+".png");
            if(File.Exists(path))using(var img=Image.FromFile(path))preview=new Bitmap(img);
        }
        protected override void Dispose(bool disposing){
            if(disposing && preview!=null)preview.Dispose();
            base.Dispose(disposing);
        }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hot=true;Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hot=false;Invalidate();}
        protected override void OnPaint(PaintEventArgs e){
            var g=e.Graphics;
            g.Clear(Color.White);
            int pad=Math.Max(8,Width/22), label=Font.Height*3;
            int room=Height-label-2*pad;
            if(preview!=null && room>0){
                float scale=Math.Min((Width-2f*pad)/preview.Width,(float)room/preview.Height);
                int w=(int)(preview.Width*scale),h=(int)(preview.Height*scale);
                g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.DrawImage(preview,(Width-w)/2,pad+(room-h)/2,w,h);
            }
            var bounds=new Rectangle(pad,Height-label,Width-2*pad,Font.Height+4);
            using(var bold=new Font(Font,FontStyle.Bold))
                TextRenderer.DrawText(g,Item.Title,bold,bounds,Ink,TextFormatFlags.Left|TextFormatFlags.EndEllipsis);
            bounds.Y+=Font.Height+3;
            string library=Item.Name=="Schemdraw" || Item.Name=="Divider"?"Schemdraw":"Matplotlib";
            TextRenderer.DrawText(g,Item.Category+"   ·   "+library,Font,bounds,Teal,TextFormatFlags.Left);
            using(var line=new Pen(hot || Focused?Teal:Color.FromArgb(207,222,227),hot || Focused?3:1))
                g.DrawRectangle(line,1,1,Width-3,Height-3);
        }
    }
    public ExampleGallery(string folder){
        Text="Python Figures 1.5.1  /  Gallery";Load+=delegate{PFText.Translate(this);};
        Font=new Font("Segoe UI",10);ForeColor=Ink;BackColor=Color.FromArgb(241,245,247);
        StartPosition=FormStartPosition.CenterScreen;
        AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
        ClientSize=new Size(940,640);MinimumSize=new Size(740,500);
        var heading=new Label{Text="Example gallery",AutoSize=true,Font=new Font("Segoe UI",17,FontStyle.Bold),Location=new Point(20,13)};
        count.Location=new Point(24,55);
        var hint=new Label{Text="Search",AutoSize=true,Location=new Point(383,11)};
        search.SetBounds(386,36,300,29);
        topics.Items.AddRange(new object[]{"All topics","Circuits","Control","Power","Data"});
        topics.SelectedIndex=0;topics.AccessibleName="Topic";topics.SetBounds(700,36,216,29);
        hint.Anchor=search.Anchor=topics.Anchor=AnchorStyles.Right|AnchorStyles.Top;
        list.SetBounds(17,86,910,490);
        list.Anchor=AnchorStyles.Left|AnchorStyles.Top|AnchorStyles.Right|AnchorStyles.Bottom;
        var info=new Label{Text="Choose an example to open its code. Review it, then press F5 to preview.",AutoSize=true,Location=new Point(22,596),Anchor=AnchorStyles.Left|AnchorStyles.Bottom};
        var cancel=new Button{Text="Cancel",BackColor=Color.White,FlatStyle=FlatStyle.Flat,Anchor=AnchorStyles.Bottom|AnchorStyles.Right};
        cancel.SetBounds(798,588,118,34);cancel.DialogResult=DialogResult.Cancel;CancelButton=cancel;
        Controls.AddRange(new Control[]{heading,count,hint,search,topics,list,info,cancel});
        list.SuspendLayout();
        foreach(var item in Samples){
            var tile=new Tile(item,folder);
            tile.Click+=delegate {Selection=tile.Item.Name;DialogResult=DialogResult.OK;};
            list.Controls.Add(tile);
        }
        list.Controls.Add(empty);
        list.ResumeLayout();
        list.SizeChanged+=delegate {LayoutTiles();};
        search.TextChanged+=delegate {Filter();};
        topics.SelectedIndexChanged+=delegate {Filter();};
        Shown+=delegate {LayoutTiles();search.Focus();};
        Filter();
    }
    void LayoutTiles(){
        list.SuspendLayout();
        int pad=Math.Max(4,Font.Height/3);
        int width=(list.Width-SystemInformation.VerticalScrollBarWidth-6)/3-2*pad;
        foreach(Control child in list.Controls)if(child is Tile){
            child.Margin=new Padding(pad);
            child.Size=new Size(Math.Max(80,width),Math.Max(Font.Height*10,Math.Min(Font.Height*14,width*4/5)));
        }
        list.ResumeLayout();
    }
    void Filter(){
        int found=0;
        list.SuspendLayout();
        foreach(Control child in list.Controls){
            var tile=child as Tile;
            if(tile==null)continue;
            bool match=tile.Item.Matches(topics.Text,search.Text);
            tile.Visible=match;if(match)found++;
        }
        count.Text=found+" of "+Samples.Length+" examples";
        empty.Visible=found==0;
        list.AutoScrollPosition=Point.Empty;
        list.ResumeLayout();
    }
}

internal sealed class FigureDefaults {
    public static readonly string[] Styles={"Original","Journal","Report","Slides","Grayscale","IEEE","Thesis","LaTeX","Accessible"};
    public int Dpi=300,EditorSize=15;
    public bool Transparent,Vector=true;
    public string Style="Original",AppearanceJson;
    public static string SettingsPath {
        get{return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                "PythonFigures","defaults-v1.txt");}
    }
    public static FigureDefaults Read(string path){
        try{
            if(!File.Exists(path) || new FileInfo(path).Length>512)return new FigureDefaults();
            string[] s=File.ReadAllLines(path);
            int dpi,size;bool clear,svg;
            if(s.Length==5 && Array.IndexOf(Styles,s[0])>=0 && int.TryParse(s[1],out dpi)
                && dpi>=72 && dpi<=600 && bool.TryParse(s[2],out clear) && bool.TryParse(s[3],out svg)
                && int.TryParse(s[4],out size) && size>=9 && size<=36)
                return new FigureDefaults{Style=s[0],Dpi=dpi,Transparent=clear,Vector=svg,EditorSize=size};
        }catch(IOException){}catch(UnauthorizedAccessException){}
        return new FigureDefaults();
    }
    public void Write(string path){
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        string temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
        try{
            File.WriteAllLines(temp,new[]{Style,Dpi.ToString(),Transparent.ToString(),Vector.ToString(),EditorSize.ToString()});
            if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
        }finally{if(File.Exists(temp))File.Delete(temp);}
    }
    public static ComboBox StyleList(){
        var c=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList,AccessibleName="Figure style"};
        c.Items.AddRange(Styles);c.SelectedIndex=0;return c;
    }
}

internal sealed class DefaultsDialog : Form {
    readonly ComboBox style=FigureDefaults.StyleList();
    readonly NumericUpDown dpi=new NumericUpDown{Minimum=72,Maximum=600,Increment=25};
    readonly NumericUpDown size=new NumericUpDown{Minimum=9,Maximum=36};
    readonly CheckBox clear=new CheckBox{Text="Transparent background"};
    readonly CheckBox svg=new CheckBox{Text="Prefer SVG when available"};
    readonly Label details=new Label{ForeColor=Color.FromArgb(0,102,100)};
    public FigureDefaults Value {
        get{return new FigureDefaults{Style=style.Text,Dpi=(int)dpi.Value,EditorSize=(int)size.Value,
                    Transparent=clear.Checked,Vector=svg.Checked};}
    }
    void LoadValues(FigureDefaults d){
        style.SelectedItem=d.Style;dpi.Value=d.Dpi;clear.Checked=d.Transparent;svg.Checked=d.Vector;size.Value=d.EditorSize;
    }
    void Place(Control c,int x,int y,int w,int h=28){
        c.SetBounds(x,y,w,h);Controls.Add(c);
    }
    public readonly CheckBox Portuguese=new CheckBox{Text="Português · menus e comandos (reinicie o Office)",Checked=PFText.Pt};
    public DefaultsDialog(FigureDefaults current){
        Load+=delegate{PFText.Translate(this);};
        Text="Python Figures 1.5.1  /  Defaults";
        Font=new Font("Segoe UI",10);ForeColor=Color.FromArgb(22,54,70);BackColor=Color.FromArgb(241,245,247);
        StartPosition=FormStartPosition.CenterParent;FormBorderStyle=FormBorderStyle.FixedDialog;
        MaximizeBox=MinimizeBox=false;ClientSize=new Size(500,435);
        AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
        Place(new Label{Text="Defaults for new figures",Font=new Font("Segoe UI",15,FontStyle.Bold)},22,16,456,36);
        Place(new Label{Text="Shared by Word, PowerPoint and Excel on this PC. Saved figures keep their own settings."},24,58,454,48);
        Place(new Label{Text="Figure style"},24,116,178); Place(style,220,111,254);
        string[] tips={"Keep the script's own appearance.","Serif text, fine lines and inward ticks.","Larger labels, light grid and open axes.","Bold titles and thicker lines for projection.","Gray tones and varied line patterns for print.","Compact serif text for papers. Check publisher rules.","Larger serif text for long documents.","Computer Modern without external TeX.","Distinct colors and line patterns."};
        style.SelectedIndexChanged+=delegate{details.Text=tips[style.SelectedIndex];};
        Place(details,24,148,452);details.Text=tips[0];
        Place(new Label{Text="Resolution (DPI)"},24,190,180);Place(dpi,220,185,110);
        Place(new Label{Text="Editor text size (px)"},24,232,190);Place(size,220,227,110);
        Place(clear,24,272,445);Place(svg,24,308,445);
        var reset=new Button{Text="Reset",FlatStyle=FlatStyle.Flat,BackColor=Color.White};
        reset.Click+=delegate{LoadValues(new FigureDefaults());};
        var save=new Button{Text="Save defaults",DialogResult=DialogResult.OK,FlatStyle=FlatStyle.Flat,BackColor=Color.FromArgb(0,102,100),ForeColor=Color.White};
        var cancel=new Button{Text="Cancel",DialogResult=DialogResult.Cancel,FlatStyle=FlatStyle.Flat,BackColor=Color.White};
        Place(reset,24,373,100,36);Place(cancel,220,373,104,36);Place(save,336,373,138,36);
        AcceptButton=save;CancelButton=cancel;
        Place(Portuguese,24,339,450,29);
        LoadValues(current);
    }
}
