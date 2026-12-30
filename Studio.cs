using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Threading.Tasks;

partial class Studio : Form {
    readonly string folder;
    static readonly string AppDir=AppDomain.CurrentDomain.BaseDirectory;
    readonly RichTextBox code=new RichTextBox {Font=new Font("Consolas",11),AcceptsTab=true,WordWrap=false,
        DetectUrls=false,BorderStyle=BorderStyle.None,BackColor=Color.FromArgb(22,38,52),ForeColor=Color.WhiteSmoke};
    readonly PictureBox picture=new PictureBox {SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White};
    readonly TextBox log=new TextBox {Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical,BorderStyle=BorderStyle.None};
    readonly NumericUpDown dpi=new NumericUpDown {Minimum=72, Maximum=600, Value=300, Increment=25};
    readonly NumericUpDown width=new NumericUpDown {Minimum=1,Maximum=40,Value=12,DecimalPlaces=1,Increment=0.5m};
    readonly CheckBox clear=new CheckBox {Text="Transparent"};
    readonly Button run,save,insert;
    Process active;
    byte[] image;
    bool dirty;
    const AnchorStyles LR=AnchorStyles.Left|AnchorStyles.Right;
    const AnchorStyles T=AnchorStyles.Top,B=AnchorStyles.Bottom,L=AnchorStyles.Left,R=AnchorStyles.Right;
    static readonly Color Accent=Color.FromArgb(0,102,100);
    void Add(Control c,int x,int y,int w,int h,AnchorStyles anchor=T|L){
        c.SetBounds(x,y,w,h);Controls.Add(c);c.Anchor=anchor;
    }
    void LabelAt(string text,int x,int y,int w,AnchorStyles anchor=T|L){
        Add(new Label{Text=text,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft},x,y,w,27,anchor);
    }
    Button Btn(string text,int x,int y,int w,AnchorStyles anchor=T|L,bool primary=false){
        var b=new Button{Text=text,FlatStyle=FlatStyle.Flat,BackColor=primary?Accent:Color.White,
            ForeColor=primary?Color.White:ForeColor};
        b.FlatAppearance.BorderColor=primary?Accent:Color.Silver;
        Add(b,x,y,w,34,anchor);return b;
    }
    string Example(string name){return File.ReadAllText(Path.Combine(AppDir,"examples",name+".py"));}
    bool Discard(){return !dirty || MessageBox.Show(this,"Discard unsaved Python changes?","Python Figures",
        MessageBoxButtons.YesNo,MessageBoxIcon.Question)==DialogResult.Yes;}
    void LoadCode(string text){code.Text=text;code.ClearUndo();dirty=false;code.Focus();}
    void ResetImage(){
        image=null;insert.Enabled=save.Enabled=false;
        if(picture.Image!=null){picture.Image.Dispose();picture.Image=null;}
        log.Text="Press F5 to preview. Only run code you trust. Python runs locally with your account permissions.";
    }
    Studio(string path,string mode){
        folder=path;
        Text="Python Figures  /  "+mode;
        Font=new Font("Segoe UI",10);ForeColor=Color.FromArgb(22,54,70);
        BackColor=Color.FromArgb(241,245,247);
        ClientSize=new Size(1020,640);MinimumSize=new Size(1010,530);StartPosition=FormStartPosition.CenterScreen;
        AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
        Btn("Open .py",18,14,95).Click+=delegate {
            using(var d=new OpenFileDialog{Filter="Python files|*.py|All files|*.*"}){
                if(d.ShowDialog()==DialogResult.OK && Discard())TryIO(()=>LoadCode(File.ReadAllText(d.FileName)));
            }
        };
        Btn("Save .py",120,14,95).Click+=delegate {
            using(var d=new SaveFileDialog{Filter="Python files|*.py",FileName="figure.py"}){
                if(d.ShowDialog()==DialogResult.OK)TryIO(()=>{File.WriteAllText(d.FileName,code.Text);dirty=false;});
            }
        };
        Btn("Matplotlib",246,14,110).Click+=delegate {if(Discard())LoadCode(Example("Matplotlib"));};
        Btn("Schemdraw",363,14,120).Click+=delegate {if(Discard())LoadCode(Example("Schemdraw"));};
        LabelAt("DPI",538,17,36,T|R); Add(dpi,577,18,74,27,T|R);Add(clear,671,17,138,28,T|R);
        run=Btn("Run && Preview  ·  F5",817,14,185,T|R,true);
        LabelAt("PYTHON",18,57,200);LabelAt("PNG PREVIEW",538,57,230,T|R);
        Add(code,18,90,500,383,LR|T|B);
        Add(picture,538,90,464,383,T|R|B);
        Add(log,18,488,984,80,LR|B);
        LabelAt("Width (cm)",18,591,95,L|B);Add(width,116,592,76,28,L|B);
        if(mode=="Replace"){width.Visible=false;Controls[Controls.Count-2].Text="Width kept";}
        save=Btn("Save PNG",567,586,120,R|B);
        save.Click+=delegate {
            using(var d=new SaveFileDialog{Filter="PNG image|*.png",FileName="figure.png"}){
                if(d.ShowDialog()==DialogResult.OK)TryIO(()=>File.WriteAllBytes(d.FileName,image));
            }
        };
        var close=Btn("Cancel",698,586,110,R|B);close.Click+=delegate {Close();};
        insert=Btn(mode=="Replace"?"Update Figure":"Insert PNG",817,586,185,R|B,true);
        insert.Click+=delegate {TryIO(()=>{
            File.WriteAllText(Path.Combine(folder,"figure.txt"),dpi.Value+"\n"+(clear.Checked?"1":"0")+"\n"+code.Text);
            File.WriteAllBytes(Path.Combine(folder,"figure.png"),image);
            File.WriteAllText(Path.Combine(folder,"width"),((int)(width.Value*10)).ToString());
            DialogResult=DialogResult.OK;
        });};
        code.TextChanged+=delegate {dirty=true;ResetImage();};
        clear.CheckedChanged+=delegate {ResetImage();};dpi.ValueChanged+=delegate {ResetImage();};
        run.Click+=async delegate {if(active!=null){Stop();return;}await Generate();};
        KeyPreview=true;
        KeyDown+=(s,e)=>{if(e.KeyCode==Keys.F5){e.SuppressKeyPress=true;if(active==null)run.PerformClick();}};
        FormClosing+=(s,e)=>{if(active!=null){Stop();e.Cancel=true;}else if(DialogResult!=DialogResult.OK && !Discard())e.Cancel=true;};
        if(mode=="Replace"){
            string data=Path.Combine(folder,"figure.txt");
            if(File.Exists(data)){
                var fields=File.ReadAllText(data).Split(new[]{'\n'},3);
                int resolution;
                if(fields.Length!=3 || !int.TryParse(fields[0],out resolution) || resolution<72 || resolution>600 ||
                   (fields[1]!="0" && fields[1]!="1") || fields[2].Contains("\0"))
                    throw new InvalidDataException("Invalid embedded Python figure.");
                dpi.Value=resolution;
                clear.Checked=fields[1]=="1";
                LoadCode(fields[2]);
                log.Text="Review the embedded code before pressing F5. Only run code you trust.";
            }else{
                log.Text="No embedded Python found. Open a .py file or paste code, then press F5 and Update Figure to embed it.";
            }
        }else LoadCode(Example(mode=="Schemdraw"?"Schemdraw":"Matplotlib"));
        Shown+=delegate {code.Focus();if(mode!="Replace")code.SelectAll();};
    }
    void TryIO(Action action){try{action();}catch(Exception ex){log.Text=ex.Message;}}
    void Stop(){try{if(!active.HasExited)active.Kill();}catch(InvalidOperationException){}}
    async Task Generate(){
        ResetImage();
        string job=Path.Combine(folder,Guid.NewGuid().ToString("N"));
        string python=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                   "PythonFigures","python313","python.exe");
        try{
            Directory.CreateDirectory(job);
            File.WriteAllText(Path.Combine(job,"source.py"),code.Text);
            var args=" -I -X utf8 \""+Path.Combine(AppDir,"render.py")+"\" "+dpi.Value+(clear.Checked?" yes":" no");
            var info=new ProcessStartInfo(python,args){UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=job,
                RedirectStandardError=true,RedirectStandardOutput=true,StandardErrorEncoding=Encoding.UTF8,
                StandardOutputEncoding=Encoding.UTF8};
            log.Text="Rendering locally…";run.Text="Stop";
            code.ReadOnly=true;dpi.Enabled=clear.Enabled=false;
            foreach(Control item in Controls)if(item is Button && item!=run)item.Enabled=false;
            using(var p=Process.Start(info)){
                active=p;
                var stderr=p.StandardError.ReadToEndAsync();var stdout=p.StandardOutput.ReadToEndAsync();
                if(!await Task.Run(()=>p.WaitForExit(120000))){Stop();throw new Exception("Rendering timed out after 120 seconds.");}
                var error=await stderr;var output=await stdout;
                if(p.ExitCode!=0)throw new Exception(error.Length==0?"Rendering stopped.":error);
                byte[] result=File.ReadAllBytes(Path.Combine(job,"result.png"));
                using(var ms=new MemoryStream(result))
                using(var bmp=Image.FromStream(ms))picture.Image=new Bitmap(bmp);
                image=result;
                log.Text=picture.Image.Width+" × "+picture.Image.Height+" px  ·  The document will include your Python code. Remove secrets before sharing.\r\n"+output+error;
            }
        }catch(Exception ex){
            log.Text=ex.Message.Replace("\r\n","\n").Replace("\n","\r\n");
            log.SelectionStart=log.TextLength;log.ScrollToCaret();
        }finally{
            active=null;run.Text="Run && Preview  ·  F5";code.ReadOnly=false;dpi.Enabled=clear.Enabled=true;
            foreach(Control item in Controls)if(item is Button)item.Enabled=true;
            insert.Enabled=save.Enabled=image!=null;
        }
    }
    [STAThread] static int Main(string[] args){
        if(args.Length!=2)return 2;
        Application.EnableVisualStyles();
        try{using(var editor=new Studio(args[0],args[1]))return editor.ShowDialog()==DialogResult.OK?0:1;}
        catch(InvalidDataException ex){MessageBox.Show(ex.Message,"Python Figures");return 1;}
    }
}
