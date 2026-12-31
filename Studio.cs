using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Threading.Tasks;

partial class Studio : Form {
    readonly string folder;
    readonly ComboBox style=FigureDefaults.StyleList();
    const string OptionsLine="# PythonFigures:1.3|";
    // A comment keeps the original script readable by the earlier editors.
    string SerializeFigure(){
        string script=code.Text;
        if(appearance!=null||script.StartsWith(Look,StringComparison.Ordinal))
            script=Look+(appearance==null?"":Convert.ToBase64String(Encoding.UTF8.GetBytes(appearance)))+"\n"+script;
        if(style.SelectedIndex!=0 || !vector.Checked || script.StartsWith(OptionsLine,StringComparison.Ordinal))
            script=OptionsLine+style.Text+"|"+(vector.Checked?"SVG":"PNG")+"\n"+script;
        return dpi.Value+"\n"+(clear.Checked?"1":"0")+"\n"+script;
    }
    static string ReadScript(string script,FigureDefaults options){
        if(!script.StartsWith(OptionsLine,StringComparison.Ordinal))return ReadLook(script,options);
        int end=script.IndexOf('\n');
        if(end<0)return script;
        var parts=script.Substring(OptionsLine.Length,end-OptionsLine.Length).Split('|');
        if(parts.Length!=2 || Array.IndexOf(FigureDefaults.Styles,parts[0])<0 ||
           (parts[1]!="PNG" && parts[1]!="SVG"))return script;
        options.Style=parts[0];options.Vector=parts[1]=="SVG";
        return ReadLook(script.Substring(end+1),options);
    }
    void ApplyOptions(FigureDefaults d){
        dpi.Value=d.Dpi;clear.Checked=d.Transparent;vector.Checked=d.Vector;
        style.SelectedItem=d.Style;
    }
    static FigureDefaults EditDefaults(IWin32Window owner){
        using(var dialog=new DefaultsDialog(FigureDefaults.Read(FigureDefaults.SettingsPath))){
            if(dialog.ShowDialog(owner)!=DialogResult.OK)return null;
            var values=dialog.Value;
            values.Write(FigureDefaults.SettingsPath);
            if(dialog.Portuguese.Checked)File.WriteAllText(PFText.Flag,"pt");else File.Delete(PFText.Flag);
            return values;
        }
    }
    void BrowseExamples(){
        using(var gallery=new ExampleGallery(Path.Combine(AppDir,"examples"))){
            if(gallery.ShowDialog(this)==DialogResult.OK && Discard()){
                LoadCode(Example(gallery.Selection));
                log.Text="Example loaded. Review the script and press F5 to preview.";
            }
        }
    }
    static readonly string AppDir=AppDomain.CurrentDomain.BaseDirectory;
    readonly ICSharpCode.AvalonEdit.TextEditor code=new ICSharpCode.AvalonEdit.TextEditor {
        FontFamily=new System.Windows.Media.FontFamily("Consolas"),FontSize=15,ShowLineNumbers=true,
        SyntaxHighlighting=ICSharpCode.AvalonEdit.Highlighting.HighlightingManager.Instance.GetDefinition("Python"),
        Background=System.Windows.Media.Brushes.White,Padding=new System.Windows.Thickness(5),
        HorizontalScrollBarVisibility=System.Windows.Controls.ScrollBarVisibility.Auto};
    readonly Panel canvas=new Panel {AutoScroll=true,BackColor=Color.White};
    readonly CheckBox vector=new CheckBox {Text="Insert as SVG",Checked=true,Enabled=false};
    readonly Button exportSvg;
    byte[] svg,pdf;
    readonly Button exportPdf;
    double zoom=1;
    void ScalePreview(double factor){
        zoom=Math.Max(1,Math.Min(8,factor));
        canvas.AutoScrollPosition=Point.Empty;
        picture.Size=new Size((int)(canvas.ClientSize.Width*zoom),(int)(canvas.ClientSize.Height*zoom));
    }
    void ScaleCode(int delta){code.FontSize=delta==0?15:Math.Max(9,Math.Min(36,code.FontSize+delta));}
    readonly PictureBox picture=new PictureBox {SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White};
    readonly TextBox log=new TextBox {Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical,BorderStyle=BorderStyle.None};
    readonly NumericUpDown dpi=new NumericUpDown {Minimum=72, Maximum=600, Value=300, Increment=25};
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
    void LoadCode(string text){code.Text=text;code.Document.UndoStack.ClearAll();dirty=false;code.Focus();}
    void ResetImage(){
        image=svg=pdf=null;exportPdf.Enabled=false;vector.Visible=true;vector.Enabled=exportSvg.Enabled=insert.Enabled=save.Enabled=false;
        if(picture.Image!=null){picture.Image.Dispose();picture.Image=null;}
        log.Text="Press F5 to preview. Only run code you trust. Python runs locally with your account permissions.";
    }
    Studio(string path,string mode,FigureDefaults preferences=null){
        folder=path;
        preferences=preferences ?? FigureDefaults.Read(FigureDefaults.SettingsPath);
        code.FontSize=preferences.EditorSize;
        Text="Python Figures 1.5.1  /  "+(mode=="Replace"?"Edit Figure":mode);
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
        Btn("Gallery",240,14,127,T|L,true).Click+=delegate {TryIO(BrowseExamples);};
        Btn("Defaults",374,14,127).Click+=delegate {TryIO(()=>{
            var d=EditDefaults(this);
            if(d==null)return;
            code.FontSize=d.EditorSize;
            if(mode!="Replace")ApplyOptions(d);
            log.Text=mode=="Replace"?"Defaults saved. The selected figure keeps its own settings.":
                "Defaults saved for new figures. Press F5 to preview changes.";
        });};
        LabelAt("Style",538,55,53,T|R);Add(style,592,55,185,28,T|R);
        LabelAt("DPI",538,17,36,T|R); Add(dpi,577,18,74,27,T|R);Add(clear,671,17,138,28,T|R);
        run=Btn("Run && Preview  ·  F5",817,14,185,T|R,true);
        Btn("Find",18,52,76).Click+=delegate{FindText(false);};
        Btn("Data",240,52,110).Click+=delegate{EditTable(false);};
        Btn("Parameters",18,90,128,T|L,true).Click+=delegate{EditTable(true);};
        Btn("My Figures",154,90,118).Click+=delegate{TryIO(OpenModel);};
        Btn("Save to Library",280,90,147).Click+=delegate{TryIO(SaveModel);};
        Btn("Replace",435,90,83).Click+=delegate{FindText(true);};
        Btn("Appearance",538,90,132,T|R,true).Click+=delegate{TryIO(EditAppearance);};
        Btn("History",677,90,90,T|R).Click+=delegate{TryIO(Revisions);};
        Btn("Format code",774,90,116,T|R).Click+=delegate{TryIO(FormatCode);};
        var theme=Btn("Dark code",897,90,105,T|R);
        theme.Click+=delegate{ToggleTheme(theme);};
        Btn("Copy Code",115,52,116).Click+=delegate {TryIO(()=>CopyText(code.Text));};
        Btn("A−",360,52,46).Click+=delegate {ScaleCode(-2);};
        Btn("100%",410,52,58).Click+=delegate {ScaleCode(0);};
        Btn("A+",472,52,46).Click+=delegate {ScaleCode(2);};
        Btn("−",842,52,46,T|R).Click+=delegate {ScalePreview(zoom/1.4);};
        Btn("Fit",892,52,60,T|R).Click+=delegate {ScalePreview(1);};
        Btn("+",956,52,46,T|R).Click+=delegate {ScalePreview(zoom*1.4);};
        code.Options.ConvertTabsToSpaces=true;
        code.Options.IndentationSize=4;
        code.Options.EnableHyperlinks=false;
        code.Options.EnableEmailHyperlinks=false;
        code.TextArea.IndentationStrategy=new PythonIndent();
        code.PreviewKeyDown+=(s,e)=>{
            if((System.Windows.Input.Keyboard.Modifiers & System.Windows.Input.ModifierKeys.Control)!=0 &&
               (e.Key==System.Windows.Input.Key.F||e.Key==System.Windows.Input.Key.H)){
                e.Handled=true;if(active==null)FindText(e.Key==System.Windows.Input.Key.H);
            }
            if(e.Key==System.Windows.Input.Key.F1){e.Handled=true;TryIO(OpenHelp);}
            if(e.Key==System.Windows.Input.Key.F5){e.Handled=true;if(active==null)run.PerformClick();}
        };
        code.PreviewMouseWheel+=(s,e)=>{
            if((System.Windows.Input.Keyboard.Modifiers & System.Windows.Input.ModifierKeys.Control)!=0){
                e.Handled=true;ScaleCode(e.Delta>0?2:-2);
            }
        };
        var host=new System.Windows.Forms.Integration.ElementHost {Child=code};
        var split=new SplitContainer{BackColor=BackColor,SplitterWidth=12};
        Add(split,18,132,984,341,LR|T|B);
        split.Panel1MinSize=240;split.Panel2MinSize=220;split.SplitterDistance=500;
        split.Panel1.Controls.Add(host);split.Panel2.Controls.Add(canvas);
        host.Dock=canvas.Dock=DockStyle.Fill;
        split.Paint+=(s,e)=>{
            Rectangle bar=split.SplitterRectangle;
            using(var pen=new Pen(Color.Silver,3))
                e.Graphics.DrawLine(pen,bar.Left+bar.Width/2,bar.Height/2-23,bar.Left+bar.Width/2,bar.Height/2+23);
        };
        canvas.Controls.Add(picture);
        canvas.SizeChanged+=delegate {ScalePreview(zoom);};
        ScalePreview(1);
        Add(log,18,488,984,80,LR|B);
        Add(vector,18,588,180,30,L|B);
        exportPdf=Btn("Save PDF",312,586,115,R|B);
        exportPdf.Click+=delegate {
            using(var d=new SaveFileDialog{Filter="PDF document|*.pdf",FileName="figure.pdf"}){
                if(d.ShowDialog()==DialogResult.OK)TryIO(()=>File.WriteAllBytes(d.FileName,pdf));
            }
        };
        Btn("Help · F1",200,586,103,R|B).Click+=delegate {TryIO(OpenHelp);};
        exportSvg=Btn("Save SVG",436,586,120,R|B);
        exportSvg.Click+=delegate {
            using(var d=new SaveFileDialog{Filter="SVG image|*.svg",FileName="figure.svg"}){
                if(d.ShowDialog()==DialogResult.OK)TryIO(()=>File.WriteAllBytes(d.FileName,svg));
            }
        };
        save=Btn("Save PNG",567,586,120,R|B);
        save.Click+=delegate {
            using(var d=new SaveFileDialog{Filter="PNG image|*.png",FileName="figure.png"}){
                if(d.ShowDialog()==DialogResult.OK)TryIO(()=>File.WriteAllBytes(d.FileName,image));
            }
        };
        var close=Btn("Cancel",698,586,110,R|B);close.Click+=delegate {Close();};
        insert=Btn(mode=="Replace"?"Update Figure":"Insert Figure",817,586,185,R|B,true);
        insert.Click+=delegate {TryIO(()=>{
            string saved=SerializeFigure();
            File.WriteAllText(Path.Combine(folder,"figure.txt"),saved);
            File.WriteAllBytes(Path.Combine(folder,"figure.png"),image);
            // Older standalone 1.1 add-ins can share the updated native editor.
            File.WriteAllText(Path.Combine(folder,"width"),"120");
            if(svg!=null && vector.Checked)File.WriteAllBytes(Path.Combine(folder,"figure.svg"),svg);
            try{RevisionStore.Commit(original,saved);}catch(Exception ex){MessageBox.Show("History unavailable. "+ex.Message);}
            DialogResult=DialogResult.OK;
        });};
        style.SelectedIndexChanged+=delegate {ResetImage();};
        code.TextChanged+=delegate {dirty=true;ResetImage();};
        clear.CheckedChanged+=delegate {ResetImage();};dpi.ValueChanged+=delegate {ResetImage();};
        run.Click+=async delegate {if(active!=null){Stop();return;}await Generate();};
        KeyPreview=true;
        KeyDown+=(s,e)=>{
            if(e.KeyCode==Keys.F1){e.SuppressKeyPress=true;TryIO(OpenHelp);}
            if(e.KeyCode==Keys.F5){e.SuppressKeyPress=true;if(active==null)run.PerformClick();}};
        FormClosing+=(s,e)=>{if(active!=null){Stop();e.Cancel=true;}else if(DialogResult!=DialogResult.OK && !Discard())e.Cancel=true;};
        Load+=delegate{PFText.Translate(this);};
        ConfigureTools();
        ResetImage();
        if(mode=="Replace"){
            string data=Path.Combine(folder,"figure.txt");
            if(File.Exists(data)){
                original=File.ReadAllText(data);Restore(original);
            }else{
                log.Text="No embedded Python found. Open a .py file or paste code, then press F5 and Update Figure to embed it.";
            }
        }else{
            ApplyOptions(preferences);
            if(mode=="Data"){
                LoadCode("");
                Shown+=delegate{
                    string file=Path.Combine(folder,"selection.tsv");
                    EditTable(false,File.Exists(file)?file:null);
                };
            }else if(mode=="Library")Restore(File.ReadAllText(Path.Combine(folder,"model.txt")));
            else LoadCode(Example(mode));
        }
        Shown+=delegate {code.Focus();if(mode!="Replace")code.SelectAll();};
    }
    internal static string PythonPath(){return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                   "PythonFigures","python313","python.exe");}
    internal static string Decode(string text,FigureDefaults options){
        var fields=text.Split(new[]{'\n'},3);
        int resolution;
        if(fields.Length!=3 || !int.TryParse(fields[0],out resolution) || resolution<72 || resolution>600 ||
           (fields[1]!="0" && fields[1]!="1") || fields[2].Contains("\0"))
            throw new InvalidDataException("Invalid embedded Python figure.");
        options.Dpi=resolution;options.Transparent=fields[1]=="1";
        return ReadScript(fields[2],options);
    }
    void Restore(string text){
        var options=new FigureDefaults();
        string script=Decode(text,options);
        appearance=options.AppearanceJson;
        ApplyOptions(options);
        LoadCode(script);
        log.Text="Review the embedded code before pressing F5. Only run code you trust.";
    }
    static void OpenHelp(){
        string path=Path.Combine(AppDir,"Help.html");
        if(!File.Exists(path))throw new FileNotFoundException("Help.html is missing. Install the current package or run PrepareEditor.cmd again.");
        Process.Start(new ProcessStartInfo(path){UseShellExecute=true});
    }
    void TryIO(Action action){try{action();}catch(Exception ex){log.Text=ex.Message;}}
    void Stop(){try{if(!active.HasExited)active.Kill();}catch(InvalidOperationException){}}
    async Task Generate(){
        ResetImage();
        string job=Path.Combine(folder,Guid.NewGuid().ToString("N"));
        string python=PythonPath();
        try{
            Directory.CreateDirectory(job);
            if(appearance!=null)File.WriteAllText(Path.Combine(job,"appearance.json"),appearance);
            File.WriteAllText(Path.Combine(job,"source.py"),code.Text);
            var args=" -I -X utf8 \""+Path.Combine(AppDir,"render.py")+"\" "+dpi.Value+(clear.Checked?" yes":" no")+" "+style.Text.ToLowerInvariant();
            var info=new ProcessStartInfo(python,args){UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=job,
                RedirectStandardError=true,RedirectStandardOutput=true,StandardErrorEncoding=Encoding.UTF8,
                StandardOutputEncoding=Encoding.UTF8};
            log.Text="Rendering locally…";run.Text="Stop";
            code.IsReadOnly=true;style.Enabled=dpi.Enabled=clear.Enabled=false;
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
                string svgPath=Path.Combine(job,"result.svg");
                if(File.Exists(svgPath))svg=File.ReadAllBytes(svgPath);
                string pdfPath=Path.Combine(job,"result.pdf");
                if(File.Exists(pdfPath))pdf=File.ReadAllBytes(pdfPath);
                ScalePreview(1);
                log.Text=picture.Image.Width+" × "+picture.Image.Height+(svg==null?" px  ·  PNG only":" px  ·  SVG available")+"  ·  The document includes code and embedded data. Remove secrets before sharing.\r\n"+output+error;
            }
        }catch(Exception ex){
            log.Text=ex.Message.Replace("\r\n","\n").Replace("\n","\r\n");
            log.SelectionStart=log.TextLength;log.ScrollToCaret();ShowErrorLine(ex.Message);
        }finally{
            active=null;run.Text=PFText.Get("Run && Preview  ·  F5");code.IsReadOnly=false;style.Enabled=dpi.Enabled=clear.Enabled=true;
            foreach(Control item in Controls)if(item is Button)item.Enabled=true;
            vector.Visible=image==null || svg!=null;
            exportPdf.Enabled=pdf!=null;
            vector.Enabled=exportSvg.Enabled=svg!=null;
            insert.Enabled=save.Enabled=image!=null;
        }
    }
    static void CopyText(string text){
        if(string.IsNullOrEmpty(text))throw new InvalidDataException("No Python code to copy.");
        Clipboard.SetDataObject(text,true,5,100);
    }
    internal static int CopySource(string path){
        string file=Path.Combine(path,"figure.txt");
        if(!File.Exists(file))throw new InvalidDataException("The selected picture has no embedded Python code.");
        var fields=File.ReadAllText(file).Split(new[]{'\n'},3);
        if(fields.Length!=3)throw new InvalidDataException("Invalid embedded Python figure.");
        CopyText(ReadScript(fields[2],new FigureDefaults()));
        return 0;
    }
    [STAThread] static int Main(string[] args){
        Application.EnableVisualStyles();
        try{
            if((args.Length==4 || args.Length==5) && args[0]=="--office"){
                OfficeCommand.PresentationName=args.Length==5?args[4]:null;
                OfficeCommand.Run(args[1],int.Parse(args[2]),args[3]);return 0;
            }
            if(args.Length==1 && args[0]=="--diagnostics"){using(var d=new DiagnosticsDialog())d.ShowDialog();return 0;}
            if(args.Length==1 && args[0]=="--defaults"){EditDefaults(null);return 0;}
            if(args.Length!=2)return 2;
            string mode=args[1];
            if(mode=="Copy")return CopySource(args[0]);
            if(mode=="Gallery"){
                using(var gallery=new ExampleGallery(Path.Combine(AppDir,"examples"))){
                    if(gallery.ShowDialog()!=DialogResult.OK)return 1;
                    mode=gallery.Selection;
                }
            }else if(mode=="Library"){
                using(var library=new FigureLibrary()){
                    if(library.ShowDialog()!=DialogResult.OK)return 1;
                    File.WriteAllText(Path.Combine(args[0],"model.txt"),library.Selection);
                }
            }else if(mode!="Data" && mode!="Matplotlib" && mode!="Schemdraw" && mode!="Replace")return 2;
            using(var editor=new Studio(args[0],mode))return editor.ShowDialog()==DialogResult.OK?0:1;}
        catch(Exception ex){MessageBox.Show(ex.Message,"Python Figures");return 1;}
    }
}
