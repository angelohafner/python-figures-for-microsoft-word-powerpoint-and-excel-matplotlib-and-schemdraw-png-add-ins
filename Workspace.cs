using System;
using System.Collections.Generic;
using System.Drawing;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;

class ToolWindow : Form {
    protected static Color Ink=Color.FromArgb(22,54,70),Teal=Color.FromArgb(0,102,100);
    public ToolWindow(string title,int w,int h){
        Text="Python Figures 1.5.1   /   "+title;
        Load+=delegate{PFText.Translate(this);};
        Font=new Font("Segoe UI",10);ForeColor=Ink;BackColor=Color.FromArgb(241,245,247);
        StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;
        FormBorderStyle=FormBorderStyle.FixedDialog;
        AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
        ClientSize=new Size(w,h);
    }
    protected T Place<T>(T c,int x,int y,int w,int h=30) where T:Control{
        c.SetBounds(x,y,w,h);Controls.Add(c);return c;
    }
    protected Label Note(string s,int x,int y,int w,int h=28){
        return Place(new Label{Text=s,TextAlign=ContentAlignment.MiddleLeft},x,y,w,h);
    }
    protected Button ActionButton(string s,int x,int y,int w,Action action,bool primary=false){
        var b=Place(new Button{Text=s,BackColor=primary?Teal:Color.White,ForeColor=primary?Color.White:Ink,
            FlatStyle=FlatStyle.Flat},x,y,w,35);
        b.FlatAppearance.BorderColor=primary?Teal:Color.Silver;
        b.Click+=delegate{try{action();}catch(Exception ex){MessageBox.Show(this,ex.Message,Text);}};
        return b;
    }
    protected void CancelAt(int x,int y){
        CancelButton=ActionButton("Cancel",x,y,85,()=>Close());
    }
    public static string Ask(IWin32Window owner,string title,string prompt,string initial,string[] choices=null){
        using(var d=new ToolWindow(title,445,165)){
            d.Note(prompt,18,12,410);
            Control input;
            if(choices==null)input=d.Place(new TextBox{Text=initial,MaxLength=160},18,50,405);
            else{
                var c=d.Place(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList},18,50,405);
                c.Items.AddRange(choices);c.SelectedIndex=0;input=c;
            }
            d.CancelAt(214,105);
            d.AcceptButton=d.ActionButton("OK",310,105,113,()=>{if(input.Text.Trim().Length>0)d.DialogResult=DialogResult.OK;},true);
            return d.ShowDialog(owner)==DialogResult.OK?input.Text.Trim():null;
        }
    }
}

sealed class TableWindow : ToolWindow {
    readonly DataGridView grid=new DataGridView{BackgroundColor=Color.White,BorderStyle=BorderStyle.None,
        AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.None,RowHeadersWidth=55,
        SelectionMode=DataGridViewSelectionMode.CellSelect,AllowUserToResizeRows=false};
    readonly bool parameters;
    readonly string source;
    public string Result;
    public bool Preview;
    // Only the packaged helper reads literals and values. No evaluation of user code.
    internal static T Tool<T>(object request){
        var json=new JavaScriptSerializer();
        string input=Convert.ToBase64String(Encoding.UTF8.GetBytes(json.Serialize(request)));
        string helper=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"figure_tools.py");
        var info=new ProcessStartInfo(Studio.PythonPath()," -I -B -X utf8 \""+helper+"\""){
            UseShellExecute=false,CreateNoWindow=true,RedirectStandardInput=true,
            RedirectStandardOutput=true,RedirectStandardError=true,
            StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
        using(var p=Process.Start(info)){
            var err=p.StandardError.ReadToEndAsync();var output=p.StandardOutput.ReadToEndAsync();
            p.StandardInput.Write(input);p.StandardInput.Close();
            if(!p.WaitForExit(20000)){p.Kill();throw new Exception("Reading the data timed out.");}
            if(p.ExitCode!=0)throw new InvalidDataException(err.Result.Trim());
            return json.Deserialize<T>(output.Result);
        }
    }
    public TableWindow(string code,bool paramsOnly,string selection=null) :
        base(paramsOnly?"Parameters":"Data",paramsOnly?570:805,492){
        parameters=paramsOnly;source=code;
        grid.RowTemplate.Height=27;
        grid.AllowUserToAddRows=grid.AllowUserToDeleteRows=grid.AllowUserToOrderColumns=!parameters;
        grid.RowPostPaint+=(s,e)=>TextRenderer.DrawText(e.Graphics,(e.RowIndex+1).ToString(),Font,
            new Rectangle(e.RowBounds.Left,e.RowBounds.Top,46,e.RowBounds.Height),Ink,TextFormatFlags.Right|TextFormatFlags.VerticalCenter);
        if(parameters){
            Note("Edit values of numeric assignments. Apply changes updates the script.",18,8,535,44);
            Place(grid,18,58,534,300);
            foreach(string name in new[]{"Variable","Value","Description / unit","Line"})grid.Columns.Add(name,name);
            int[] widths={105,100,185,59};
            foreach(DataGridViewColumn c in grid.Columns){c.Width=widths[c.Index];c.ReadOnly=c.Index!=1;}
            grid.Columns[1].DefaultCellStyle.BackColor=Color.FromArgb(225,248,244);
            var items=Tool<string[][]>(new{op="params",code=source});
            foreach(var row in items)grid.Rows.Add(row);
            if(items.Length==0)throw new InvalidOperationException("No simple numeric assignments found. Try R = 1000  # Resistance [Ω] on its own line at the top level.");
            grid.CurrentCell=grid[1,0];
            Note("Example: 100e-6 means 100 microfarads when the unit is F.\nApply + preview runs the script. Only run code you trust.",18,369,535,55);
            CancelAt(85,437);
            ActionButton("Apply changes",180,437,160,()=>Apply(false));
            ActionButton("Apply + preview",350,437,202,()=>Apply(true),true);
        }else{
            ActionButton("Import CSV / Excel",18,15,180,Import,true);
            ActionButton("Paste table",205,15,130,Paste);
            ActionButton("+ Column",342,15,110,()=>AddColumn());
            ActionButton("− Column",459,15,115,()=>{if(grid.ColumnCount>2 && grid.CurrentCell!=null)grid.Columns.RemoveAt(grid.CurrentCell.ColumnIndex);});
            ActionButton("Remove row",581,15,145,()=>{if(grid.CurrentRow!=null&&!grid.CurrentRow.IsNewRow)grid.Rows.Remove(grid.CurrentRow);});
            Note("Use row 1 for headings. Drag the X column to the left. Plot columns replaces the script.",18,60,770);
            Place(grid,18,93,769,266);
            string[][] rows=selection!=null?Tool<string[][]>(new{op="import",path=selection,index=0}):Tool<string[][]>(new{op="table",code=source});
            Fill(rows);
            Note("Apply DATA updates the list. DATA[0] contains the headings and DATA[1:] contains the rows.\nAnyone receiving the picture can recover the values. Remove sensitive data.",18,369,775,55);
            CancelAt(339,437);
            ActionButton("Apply DATA",435,437,150,()=>Apply(false));
            ActionButton("Plot columns",595,437,192,()=>Apply(true),true);
        }
    }
    void AddColumn(){
        if(grid.Columns.Count>=32)throw new InvalidOperationException("32 columns maximum.");
        grid.Columns.Add(Guid.NewGuid().ToString(), "Column "+(grid.Columns.Count+1));
        grid.Columns[grid.Columns.Count-1].Width=155;
    }
    void Fill(string[][] rows){
        if(rows.Length>1000 || rows.Any(r=>r.Length>32))throw new InvalidOperationException("Use at most 1,000 rows by 32 columns.");
        grid.Columns.Clear();
        int count=rows.Length==0?2:Math.Max(2,rows.Max(r=>r.Length));
        while(grid.Columns.Count<count)AddColumn();
        if(rows.Length==0)rows=new[]{new[]{"X","Y"},new[]{"0","0"},new[]{"1","1"}};
        foreach(var row in rows)grid.Rows.Add(row);
        grid.Rows[0].DefaultCellStyle.BackColor=Color.FromArgb(225,248,244);
    }
    void Paste(){
        string text=Clipboard.GetText();
        if(text.Length==0 || text.Length>250000)throw new Exception("Copy a small table from Excel first.");
        Fill(text.Replace("\r","").TrimEnd('\n').Split('\n').Select(s=>s.Split('\t')).ToArray());
    }
    void Import(){
        using(var d=new OpenFileDialog{Filter="CSV, TSV or Excel|*.csv;*.tsv;*.xlsx;*.xlsm"}){
            if(d.ShowDialog(this)!=DialogResult.OK)return;
            string path=d.FileName;
            int index=0;
            if(Path.GetExtension(path).StartsWith(".xls",StringComparison.OrdinalIgnoreCase)){
                var names=Tool<string[]>(new{op="import",path=path,index=-1});
                if(names.Length>1){
                    string choice=Ask(this,"Worksheet","Choose a worksheet","",names);
                    if(choice==null)return;
                    index=Array.IndexOf(names,choice);
                }
            }
            Fill(Tool<string[][]>(new{op="import",path=path,index=index}));
        }
    }
    void Apply(bool primary){
        grid.EndEdit();
        var rows=grid.Rows.Cast<DataGridViewRow>().Where(r=>!r.IsNewRow)
            .Select(r=>r.Cells.Cast<DataGridViewCell>().OrderBy(c=>c.OwningColumn.DisplayIndex).Select(c=>Convert.ToString(c.Value)).ToArray()).ToArray();
        if(parameters){
            Result=Tool<string>(new{op="apply",code=source,values=rows.Select(row=>row[1]).ToArray()});
            Preview=primary;
        }else{
            if(primary && source.Length>0 && MessageBox.Show(this,"Replace this script with a column plot? You can undo this change with Ctrl+Z.","Plot columns",MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
            Result=Tool<string>(new{op=primary||String.IsNullOrWhiteSpace(source)?"plot":"embed",code=source,rows=rows});
        }
        DialogResult=DialogResult.OK;
    }
}

partial class Studio {
    async void EditTable(bool parameters,string selection=null){
        try{
            using(var table=new TableWindow(code.Text,parameters,selection)){
                if(parameters && Width>table.Width+300){
                    table.StartPosition=FormStartPosition.Manual;
                    table.Location=new Point(Left+12,Top+Math.Max(0,(Height-table.Height)/2));
                }
                if(table.ShowDialog(this)!=DialogResult.OK)return;
                if(code.Text!=table.Result)code.Document.Replace(0,code.Text.Length,table.Result);
                if(table.Preview)await Generate();
            }
        }catch(Exception ex){MessageBox.Show(this,ex.Message,"Python Figures");}
    }
    void FindText(bool replace){
        using(var d=new FindDialog(code,replace))d.ShowDialog(this);
        code.Focus();
    }
    void ShowErrorLine(string message){
        var matches=Regex.Matches(message,@"source\.py"", line (\d+)");
        if(matches.Count==0)return;
        int number=int.Parse(matches[matches.Count-1].Groups[1].Value);
        if(number<1||number>code.Document.LineCount)return;
        var line=code.Document.GetLineByNumber(number);
        code.ScrollToLine(number);code.Select(line.Offset,line.Length);code.Focus();
    }
}
class FindDialog : ToolWindow {
    readonly ICSharpCode.AvalonEdit.TextEditor editor;
    readonly TextBox query=new TextBox(),replacement=new TextBox();
    public FindDialog(ICSharpCode.AvalonEdit.TextEditor text,bool replace):base("Find and replace",500,205){
        editor=text;
        Note("Find",15,15,90);Place(query,112,15,365);
        Note("Replace",15,57,90);Place(replacement,112,57,365);
        Note("Exact text, case sensitive. Search wraps at the end.",15,96,460);
        query.Text=text.SelectedText;
        AcceptButton=ActionButton("Find next",15,140,115,()=>Next(),true);
        ActionButton("Replace",140,140,110,()=>{
            if(query.Text.Length>0 && editor.SelectedText==query.Text)editor.SelectedText=replacement.Text;
            Next();
        });
        ActionButton("Replace all",260,140,120,()=>{
            if(query.Text.Length>0 && editor.Text.Contains(query.Text)){
                string result=editor.Text.Replace(query.Text,replacement.Text);
                editor.Document.Replace(0,editor.Text.Length,result);
                Close();
            }
        });
        CancelAt(390,140);
        if(replace && query.Text.Length>0)Shown+=delegate{replacement.Focus();};
    }
    void Next(){
        if(query.Text.Length==0)return;
        int i=editor.Text.IndexOf(query.Text,editor.SelectionStart+editor.SelectionLength,StringComparison.Ordinal);
        if(i<0)i=editor.Text.IndexOf(query.Text,StringComparison.Ordinal);
        if(i<0)MessageBox.Show(this,"No match found.");
        else{
            editor.Select(i,query.Text.Length);editor.ScrollToLine(editor.Document.GetLineByOffset(i).LineNumber);
            StartPosition=FormStartPosition.Manual;if(Owner!=null)Location=new Point(Owner.Right-Width,Owner.Top+35);
        }
    }
}

class PythonIndent : ICSharpCode.AvalonEdit.Indentation.DefaultIndentationStrategy {
    public override void IndentLine(ICSharpCode.AvalonEdit.Document.TextDocument document,ICSharpCode.AvalonEdit.Document.DocumentLine line){
        base.IndentLine(document,line);
        if(line.PreviousLine!=null && document.GetText(line.PreviousLine).TrimEnd().EndsWith(":"))
            document.Insert(line.Offset,"    ");
    }
}

sealed class NightContrast : ICSharpCode.AvalonEdit.Rendering.DocumentColorizingTransformer {
    protected override void ColorizeLine(ICSharpCode.AvalonEdit.Document.DocumentLine line){
        if(line.Length==0)return;
        ChangeLinePart(line.Offset,line.EndOffset,element=>{
            var brush=element.TextRunProperties.ForegroundBrush as System.Windows.Media.SolidColorBrush;
            if(brush==null)return;
            var c=brush.Color;
            if(c.R+c.G+c.B>510)return;
            var bright=new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(
                (byte)(141+c.R*0.44),(byte)(157+c.G*0.38),(byte)(160+c.B*0.37)));
            bright.Freeze();
            element.TextRunProperties.SetForegroundBrush(bright);
        });
    }
}
partial class Studio {
    readonly NightContrast contrast=new NightContrast();
    void ToggleTheme(Button button){
        var view=code.TextArea.TextView;
        bool night=!view.LineTransformers.Contains(contrast);
        if(night)view.LineTransformers.Add(contrast);else view.LineTransformers.Remove(contrast);
        code.Background=night?new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(20,34,48)):System.Windows.Media.Brushes.White;
        code.Foreground=night?System.Windows.Media.Brushes.WhiteSmoke:System.Windows.Media.Brushes.Black;
        code.LineNumbersForeground=night?System.Windows.Media.Brushes.LightSteelBlue:System.Windows.Media.Brushes.Gray;
        view.Redraw();button.Text=night?"Light code":"Dark code";
    }
    void FormatCode(){
        string result=TableWindow.Tool<string>(new{op="format",code=code.Text});
        if(result!=code.Text)code.Document.Replace(0,code.Text.Length,result);
    }
}
