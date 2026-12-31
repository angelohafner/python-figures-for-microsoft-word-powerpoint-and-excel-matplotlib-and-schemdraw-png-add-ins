using System;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Only the number belongs to the add-in. The author owns the surrounding text.
internal sealed class SequenceItem {
    public string Kind, Number, Location, Context="", Id;
    public dynamic Field, Page, Shape, Cell;
    public int Order, Offset;
    public double Top, Left;
    public FigureEntry Legacy;
    public override string ToString(){
        return ReferenceBook.DisplayKind(Kind)+" "+Number+"    ·    "+Location+
            (String.IsNullOrWhiteSpace(Context)?"":"    ·    "+Context);
    }
}

internal sealed class PickSequence : ToolWindow {
    readonly ListBox items=new ListBox{IntegralHeight=false,HorizontalScrollbar=true};
    readonly TextBox find=new TextBox();
    readonly List<SequenceItem> all;
    public SequenceItem Choice{get{return items.SelectedItem as SequenceItem;}}
    public PickSequence(List<SequenceItem> choices):base("Cross-reference",670,386){
        all=choices;
        Note(PFText.Pt?"Buscar":"Search",20,16,82);
        Place(find,105,17,543);Place(items,20,59,628,218);
        Note(PFText.Pt?"A referência insere só o número.":"The reference inserts only the number.",20,281,625);
        CancelAt(370,326);
        var ok=ActionButton("Insert reference",465,326,183,()=>{
            if(Choice!=null)DialogResult=DialogResult.OK;
        },true);
        AcceptButton=ok;
        find.TextChanged+=delegate{Filter();ok.Enabled=items.Items.Count!=0;};
        items.DoubleClick+=delegate{ok.PerformClick();};
        Filter();
    }
    void Filter(){
        items.Items.Clear();
        foreach(var entry in all)
            if((entry.ToString()+" "+entry.Kind).IndexOf(find.Text.Trim(),StringComparison.CurrentCultureIgnoreCase)>=0)
                items.Items.Add(entry);
        if(items.Items.Count>0)items.SelectedIndex=0;
    }
}

internal sealed partial class ReferenceBook {
    // Fixed identifiers keep documents compatible across the two ribbon languages.
    static readonly string[] Commands={"SeqTable","SeqFigure","SeqChart","SeqExhibit"};
    static readonly string[] Kinds={"Tabela","Figura","Gráfico","Quadro"};
    static readonly Regex SequenceCode=new Regex(@"^SEQ\s+""?(Tabela|Figura|Gráfico|Quadro)""?(?:\s|$)",RegexOptions.IgnoreCase);
    static readonly Regex ExcelCode=new Regex(@"^=([1-9]\d*)\+N\(""PFSEQ:(TABLE|FIGURE|CHART|EXHIBIT)""\)$",RegexOptions.IgnoreCase);
    const string TagName="PFSEQ151";
    readonly List<SequenceItem> numbers=new List<SequenceItem>();
    readonly List<SequenceItem> citations=new List<SequenceItem>();
    internal static string DisplayKind(string kind){
        int pos=Array.IndexOf(Kinds,kind);
        return pos<0?kind:PFText.Get(Commands[pos].Substring(3));
    }
    static string Key(string kind){return Commands[Array.IndexOf(Kinds,kind)].Substring(3).ToUpperInvariant();}
    static string FromKey(string key){
        return Kinds.FirstOrDefault(k=>String.Equals(Key(k),key,StringComparison.OrdinalIgnoreCase));
    }
    static Exception Error(string en,string pt){return new InvalidOperationException(PFText.Pt?pt:en);}
    static string Summary(string text){
        string s=Regex.Replace(text??"",@"[\s\x00-\x1F]+"," ").Trim();
        return s.Length>90?s.Substring(0,89)+"…":s;
    }
    internal void InsertNumber(string command){
        int index=Array.IndexOf(Commands,command);
        if(index<0)throw new ArgumentException("Unknown sequence.");
        string kind=Kinds[index];
        if(Word){
            dynamic r=Cursor();
            App.UndoRecord.StartCustomRecord(DisplayKind(kind));
            try{
                dynamic field=Doc.Fields.Add(r,-1,"SEQ "+kind+@" \* ARABIC",false);
                field.Update();
                int end=field.Result.End+1;
                App.Selection.SetRange(end,end);
            }finally{App.UndoRecord.EndCustomRecord();}
            return;
        }
        if(Slides)PutSlideNumber(kind,null,"1");
        else WriteCell(ExcelFormula(kind,"1"));
        Update();
    }
    internal List<SequenceItem> Choices(){
        if(!Word)return numbers.ToList();
        var result=new List<SequenceItem>();
        foreach(dynamic field in Doc.Fields){
            if((int)field.Type!=12)continue; // wdFieldSequence
            string code=((string)field.Code.Text).Trim();
            var match=SequenceCode.Match(code);
            if(!match.Success || Regex.IsMatch(code,@"\\[ch]\b",RegexOptions.IgnoreCase))continue;
            string kind=Kinds.First(k=>String.Equals(k,match.Groups[1].Value,StringComparison.OrdinalIgnoreCase));
            dynamic range=field.Result;
            result.Add(new SequenceItem{Kind=kind,Field=field,Number=range.Text,
                Location="p. "+range.Information[3],Context=Summary((string)range.Paragraphs[1].Range.Text)});
        }
        return result;
    }
    internal void CiteNumber(SequenceItem entry){
        if(entry.Legacy!=null){InsertRef(entry.Legacy,2,true);return;}
        if(Word){
            dynamic r=Cursor();
            dynamic field=entry.Field;
            int start=field.Code.Start-1, end=field.Result.End+1;
            if(r.Start>start && r.Start<end)throw Error("Move the cursor outside the number.","Mova o cursor para fora do número.");
            dynamic range=Doc.Range(start,end);
            string name=null;
            foreach(dynamic bm in range.Bookmarks){
                string key=bm.Name;
                if(Regex.IsMatch(key,@"^PFs[0-9a-f]{16}$")&&bm.Range.Start==start && bm.Range.End==end){name=key;break;}
            }
            App.UndoRecord.StartCustomRecord(PFText.Get("Cross-reference"));
            try{
                if(name==null){name="PFs"+NewId();Doc.Bookmarks.Add(name,range);}
                dynamic reference=Doc.Fields.Add(r,-1,"REF "+name+@" \h",false);
                reference.Update();
                int after=reference.Result.End+1;
                App.Selection.SetRange(after,after);
            }finally{App.UndoRecord.EndCustomRecord();}
        }else if(Slides){
            PutSlideNumber(null,entry,entry.Number);
        }else{
            string address="'"+((string)entry.Page.Name).Replace("'","''")+"'!"+entry.Cell.Address;
            WriteCell("=IF(ISNUMBER("+address+"),"+address+",NA())");
        }
    }

    void ReadNumbers(){
        numbers.Clear();citations.Clear();
        foreach(var f in Figures.Where(f=>f.Spec!=null)){
            numbers.Add(new SequenceItem{Kind=f.Spec.Prefix,Legacy=f,Page=f.Page,Order=f.PageNo,
                Top=f.Pic.Top,Left=f.Pic.Left,Location=f.Location,Context=f.Spec.Caption});
        }
        int order=0;
        foreach(dynamic page in Slides?Doc.Slides:Doc.Worksheets){
            order++;
            if(Slides)ReadSlide(page,order);else ReadSheet(page,order);
        }
        var sorted=numbers.OrderBy(x=>x.Order).ThenBy(x=>x.Top).ThenBy(x=>x.Left).ToArray();
        numbers.Clear();numbers.AddRange(sorted);
        var counts=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
        foreach(var entry in numbers){
            int n;counts.TryGetValue(entry.Kind,out n);counts[entry.Kind]=++n;
            entry.Number=n.ToString(CultureInfo.InvariantCulture);
            if(entry.Legacy!=null){
                if(entry.Legacy.Spec.Scheme==1)entry.Number=Roman(n);
                entry.Legacy.Number=entry.Number;
            }
        }
    }
    void WriteNumbers(){
        var ids=new Dictionary<string,SequenceItem>();
        foreach(var entry in numbers){
            if(entry.Legacy!=null)continue;
            if(Slides){
                if(ids.ContainsKey(entry.Id))entry.Id=NewId();
                ids.Add(entry.Id,entry);
                WriteSlideNumber(entry,entry.Number,null);
            }else{
                string formula=ExcelFormula(entry.Kind,entry.Number);
                string current=entry.Cell.Formula as string;
                if(current!=formula && current!=null && ExcelCode.IsMatch(current))entry.Cell.Formula=formula;
            }
        }
        foreach(var cite in citations){
            SequenceItem target;
            if(ids.TryGetValue(cite.Id,out target))WriteSlideNumber(cite,target.Number,target);
            else{
                WriteSlideNumber(cite,"?",null);
                notices.Add(PFText.Pt?"Há uma referência sem destino.":"A number reference has no target.");
            }
        }
    }

    // A tag identifies one numeric span. Replacing just that span preserves the author's formatting.
    void PutSlideNumber(string kind,SequenceItem target,string value){
        dynamic page=Page(),selection=App.ActiveWindow.Selection;
        dynamic box=null;
        int offset=0;
        if((int)selection.Type==3){
            dynamic caret=selection.TextRange;
            if(caret.Length!=0)throw Error("Place the caret without selecting text.","Posicione o cursor sem selecionar texto.");
            box=selection.ShapeRange.Item(1);
            string alt=Alt(box);
            if(box.HasTextFrame==0 || box.HasTable!=0 || !String.IsNullOrEmpty((string)box.Tags[TagName]) ||
               alt.StartsWith(Caption)||alt.StartsWith(Cite)||alt==Index)
                throw Error("Use a separate text box for each number.","Use uma caixa de texto separada para cada número.");
            offset=caret.Start-1;
            string current=box.TextFrame.TextRange.Text;
            if(offset<0||offset>current.Length||(offset>0 && Char.IsDigit(current[offset-1]))||
                (offset<current.Length && Char.IsDigit(current[offset])))
                throw Error("Leave a space next to other digits.","Deixe um espaço entre o campo e outros algarismos.");
            caret.InsertAfter(value);
        }else{
            int count=(numbers.Count(x=>x.Order==page.SlideIndex)+citations.Count(x=>x.Order==page.SlideIndex));
            float top=28f+32f*count;
            float height=Math.Max(80f,(float)Doc.PageSetup.SlideHeight);
            float left=28f+76f*(int)(top/(height-36f));
            top=top%(height-36f);
            box=Box(page,left,top,65f);
            box.TextFrame.TextRange.Text=value;
        }
        var item=new SequenceItem{Shape=box,Page=page,Id=target==null?NewId():target.Id,Kind=kind,Offset=offset,Number=value};
        Remember(item,value);
        if(target!=null)WriteSlideNumber(item,value,target);
        if((int)selection.Type!=3)box.Select();
    }
    static void Remember(SequenceItem item,string value){
        string mark=(item.Kind==null?"REF":Key(item.Kind))+"|"+item.Id+"|"+item.Offset+"|"+value+"|"+item.Page.SlideID+"|"+item.Shape.Id;
        if(!String.Equals((string)item.Shape.Tags[TagName],mark,StringComparison.OrdinalIgnoreCase))
            item.Shape.Tags.Add(TagName,mark);
    }
    void ReadSlide(dynamic page,int order){
        foreach(dynamic box in page.Shapes){
            string mark=box.Tags[TagName];
            if(String.IsNullOrEmpty(mark)||box.HasTextFrame==0)continue;
            var parts=mark.Split('|');
            int offset;
            if(parts.Length!=6 || !Token.IsMatch(parts[1].ToLowerInvariant()) ||
               !Int32.TryParse(parts[2],out offset) || !Regex.IsMatch(parts[3],@"^(\d+|\?)$"))continue;
            string kind=FromKey(parts[0]);
            if(kind==null && parts[0]!="REF")continue;
            string text=box.TextFrame.TextRange.Text;
            if(offset<0 || offset>text.Length-parts[3].Length || text.Substring(offset,parts[3].Length)!=parts[3] ||
               (offset>0 && Char.IsDigit(text[offset-1])) ||
               (offset+parts[3].Length<text.Length && Char.IsDigit(text[offset+parts[3].Length]))){
                var matches=Regex.Matches(text,@"(?<!\d)"+Regex.Escape(parts[3])+@"(?!\d)");
                if(matches.Count!=1){
                    notices.Add((PFText.Pt?"Confira o número na caixa ":"Check the number in text box ")+box.Name+" · slide "+order);
                    continue;
                }
                offset=matches[0].Index;
            }
            var item=new SequenceItem{Kind=kind,Page=page,Order=order,Shape=box,Offset=offset,Top=box.Top,Left=box.Left,
                Number=parts[3],Id=parts[1].ToLowerInvariant(),Location="Slide "+order,Context=Summary(text)};
            if(kind!=null){
                // A duplicate slide or shape inherits the source tag. Preserve links to the original.
                bool original=parts[4]==page.SlideID.ToString()&&parts[5]==box.Id.ToString();
                if(original){
                    var copy=numbers.FirstOrDefault(x=>x.Id==item.Id);
                    if(copy!=null)copy.Id=NewId();
                }
                numbers.Add(item);
            }else citations.Add(item);
        }
    }
    void WriteSlideNumber(SequenceItem item,string value,SequenceItem target){
        dynamic box=item.Shape;
        string mark=box.Tags[TagName];
        string previous=mark.Split('|')[3];
        dynamic text=box.TextFrame.TextRange;
        if(previous!=value)text.Characters(item.Offset+1,previous.Length).Text=value;
        Remember(item,value);
        if(item.Kind!=null)return;
        dynamic link=box.TextFrame.TextRange.Characters(item.Offset+1,value.Length).ActionSettings[1];
        if(target==null){link.Action=0;return;}
        link.Action=7;link.Hyperlink.Address="";
        link.Hyperlink.SubAddress=target.Page.SlideID+","+target.Page.SlideIndex+","+target.Page.Name;
    }

    // Excel's N("...") is zero. It marks only formulas created by these commands,
    // without changing the numeric result or relying on regional function names.
    static string ExcelFormula(string kind,string number){return "="+number+"+N(\"PFSEQ:"+Key(kind)+"\")";}
    void WriteCell(string formula){
        dynamic sheet=App.ActiveSheet;
        if(App.ActiveWindow.SelectedSheets.Count!=1 || (int)sheet.Type!=-4167)
            throw Error("Select one worksheet.","Selecione uma só planilha.");
        dynamic cell=App.ActiveCell;
        bool single=false;
        try{single=App.Selection.CountLarge==1 && App.Selection.Address==cell.Address;}
        catch(COMException){}catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException){}
        if(!single || (bool)cell.MergeCells||cell.Value2!=null || (bool)cell.HasFormula || (string)cell.NumberFormat=="@" || cell.ListObject!=null)
            throw Error("Select a blank unmerged cell outside an Excel table, in General format.",
                "Escolha uma célula vazia sem mesclagem, fora de uma tabela do Excel, com formato Geral.");
        if(sheet.ProtectContents && cell.Locked)throw Error("The cell is locked.","A célula está protegida.");
        cell.Formula=formula;
        if((string)cell.NumberFormat!="General")cell.NumberFormat="0";
    }
    void ReadSheet(dynamic sheet,int order){
        dynamic formulas;
        try{formulas=sheet.UsedRange.SpecialCells(-4123,1);} // Numeric formulas only
        catch(COMException ex){if(ex.ErrorCode!=unchecked((int)0x800A03EC))throw;return;}
        foreach(dynamic area in formulas.Areas){
            object raw=area.Formula;
            var block=raw as object[,];
            if(block==null)ReadCell(sheet,order,area,1,1,raw as string);
            else for(int row=1;row<=block.GetLength(0);row++)
                for(int col=1;col<=block.GetLength(1);col++)ReadCell(sheet,order,area,row,col,block[row,col] as string);
        }
    }
    void ReadCell(dynamic sheet,int order,dynamic area,int row,int col,string formula){
        if(formula==null || formula.IndexOf("PFSEQ:",StringComparison.OrdinalIgnoreCase)<0)return;
        var match=ExcelCode.Match(formula);
        if(!match.Success)return;
        dynamic cell=area.Cells[row,col];
        var entry=new SequenceItem{Kind=FromKey(match.Groups[2].Value),Order=order,Page=sheet,Cell=cell,
            Location=sheet.Name+"!"+cell.Address[false,false],Top=cell.Top,Left=cell.Left};
        if(cell.Column>1)entry.Context=Summary((string)cell.Offset[0,-1].Text);
        numbers.Add(entry);
    }
}
