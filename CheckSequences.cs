using System;
using System.IO;
using System.Linq;
using System.Diagnostics;
using System.Windows.Forms;

class SequenceChecks {
    static readonly string[] actions={"SeqTable","SeqFigure","SeqChart","SeqExhibit"};
    static readonly string[] labels={"Table ","Figura ","Gráfico ","Quadro "};
    static void Require(bool ok,string message){if(!ok)throw new Exception(message);}
    static void Call(object app,string host,string action){
        new ReferenceBook(app,host).InsertNumber(action);
    }
    static void Word(dynamic app,dynamic doc){
        var book=new ReferenceBook(app,"Word");
        dynamic sel=app.Selection;
        for(int i=0;i<4;i++){
            sel.TypeText(labels[i]);
            book.InsertNumber(actions[i]);
            sel.TypeText(" — A\r");
        }
        sel.TypeText("Iguana ");
        dynamic eq=doc.Fields.Add(sel.Range,-1,@"SEQ IguanaEq \* ARABIC",false);
        eq.Update();
        int end=eq.Result.End+1;
        sel.SetRange(end,end);
        sel.TypeText("\rSee ");
        var list=book.Choices();
        Require(list.Count==4,"Word choices");
        foreach(var item in list){book.CiteNumber(item);sel.TypeText(" ");}
        sel.SetRange(0,0);
        foreach(var action in actions){book.InsertNumber(action);sel.TypeText("\r");}
        book.Update();
        string text=doc.Content.Text;
        Require(text.Contains("See 2 2 2 2 ")&&text.Contains("Iguana 1"),text);
        foreach(string s in labels)Require(text.Contains(s+"2 — A"),text);
        sel.SetRange(0,1);
        bool rejected=false;
        try{book.InsertNumber(actions[0]);}catch(Exception){rejected=true;}
        Require(rejected&&text==doc.Content.Text,"Selected text changed");
        Console.WriteLine("Word fields, references, manual labels, Iguana and selection OK");
    }
    static void Slides(dynamic app,dynamic doc){
        dynamic view=app.ActiveWindow.View;
        for(int i=1;i<=3;i++)doc.Slides.Add(i,12);
        view.GotoSlide(2);
        dynamic page=doc.Slides[2];
        for(int i=0;i<4;i++){
            dynamic shape=page.Shapes.AddTextbox(1,30f,30f+i*72f,310f,42f);
            shape.TextFrame.TextRange.Text=labels[i]+"— 2026";
            shape.TextFrame.TextRange.Characters(labels[i].Length+1,0).Select();
            Console.WriteLine("Caret "+app.ActiveWindow.Selection.TextRange.Start+" len "+app.ActiveWindow.Selection.TextRange.Length);
            Call(app,"PowerPoint",actions[i]);
            string text=shape.TextFrame.TextRange.Text;
            Require(text==labels[i]+"1— 2026",text);
        }
        view.GotoSlide(3);
        var book=new ReferenceBook(app,"PowerPoint");
        var list=book.Choices();
        Require(list.Count==4,"PPT choices "+list.Count);
        foreach(var item in list) new ReferenceBook(app,"PowerPoint").CiteNumber(item);
        view.GotoSlide(1);
        foreach(var action in actions)Call(app,"PowerPoint",action);
        for(int i=0;i<4;i++){
            string text=page.Shapes[i+1].TextFrame.TextRange.Text;
            Require(text==labels[i]+"2— 2026",text);
            dynamic range=doc.Slides[3].Shapes[i+1].TextFrame.TextRange;
            Require(range.Text=="2","PPT citation "+range.Text);
            Require(range.Characters(1,1).ActionSettings[1].Action==7,"PPT hyperlink");
        }
        doc.Slides[1].MoveTo(2);
        book.Update();
        Require(doc.Slides[3].Shapes[1].TextFrame.TextRange.Text=="1","Slide move");
        doc.Slides[2].MoveTo(1);
        book.Update();
        Console.WriteLine("PowerPoint caret, four counters, move, references and links OK");
    }
    static void Excel(dynamic app,dynamic doc){
        dynamic sheet=doc.Worksheets[1];
        sheet.Name="Custo d'água";
        sheet.Range["A1"].Formula="=6*7";
        for(int i=0;i<4;i++){
            sheet.Cells[i+4,1].Value2=labels[i];
            sheet.Cells[i+4,2].Select();
            Call(app,"Excel",actions[i]);
            Require(sheet.Cells[i+4,2].Value2==1,"Excel first number");
        }
        var book=new ReferenceBook(app,"Excel");
        var list=book.Choices();
        Require(list.Count==4,"Excel choices "+list.Count);
        for(int i=0;i<4;i++){sheet.Cells[i+4,4].Select();book.CiteNumber(list[i]);}
        dynamic first=doc.Worksheets.Add(sheet);
        for(int i=0;i<4;i++){first.Cells[i+2,1].Select();Call(app,"Excel",actions[i]);}
        for(int i=0;i<4;i++){
            Require(sheet.Cells[i+4,2].Value2==2,"Excel value "+sheet.Cells[i+4,2].Formula);
            Require(sheet.Cells[i+4,4].Value2==2,"Excel link "+sheet.Cells[i+4,4].Formula);
        }
        sheet.Activate();
        sheet.Range["A1"].Select();
        bool rejected=false;
        try{book.InsertNumber(actions[1]);}catch(Exception e){Console.WriteLine(e.Message);rejected=true;}
        Require(rejected && sheet.Range["A1"].Formula=="=6*7","Overwrite protection");
        first.Range["A2"].ClearContents();book.Update();
        Require(sheet.Range["D4"].Value2==1,"Excel removal");
        first.Activate();first.Range["A2"].Select();book.InsertNumber(actions[0]);
        Console.WriteLine("Excel cells, worksheet order, apostrophe, references and existing values OK");
    }
    [STAThread] static int Main(string[] args){
        string[] hosts=args.Length>0?args:new[]{"PowerPoint","Excel","Word"};
        foreach(string host in hosts){
            bool ppt=host=="PowerPoint", word=host=="Word";
            string prog=ppt?"POWERPNT":word?"WINWORD":"EXCEL";
            if(Process.GetProcessesByName(prog).Length!=0){Console.WriteLine("Close "+host+" first.");return 2;}
            dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID(host+".Application"));
            dynamic docs=ppt?app.Presentations:word?app.Documents:app.Workbooks;
            dynamic doc=null;
            try{
                if(docs.Count!=0)throw new Exception("Busy");
                if(ppt)app.Visible=-1;else app.Visible=true;
                doc=docs.Add();
                if(ppt)Slides(app,doc);else if(word)Word(app,doc);else Excel(app,doc);
                string path=Path.Combine(Path.GetTempPath(),"PF-check-"+Guid.NewGuid().ToString("N")+(ppt?".pptx":word?".docx":".xlsx"));
                if(ppt)doc.SaveAs(path,24);else if(word)doc.SaveAs2(path,16,AddToRecentFiles:false);else doc.SaveAs(path,51);
                if(ppt)doc.Close();else doc.Close(false);doc=null;
                doc=docs.Open(path);
                var b=new ReferenceBook(app,host);
                b.Update();
                var items=b.Choices();
                Require(items.Count==8 && items.Count(x=>x.Number=="2")==4,"Saved sequences "+items.Count);
                if(ppt)Require(doc.Slides[3].Shapes[1].TextFrame.TextRange.Text=="2","Saved slide link");
                if(word)Require(doc.Content.Text.Contains("See 2 2 2 2 "),"Saved Word references");
                if(!ppt&&!word)Require(doc.Worksheets["Custo d'água"].Range["D4"].Value2==2,"Saved Excel link");
                Console.WriteLine("Reopen OK "+path);
            }catch(Exception e){Console.WriteLine(e);return 1;}
            finally{
                if(doc!=null){if(ppt){doc.Saved=-1;doc.Close();}else doc.Close(false);}
                if(docs.Count==0)app.Quit();
            }
        }
        return 0;
    }
}
