using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Web.Script.Serialization;

internal class CaptionSpec {
    public string Key="fig:", Caption="", Prefix="Figura", Separator=" – ";
    public bool Above, Include=true, Keep=true;
    public int Align=1, Scheme=0;
    public void Validate(bool word){
        if(Key==null || !Regex.IsMatch(Key,@"^[\p{L}][\p{L}\d:_-]{0,62}$"))
            throw new ArgumentException("Use a unique ID such as fig:capacitor (letters, numbers, colon, underscore or hyphen).");
        if(Prefix==null || !Regex.IsMatch(Prefix,@"^\p{L}[\p{L}\d]{0,29}$"))
            throw new ArgumentException("Use one word for the prefix, starting with a letter.");
        if(String.IsNullOrWhiteSpace(Caption)||Caption.Length>350||Caption.Any(Char.IsControl))
            throw new ArgumentException("Enter a caption with up to 350 characters on one line.");
        if(Separator==null || Separator.Length>8 || Separator.Any(Char.IsControl) ||
           Scheme<0 || Scheme>(word?3:1) || Align<0 || Align>2)throw new ArgumentException("Invalid caption settings.");
    }
    public string Encode(){return Convert.ToBase64String(Encoding.UTF8.GetBytes(new JavaScriptSerializer().Serialize(this)));}
    public static CaptionSpec Decode(string data,bool word){
        if(data.Length>8192)throw new InvalidDataException("Invalid caption.");
        var result=new JavaScriptSerializer().Deserialize<CaptionSpec>(Encoding.UTF8.GetString(Convert.FromBase64String(data)));
        result.Validate(word);return result;
    }
}
internal class FigureEntry {
    public dynamic Pic, Page, Label;
    public int PageNo, Position;
    public string Id, Location, Number="";
    public CaptionSpec Spec;
    public string Title{get{return Spec==null?"":Spec.Prefix+" "+Number;}}
    public string Full{get{return Spec==null?"":Title+Spec.Separator+Spec.Caption;}}
    public string Source{
        get{
            string title=Pic.Title;
            if(title==null || !title.StartsWith("PythonFigures:v1:",StringComparison.Ordinal))return null;
            return Encoding.UTF8.GetString(Convert.FromBase64String(title.Substring(17)));
        }
    }
    public override string ToString(){return Location+"   ·   "+(Spec==null?"—":Spec.Key+"   ·   "+Full);}
}
internal sealed partial class ReferenceBook {
    internal readonly dynamic App,Doc;
    public readonly bool Word,Slides;
    public readonly List<FigureEntry> Figures=new List<FigureEntry>();
    readonly List<object> links=new List<object>();
    readonly List<object> labels=new List<object>();
    readonly List<string> notices=new List<string>();
    public string Notice{get{return String.Join("\n",notices.Distinct().Take(8));}}
    const string Caption="PFC15:", Cite="PFR15:", Index="PFList15";
    static readonly Regex Mark=new Regex(@" ?\[PF:([0-9a-f]{16})\]$");
    static readonly Regex Token=new Regex(@"^[0-9a-f]{16}$");
    static string NewId(){return Guid.NewGuid().ToString("N").Substring(0,16);}
    static string Alt(dynamic obj){return (string)obj.AlternativeText??"";}
    static void MarkPic(dynamic pic,string id){
        pic.AlternativeText=Mark.Replace((string)Alt(pic),"").TrimEnd()+" [PF:"+id+"]";
    }
    public ReferenceBook(object app,string host){
        App=app;Word=host=="Word";Slides=host=="PowerPoint";
        if(Word){
            Doc=App.ActiveDocument;
            if(App.Selection.Range.StoryType!=1)throw new Exception("Use the main document body.");
        }else if(Slides)Doc=App.ActivePresentation;
        else Doc=App.ActiveWorkbook;
        if(Doc==null)throw new Exception("Open a document first.");
        Scan();
    }
    public void Scan(){
        Figures.Clear();labels.Clear();links.Clear();notices.Clear();
        if(Word){
            foreach(dynamic pic in Doc.InlineShapes){
                int type=pic.Type;
                if(type!=3&&type!=4&&type!=17&&type!=18)continue;
                Add(pic,null,0,"p. "+pic.Range.Information[3]);
            }
        }else{
            int pageNo=0;
            foreach(dynamic page in Slides?Doc.Slides:Doc.Worksheets){
                pageNo++;
                foreach(dynamic shape in page.Shapes){
                    int type=shape.Type;
                    if(type==13||type==11||type==28||type==29)Add(shape,page,pageNo,Slides?"Slide "+pageNo:(string)page.Name);
                    else if(type==17 || type==1){
                        string info=Alt(shape);
                        if(info.StartsWith(Caption))labels.Add(shape);
                        if(info.StartsWith(Cite)||info==Index)links.Add(shape);
                    }
                }
            }
            var order=Figures.OrderBy(x=>x.PageNo).ThenBy(x=>(float)x.Pic.Top).ThenBy(x=>(float)x.Pic.Left).ToArray();
            Figures.Clear();Figures.AddRange(order);
        }
        var groups=Figures.Where(f=>f.Id!=null).GroupBy(f=>f.Id).ToList();
        foreach(var group in groups){
            string id=group.Key;
            FigureEntry owner=group.First();
            if(Word){
                if(!Doc.Bookmarks.Exists("PFc"+id)){foreach(var x in group)x.Id=null;continue;}
                dynamic range=Doc.Bookmarks["PFc"+id].Range;
                int at=range.Start;
                owner=group.OrderBy(f=>Math.Abs(f.Position-at)).First();
                owner.Spec=CaptionSpec.Decode((string)Doc.Variables["PFv"+id].Value,true);
                owner.Number=Doc.Bookmarks["PFn"+id].Range.Text;
                if(Doc.Bookmarks.Exists("PFt"+id))owner.Spec.Caption=Doc.Bookmarks["PFt"+id].Range.Text;
            }else{
                string start=Caption+id+":";
                var candidates=labels.Where(l=>Alt(l).StartsWith(start)).ToList();
                if(candidates.Count==0){foreach(var x in group)x.Id=null;continue;}
                dynamic box=candidates.First();
                owner=group.Where(f=>Object.ReferenceEquals((object)f.Page,(object)box.Parent)).OrderBy(f=>Math.Abs((float)f.Pic.Left-(float)box.Left)+Math.Abs((float)f.Pic.Top-(float)box.Top)).FirstOrDefault()??owner;
                owner.Label=box;
                owner.Spec=CaptionSpec.Decode(((string)Alt(box)).Substring(start.Length),false);
            }
            foreach(var x in group)if(x!=owner)x.Id=null;
        }
        if(!Word){
            var counts=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
            foreach(var f in Figures.Where(f=>f.Spec!=null)){
                string prefix=f.Spec.Prefix;
                int count;counts.TryGetValue(prefix,out count);counts[prefix]=++count;
                f.Number=f.Spec.Scheme==1?Roman(count):count.ToString();
            }
        }
    }
    void Add(dynamic shape,dynamic page,int pageNo,string where){
        var match=Mark.Match((string)Alt(shape));
        var f=new FigureEntry{Pic=shape,Page=page,PageNo=pageNo,Location=where,Id=match.Success?match.Groups[1].Value:null};
        f.Position=Word?(int)shape.Range.Start:(int)shape.Id;
        Figures.Add(f);
    }
    static string Roman(int n){
        int[] vals={1000,900,500,400,100,90,50,40,10,9,5,4,1};
        string[] symbols={"M","CM","D","CD","C","XC","L","XL","X","IX","V","IV","I"};
        var b=new StringBuilder();
        for(int i=0;i<vals.Length;i++)while(n>=vals[i]){b.Append(symbols[i]);n-=vals[i];}
        return b.ToString();
    }
    dynamic Page(){return Slides?App.ActiveWindow.View.Slide:App.ActiveSheet;}
    public FigureEntry Selected(){
        if(Word && App.Selection.InlineShapes.Count==1){
            int start=App.Selection.InlineShapes[1].Range.Start;
            return Figures.FirstOrDefault(f=>f.Position==start);
        }
        if(!Word)try{
            dynamic sel=Slides?App.ActiveWindow.Selection:App.Selection;
            if(sel.ShapeRange.Count==1){
                int id=sel.ShapeRange.Item(1).Id;
                dynamic page=Page();
                return Figures.FirstOrDefault(f=>f.Position==id && (Slides?f.Page.SlideID==page.SlideID:f.Page.Name==page.Name));
            }
        }catch(COMException){}
        throw new Exception("Select one picture first. In Word use In Line with Text.");
    }
    public void Locate(FigureEntry f){
        if(Word)f.Pic.Range.Select();
        else{
            if(Slides)App.ActiveWindow.View.GotoSlide(f.Page.SlideIndex);else f.Page.Activate();
            f.Pic.Select();
        }
    }
    public void Duplicate(FigureEntry f){
        Locate(f);
        if(Word){
            dynamic range=f.Pic.Range.Paragraphs[1].Range;
            if(f.Spec!=null&&!f.Spec.Above)range=Doc.Bookmarks["PFc"+f.Id].Range.Paragraphs[1].Range;
            int pos=range.End-1;
            Doc.Range(pos,pos).InsertAfter("\r");
            dynamic dest=Doc.Range(pos+1,pos+1);
            dest.FormattedText=f.Pic.Range.FormattedText;
            dynamic copy=Doc.Range(pos+1,pos+2).InlineShapes[1];
            copy.AlternativeText=Mark.Replace((string)Alt(copy),"").TrimEnd();
            copy.Range.Select();
        }else{
            dynamic copy=Slides?f.Pic.Duplicate().Item(1):f.Pic.Duplicate();
            copy.AlternativeText=Mark.Replace((string)Alt(copy),"").TrimEnd();copy.Select();
        }
    }
    public void SetCaption(FigureEntry f,CaptionSpec s){
        if(f==null)throw new Exception("Select a supported picture.");
        s.Validate(Word);
        if(Figures.Any(x=>x!=f && x.Spec!=null && String.Equals(x.Spec.Key,s.Key,StringComparison.OrdinalIgnoreCase)))
            throw new Exception("That ID is already in use. Choose another name.");
        bool fresh=f.Spec==null;
        if(fresh)f.Id=NewId();
        if(Word)WriteWord(f,s,fresh);
        else{
            if(fresh)f.Label=Box(f.Page,0,0,240);
            f.Label.AlternativeText=Caption+f.Id+":"+s.Encode();
        }
        MarkPic(f.Pic,f.Id);f.Spec=s;
        Update();
    }
    public void Update(){
        Scan();
        if(Word){UpdateWord();Scan();return;}
        foreach(var f in Figures.Where(x=>x.Spec!=null)){
            dynamic b=f.Label,p=f.Pic;
            b.Width=Math.Max(85f,(float)p.Width);
            SetText(b,f.Full,f.Spec.Align);
            b.Left=p.Left;
            b.Top=Math.Max(0f,f.Spec.Above?(float)p.Top-(float)b.Height-3:(float)p.Top+(float)p.Height+3);
        }
        foreach(dynamic b in links){
            string meta=Alt(b);
            if(meta==Index){SetText(b,Listing(),0);continue;}
            string[] parts=meta.Substring(Cite.Length).Split(':');
            int style;
            if(parts.Length!=3||!Token.IsMatch(parts[0])||!Int32.TryParse(parts[1],out style))continue;
            var f=Figures.FirstOrDefault(x=>x.Id==parts[0]);
            if(f==null){
                SetText(b,"[Missing figure]",0);Unlink(b);
                notices.Add("A reference has no target. Check the missing picture or its caption.");continue;
            }
            DrawLink(b,f,style,parts[2]=="1");
        }
        if(labels.Count>Figures.Count(x=>x.Spec!=null))notices.Add("There is a detached or copied caption. Number each copy separately and remove unused captions.");
    }
    public void InsertRef(FigureEntry f,int format,bool hyperlink){
        if(f==null||f.Spec==null)throw new Exception("Number a picture before citing it.");
        if(Word){CiteWord(f,format,hyperlink);return;}
        dynamic page=Page();
        float left=Slides?28f:(float)App.ActiveCell.Left;
        float top=Slides?22f+27f*(int)links.Count(l=>((dynamic)l).Parent.SlideID==page.SlideID):(float)App.ActiveCell.Top;
        dynamic b=Box(page,left,top,format==3||format==4?370f:165f);
        b.AlternativeText=Cite+f.Id+":"+format+":"+(hyperlink?"1":"0");
        DrawLink(b,f,format,hyperlink);
        links.Add(b);b.Select();
    }
    string Listing(){return String.Join("\r",Figures.Where(x=>x.Spec!=null&&x.Spec.Include).Select(x=>x.Full+"    ·    "+x.Location));}
    public void InsertList(){
        if(!Figures.Any(f=>f.Spec!=null&&f.Spec.Include))throw new Exception("No captions marked for the list.");
        if(Word){ListWord();return;}
        dynamic b=Box(Page(),Slides?28f:(float)App.ActiveCell.Left,Slides?55f:(float)App.ActiveCell.Top,Slides?(float)Doc.PageSetup.SlideWidth-56f:460f);
        b.AlternativeText=Index;SetText(b,Listing(),0);links.Add(b);b.Select();
    }
    dynamic Box(dynamic page,float x,float y,float w){
        dynamic box=page.Shapes.AddTextbox(1,x,y,w,25f);
        box.Fill.Visible=0;box.Line.Visible=0;
        return box;
    }
    static void SetText(dynamic b,string text,int align){
        dynamic tf=b.TextFrame2;
        tf.WordWrap=-1;
        tf.TextRange.Text=text;
        tf.TextRange.ParagraphFormat.Alignment=align+1;
        tf.AutoSize=1;
    }
    void Unlink(dynamic box){
        if(Slides)box.ActionSettings[1].Action=0;
        else try{box.Hyperlink.Delete();}catch(COMException){}
    }
    void DrawLink(dynamic b,FigureEntry f,int format,bool hyperlink){
        string[] texts={f.Title,"Fig. "+f.Number,f.Number,f.Full,f.Spec.Caption,f.Location};
        if(format<0||format>=texts.Length)return;
        SetText(b,texts[format],0);
        if(!hyperlink)return;
        if(Slides){
            dynamic action=b.ActionSettings[1];
            action.Action=7;
            action.Hyperlink.Address="";
            action.Hyperlink.SubAddress=f.Page.SlideID+","+f.Page.SlideIndex+","+f.Page.Name;
        }else{
            string address="'"+((string)f.Page.Name).Replace("'","''")+"'!"+f.Pic.TopLeftCell.Address;
            b.Parent.Hyperlinks.Add(b,"",address);
        }
    }
}
internal sealed partial class ReferenceBook {
    // The label ID can change. All bookmark names use the stable picture token.
    void WriteWord(FigureEntry f,CaptionSpec s,bool fresh){
        dynamic image=f.Pic.Range;
        if((bool)image.Information[12])throw new Exception("For a numbered picture, use a separate paragraph outside a table.");
        dynamic para=image.Paragraphs[1].Range;
        if(para.InlineShapes.Count!=1 || para.End-para.Start!=2)
            throw new Exception("Place the inline picture alone in a paragraph.");
        int pos;
        bool move=!fresh && f.Spec.Above!=s.Above;
        if(!fresh){
            dynamic old=Doc.Bookmarks["PFc"+f.Id].Range;
            dynamic line=old.Paragraphs[1].Range;
            string after=Doc.Range(old.End,line.End-1).Text??"";
            if(old.Start!=line.Start || after.Trim().Length>0 || line.InlineShapes.Count!=0)
                throw new Exception("The caption shares a paragraph with other text. Give it its own paragraph first.");
            pos=old.Start;
            foreach(string tag in new[]{"PFc","PFn","PFl","PFt"})
                if(Doc.Bookmarks.Exists(tag+f.Id))Doc.Bookmarks[tag+f.Id].Delete();
            if(move)line.Delete();else Doc.Range(pos,line.End-1).Delete();
        }else pos=0;
        if(fresh||move){
            int start=f.Pic.Range.Start;
            if(s.Above){pos=start;Doc.Range(pos,pos).InsertBefore("\r");}
            else{pos=start+2;Doc.Range(start+1,start+1).InsertAfter("\r");}
        }
        string pattern=s.Scheme>=2?"@"+(s.Scheme==2?".":"-")+"#":"#";
        string content=s.Prefix+" "+pattern+s.Separator+s.Caption;
        Doc.Range(pos,pos).InsertAfter(content);
        dynamic cap=Doc.Range(pos,pos+content.Length);
        cap.Style=-35; // wdStyleCaption
        cap.ParagraphFormat.Alignment=s.Align;
        cap.ParagraphFormat.KeepWithNext=s.Keep && s.Above?-1:0;
        f.Pic.Range.ParagraphFormat.KeepWithNext=s.Keep && !s.Above?-1:0;
        int num=pos+s.Prefix.Length+1;
        string seq="SEQ "+s.Prefix+" \\* "+(s.Scheme==1?"ROMAN":"ARABIC")+(s.Scheme>=2?" \\s 1":"");
        int place=num+pattern.Length-1;
        dynamic field=Doc.Fields.Add(Doc.Range(place,place+1),-1,seq,false);
        field.Update();
        if(s.Scheme>=2){
            dynamic chapter=Doc.Fields.Add(Doc.Range(num,num+1),-1,@"STYLEREF 1 \s",false);
            chapter.Update();
        }
        int end=field.Result.End+1;
        int text=end+s.Separator.Length;
        int last=text+s.Caption.Length;
        if(s.Include){
            dynamic tc=Doc.Fields.Add(Doc.Range(last,last),-1,TC((string)Doc.Range(pos,last).Text),false);
            tc.Update();
        }
        Doc.Bookmarks.Add("PFn"+f.Id,Doc.Range(num,end));
        Doc.Bookmarks.Add("PFl"+f.Id,Doc.Range(pos,end));
        Doc.Bookmarks.Add("PFt"+f.Id,Doc.Range(text,last));
        Doc.Bookmarks.Add("PFc"+f.Id,Doc.Range(pos,last));
        if(fresh)Doc.Variables.Add("PFv"+f.Id,s.Encode());
        else Doc.Variables["PFv"+f.Id].Value=s.Encode();
    }
    static string TC(string text){
        return "TC \""+text.Replace('"','’').Replace('\\','/').Replace("\r"," ")+"\" \\f P";
    }
    void UpdateWord(){
        foreach(var f in Figures.Where(x=>x.Spec!=null)){
            dynamic seq=Doc.Bookmarks["PFn"+f.Id].Range;
            foreach(dynamic field in seq.Fields){
                string cmd=((string)field.Code.Text).TrimStart();
                if(cmd.StartsWith("SEQ ")||cmd.StartsWith("STYLEREF "))field.Update();
            }
            if(f.Spec.Include){
                dynamic cap=Doc.Bookmarks["PFc"+f.Id].Range;
                foreach(dynamic field in cap.Paragraphs[1].Range.Fields){
                    string cmd=((string)field.Code.Text).Trim();
                    if(cmd.StartsWith("TC ")&&cmd.EndsWith("\\f P"))
                        field.Code.Text=" "+TC((string)cap.Text)+" ";
                }
            }
        }
        foreach(dynamic field in Doc.Fields){
            string cmd=((string)field.Code.Text).Trim();
            if(Regex.IsMatch(cmd,@"^(PAGE)?REF PF[cnlt][0-9a-f]{16}\b")){
                field.Update();
                string key=Regex.Split(cmd,@"\s+")[1];
                if(!Doc.Bookmarks.Exists(key))notices.Add("A Word reference has no caption bookmark.");
            }else if(cmd.StartsWith("TOC ")&&cmd.Contains(@"\f P"))field.Update();
        }
    }
    dynamic Cursor(){
        dynamic r=App.Selection.Range.Duplicate;
        if(r.Start!=r.End)throw new Exception("Place the cursor in the text first.");
        return r;
    }
    void CiteWord(FigureEntry f,int format,bool hyperlink){
        dynamic r=Cursor();
        string[] tags={"PFl","PFn","PFn","PFc","PFt","PFc"};
        if(format==1){r.InsertAfter("Fig. ");r.Collapse(0);}
        string cmd=(format==5?"PAGEREF ":"REF ")+tags[format]+f.Id+(hyperlink?" \\h":"");
        dynamic field=Doc.Fields.Add(r,-1,cmd,false);
        field.Update();
        int end=field.Result.End+1;
        App.Selection.SetRange(end,end);
    }
    void ListWord(){
        dynamic list=Doc.Fields.Add(Cursor(),-1,@"TOC \f P \h",false);
        list.Update();
    }
}
