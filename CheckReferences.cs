using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Windows.Forms;

class ReferenceSmoke {
    static string action;
    static string dest;
    static string error;
    static void Step(object sender,EventArgs args){
        if(Application.OpenForms.Count==0)return;
        var window=Application.OpenForms[Application.OpenForms.Count-1];
        if(!(window is PickSequence || window is BrowseFigures))return;
        try{
            if(dest!=null){
                using(var bmp=new Bitmap(window.Width,window.Height)){
                    window.DrawToBitmap(bmp,new Rectangle(0,0,bmp.Width,bmp.Height));
                    bmp.Save(Path.Combine(dest,action+".png"));
                }
            }
            ((Button)window.AcceptButton).PerformClick();
        }catch(Exception e){error=e.Message;window.Close();}
    }
    [STAThread] public static int Main(string[] args){
        Application.EnableVisualStyles();
        if(args.Length>0)dest=Path.GetFullPath(args[0]);
        if(System.Diagnostics.Process.GetProcessesByName("WINWORD").Length>0){
            Console.Error.WriteLine("Close Word first.");return 2;
        }
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic d=null;
        try{
            if(app.Documents.Count!=0)throw new Exception("Close Word first.");
            d=app.Documents.Add();app.Visible=true;
            d.Content.Text="See  \r\rTable  – Component values\rFigure  – RC circuit\rChart  – Voltage over time\rExhibit  – Test conditions\r";
            string img=Path.GetFullPath("app/examples/Matplotlib.png");
            d.InlineShapes.AddPicture(img,false,true,d.Range(6,6)).Range.Select();
            int handle=app.ActiveWindow.Hwnd;
            using(var timer=new Timer{Interval=350}){
                timer.Tick+=Step;timer.Start();
                foreach(string command in new[]{"SeqTable","SeqFigure","SeqChart","SeqExhibit","Cite","Manage","Update"}){
                    action=command;
                    if(action=="Cite")app.Selection.SetRange(4,4);
                    if(action.StartsWith("Seq")){
                        string name=action.Substring(3);
                        dynamic paragraph=d.Paragraphs[3+Array.IndexOf(new[]{"Table","Figure","Chart","Exhibit"},name)].Range;
                        int point=paragraph.Start+name.Length+1;
                        app.Selection.SetRange(point,point);
                    }
                    OfficeCommand.Run("Word",handle,action);
                    if(error!=null)throw new Exception(error);
                    Console.WriteLine(command+" OK");
                }
            }
            string text=d.Content.Text;
            if(!text.Contains("See 1") || !text.Contains("Table 1"))throw new Exception(text);
            d.Fields.Add(d.Range(0,0),-1,@"SEQ Tabela \* ARABIC",false);
            OfficeCommand.Run("Word",handle,"Update");
            if(!d.Content.Text.Contains("See 2")||!d.Content.Text.Contains("Table 2"))throw new Exception(d.Content.Text);
            Console.WriteLine("PASS native fields, manager, cross-reference and renumbering");
            return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
        finally{if(d!=null)d.Close(false);if(app.Documents.Count==0)app.Quit();}
    }
}
