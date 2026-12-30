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
        if(!(window is CaptionEditor || window is BrowseFigures))return;
        try{
            if(window is CaptionEditor){
                var boxes=window.Controls.OfType<TextBox>().ToArray();
                boxes[0].Text="fig:capacitor";
                boxes[1].Text="Curva de carga de um capacitor";
                foreach(var c in window.Controls.OfType<ComboBox>())
                    if(c.DropDownStyle==ComboBoxStyle.DropDownList && c.SelectedIndex<0)throw new Exception("No default for "+c.Items[0]);
                if(action=="Caption")boxes[1].Text="Tensão";
            }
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
            d.Content.Text="See  \r\rEnd\r";
            string img=Path.GetFullPath("app/examples/Matplotlib.png");
            d.InlineShapes.AddPicture(img,false,true,d.Range(6,6)).Range.Select();
            int handle=app.ActiveWindow.Hwnd;
            using(var timer=new Timer{Interval=350}){
                timer.Tick+=Step;timer.Start();
                foreach(string command in new[]{"Number","Cite","List","Manage","Caption","Update"}){
                    action=command;
                    if(action=="Cite")app.Selection.SetRange(4,4);
                    if(action=="List"){int end=d.Content.End-1;app.Selection.SetRange(end,end);}
                    OfficeCommand.Run("Word",handle,action);
                    if(error!=null)throw new Exception(error);
                    Console.WriteLine(command+" OK");
                }
            }
            string text=d.Content.Text;
            if(!text.Contains("See Figura 1") || text.Split(new[]{"Figura 1 – Tensão"},StringSplitOptions.None).Length!=3)
                throw new Exception(text);
            Console.WriteLine("PASS native fields, list, manager and reference dialogs");
            return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
        finally{if(d!=null)d.Close(false);if(app.Documents.Count==0)app.Quit();}
    }
}
