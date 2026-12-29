using System;
using System.IO;
class CheckOffice {
    [STAThread] static int Main(string[] args){
        string app=args[0];
        dynamic w=Activator.CreateInstance(Type.GetTypeFromProgID(app+".Application"));
        dynamic d=null;
        bool own=false;
        try{
            if(app=="Word")own=w.Documents.Count==0;
            else if(app=="Excel")own=w.Workbooks.Count==0;
            else own=w.Presentations.Count==0;
            if(!own)throw new Exception("Existing session; skipping.");
            if(app=="Word")d=w.Documents.Add();
            else if(app=="Excel")d=w.Workbooks.Add();
            else{d=w.Presentations.Add(-1);d.Slides.Add(1,12);}
            if(!w.COMAddIns.Item("PythonFigures.Connect").Connect)throw new Exception("Disconnected");
            Console.WriteLine(app+" connected");
            var plugin=new FigureConnect();Array custom=null;
            plugin.OnConnection((object)w,0,null,ref custom);
            foreach(var mode in new[]{"Matplotlib","Replace"}){
                plugin.Run(mode,dir=>{
                    var info=new System.Diagnostics.ProcessStartInfo("app\\CheckStudio.exe",
                        "\""+dir+"\" "+(mode=="Replace"?"Schemdraw":"Matplotlib")){UseShellExecute=false};
                    using(var p=System.Diagnostics.Process.Start(info)){
                        if(!p.WaitForExit(90000) || p.ExitCode!=0)throw new Exception("Preview failed");
                    }
                });
                dynamic photos;
                if(app=="Word")photos=d.InlineShapes;
                else if(app=="Excel")photos=d.ActiveSheet.Shapes;
                else photos=d.Slides[1].Shapes;
                if(photos.Count!=1)throw new Exception("Count "+photos.Count);
                dynamic item=photos.Item(1);
                Console.WriteLine(mode+" "+item.Width+" x "+item.Height+" "+item.AlternativeText);
                if(Math.Abs(item.Width-340.16)>2)throw new Exception("Width");
                if(mode=="Matplotlib"){
                    string path=Path.GetFullPath("Example-"+app+"-"+Guid.NewGuid().ToString("N"));
                    if(app=="Word")d.SaveAs2(path+".docx",16,AddToRecentFiles:false);
                    else if(app=="Excel")d.SaveAs(path+".xlsx",51);
                    else d.SaveAs(path+".pptx",24);
                    item.Select();
                }
            }
            Console.WriteLine("OK");return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
        finally{
            if(d!=null){
                if(app=="PowerPoint"){d.Saved=-1;d.Close();}
                else d.Close(false);
            }
            if(own)w.Quit();
        }
    }
}
