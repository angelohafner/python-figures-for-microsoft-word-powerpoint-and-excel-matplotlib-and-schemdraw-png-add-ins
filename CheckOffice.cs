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
            string expected=null;
            for(int round=0;round<3;round++){
                string mode=round==0?"Matplotlib":"Replace";
                plugin.Run(mode,dir=>{
                    string data=Path.Combine(dir,"figure.txt");
                    if(round>0 && File.ReadAllText(data)!=expected)throw new Exception("Embedded source mismatch");
                    if(round==1){
                        expected="175\n1\n# tensão αΩ "+new string('a',20000)+"\n"+File.ReadAllText("app/examples/Schemdraw.py").Replace("\r","");
                        File.WriteAllText(data,expected);
                    }
                    var info=new System.Diagnostics.ProcessStartInfo("app\\CheckStudio.exe",
                        "\""+dir+"\" "+mode){UseShellExecute=false};
                    using(var p=System.Diagnostics.Process.Start(info)){
                        if(!p.WaitForExit(90000) || p.ExitCode!=0)throw new Exception("Preview failed");
                    }
                    if(!File.Exists(Path.Combine(dir,"figure.svg")))throw new Exception("Missing vector output");
                    string result=File.ReadAllText(data);
                    if(round>0 && result!=expected)throw new Exception("Editor restore mismatch");
                    expected=result;
                });
                dynamic photos;
                if(app=="Word")photos=d.InlineShapes;
                else if(app=="Excel")photos=d.ActiveSheet.Shapes;
                else photos=d.Slides[1].Shapes;
                if(photos.Count!=1)throw new Exception("Count "+photos.Count);
                dynamic item=photos.Item(1);
                Console.WriteLine(mode+" "+item.Width+" x "+item.Height+" "+item.AlternativeText);
                if(Math.Abs(item.Width-(round==0?340.16:271.0))>2)throw new Exception("Width");
                if(round==0)item.Width=271f;
                if(round<2){
                    string path=Path.GetFullPath("Example-"+app+"-"+Guid.NewGuid().ToString("N"));
                    if(app=="Word")d.SaveAs2(path+".docx",16,AddToRecentFiles:false);
                    else if(app=="Excel")d.SaveAs(path+".xlsx",51);
                    else d.SaveAs(path+".pptx",24);
                    if(app=="PowerPoint"){d.Close();d=w.Presentations.Open(path+".pptx");d.Slides[1].Shapes.Item(1).Select();}
                    else if(app=="Word"){d.Close(false);d=w.Documents.Open(path+".docx",AddToRecentFiles:false);d.InlineShapes[1].Select();}
                    else {d.Close(false);d=w.Workbooks.Open(path+".xlsx");d.ActiveSheet.Shapes.Item(1).Select();}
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
