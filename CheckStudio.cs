using System;
using System.Windows.Forms;
partial class Studio {
    public static int Check(string[] args){
        Application.EnableVisualStyles();
        RevisionStore.Folder=System.IO.Path.Combine(args[0],"test-history");
        using(var window=new Studio(args[0],args[1],new FigureDefaults())){
            if(window.code.SyntaxHighlighting==null || !window.code.ShowLineNumbers)return 3;
            window.Shown+=async delegate {
                window.ScaleCode(2);
                if(window.code.FontSize!=17)throw new Exception("Code zoom");
                window.ScaleCode(0);
                await window.Generate();
                window.ScalePreview(2);
                if(window.picture.Width<=window.canvas.ClientSize.Width)throw new Exception("Preview zoom");
                window.ScalePreview(1);
                Console.WriteLine(window.log.Text);
                if(window.insert.Enabled)window.insert.PerformClick();
                else window.Close();
            };
            return window.ShowDialog()==DialogResult.OK?0:1;
        }
    }
}
class EditorTest {
    [STAThread] static int Main(string[] args){return Studio.Check(args);}
}
