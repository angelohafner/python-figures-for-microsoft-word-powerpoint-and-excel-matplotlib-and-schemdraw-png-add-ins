using System;
using System.Windows.Forms;
partial class Studio {
    public static int Check(string[] args){
        Application.EnableVisualStyles();
        using(var window=new Studio(args[0],args[1])){
            window.Shown+=async delegate {
                await window.Generate();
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
