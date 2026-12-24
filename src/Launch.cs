using System;
using System.IO;
using System.Diagnostics;
using System.Text;
using System.Windows.Forms;
internal class Launch {
    static string Quote(string path){return "\""+path.Replace("\"","")+"\"";}
    [STAThread] static int Main(string[] args) {
        string root=AppDomain.CurrentDomain.BaseDirectory;
        try {
            string app=Path.Combine(root,"app");
            var run=new ProcessStartInfo(Path.Combine(app,@"runtime\pythonw.exe"));
            run.WorkingDirectory=app;
            run.Arguments="-B -X utf8 "+Quote(Path.Combine(app,"main.py"));
            foreach (string s in args) {
                if(s=="--word-result" || s=="--kiem-tra")run.Arguments+=" "+s;
                else if(File.Exists(s) || Path.GetFileName(s)=="reply.txt")run.Arguments+=" "+Quote(Path.GetFullPath(s));
            }
            run.UseShellExecute=false;run.CreateNoWindow=true;
            run.EnvironmentVariables["PATH"]=Path.Combine(app,"runtime")+";"+Environment.GetEnvironmentVariable("PATH");
            using(var p=Process.Start(run)){
                p.WaitForExit();
                if(p.ExitCode!=0) MessageBox.Show("Không mở được ứng dụng. Hãy kiểm tra thư mục app và nhật ký trong %LOCALAPPDATA%\\SmartMath.","Smart Math");
                return p.ExitCode;
            }
        } catch(Exception e){ MessageBox.Show("Không khởi động được Smart Math. Giữ thư mục app bên cạnh tệp EXE.\n"+e.Message,"Smart Math"); return 1; }
    }
}
