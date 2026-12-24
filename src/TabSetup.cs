using System;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;
using System.IO;
class TabSetup {
 [STAThread] static void Main(){
    const string clsid="{674689FD-0065-4C70-B228-679938D136E1}";
    const string prog="SmartMathVN.Word";
    const string cls=@"Software\Classes\CLSID\"+clsid;
    const string pid=@"Software\Classes\"+prog;
    const string addin=@"Software\Microsoft\Office\Word\Addins\"+prog;
    var root=Registry.CurrentUser;
    try {
        var action=MessageBox.Show("Hãy đóng Word trước khi thay đổi.\n\nYes   •   Cài tab Smart Math cho Word 64-bit của tài khoản này\nNo   •   Gỡ tab Smart Math\nCancel   •   Không thay đổi", "Smart Math  •  Tab Word", MessageBoxButtons.YesNoCancel,MessageBoxIcon.Information,MessageBoxDefaultButton.Button3);
        if(action==DialogResult.Cancel)return;
        if(action==DialogResult.No) {
            foreach(string k in new[]{addin,pid,cls}) root.DeleteSubKeyTree(k,false);
            MessageBox.Show("Đã gỡ tab Smart Math.");return;
        }
        if(Registry.ClassesRoot.OpenSubKey(@"Word.Application\CLSID")==null){MessageBox.Show("Cần cài Word Desktop trước.");return;}
        string path=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"SmartMath.Word.dll");
        var asm=AssemblyName.GetAssemblyName(path);
        root.CreateSubKey(pid+@"\CLSID").SetValue("",clsid);
        root.CreateSubKey(cls+@"\ProgId").SetValue("",prog);
        var ip=root.CreateSubKey(cls+@"\InprocServer32");
        ip.SetValue("","mscoree.dll");ip.SetValue("ThreadingModel","Both");
        foreach(var key in new[]{ip,ip.CreateSubKey(asm.Version.ToString())}){
            key.SetValue("Class","SmartMathVN.WordTab");
            key.SetValue("Assembly",asm.FullName);
            key.SetValue("RuntimeVersion","v4.0.30319");
            key.SetValue("CodeBase",new Uri(path).AbsoluteUri);
        }
        var word=root.CreateSubKey(addin);
        word.SetValue("FriendlyName","Smart Math");
        word.SetValue("Description","Chuẩn hóa đề Toán");
        word.SetValue("LoadBehavior",3,RegistryValueKind.DWord);
        MessageBox.Show("Đã đăng ký tab. Mở Word để kiểm tra.");
    }catch(Exception ex){MessageBox.Show(ex.Message,"Smart Math");}
 }
}
