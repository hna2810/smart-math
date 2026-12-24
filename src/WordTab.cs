using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
[assembly: AssemblyVersion("0.9.0.0")]
[assembly: ComVisible(false)]
namespace SmartMathVN {
 [ComImport,Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IDTExtensibility2 {
  [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app,int mode,[MarshalAs(UnmanagedType.IDispatch)] object addin,ref Array custom);
  [DispId(2)] void OnDisconnection(int reason,ref Array custom);
  [DispId(3)] void OnAddInsUpdate(ref Array custom);
  [DispId(4)] void OnStartupComplete(ref Array custom);
  [DispId(5)] void OnBeginShutdown(ref Array custom);
 }
 [ComImport,Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IRibbonExtensibility { [DispId(1)] string GetCustomUI(string ribbon); }
 [ComVisible(true),Guid("EDACA540-2A68-44C1-819F-96579AA45BBC"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface IButtons {
    [DispId(11)] void Whole(object c);
    [DispId(12)] void Selected(object c);
    [DispId(13)] void InsertResult(object c);
    [DispId(14)] void Launch(object c);
 }
 [ComVisible(true),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IButtons)),Guid("674689FD-0065-4C70-B228-679938D136E1"),ProgId("SmartMathVN.Word")]
 public sealed class WordTab : IButtons, IDTExtensibility2,IRibbonExtensibility {
    dynamic app,range,original;
    string oldText,reply;
    static string Exe {get {return Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),"SmartMath.exe");}}
    public void OnConnection(object a,int mode,object addin,ref Array custom){app=a;}
    public void OnDisconnection(int reason,ref Array custom){app=range=original=null;}
    public void OnAddInsUpdate(ref Array custom){}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){}
    public string GetCustomUI(string ribbon){
        return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">
        <ribbon><tabs><tab id=""SmartMathVNTab"" label=""Smart Math"">
        <group id=""SMTools"" label=""Chuẩn hóa đề Toán"">
        <button id=""SMApp"" size=""large"" imageMso=""FileOpen"" label=""Mở ứng dụng"" onAction=""Launch""/>
        <button id=""SMWhole"" size=""large"" imageMso=""FileSaveAs"" label=""Toàn bộ đề"" onAction=""Whole""/>
        </group><group id=""SMRange"" label=""Chỉnh sửa tại chỗ"">
        <button id=""SMPart"" size=""large"" imageMso=""Copy"" label=""1. Chuyển vùng chọn"" onAction=""Selected""/>
        <button id=""SMInsert"" size=""large"" imageMso=""Paste"" label=""2. Chèn kết quả"" onAction=""InsertResult""/>
        </group></tab></tabs></ribbon></customUI>";
    }
    void Start(string args){Process.Start(new ProcessStartInfo(Exe,args){UseShellExecute=false,WorkingDirectory=Path.GetDirectoryName(Exe)});}
    static void Info(string s){MessageBox.Show(s,"Smart Math");}
    public void Launch(object c){try{Start("");}catch(Exception ex){Info(ex.Message);}}
    public void Whole(object c){
        try {
            dynamic doc=app.ActiveDocument;
            string path=(string)doc.FullName;
            if(!doc.Saved || !File.Exists(path) || !System.Text.RegularExpressions.Regex.IsMatch(path,@"(?i)\.docx?$")){
                Info("Lưu bản Word dạng DOCX hoặc DOC vào máy rồi thử lại.");return;
            }
            Start("\""+path+"\"");
        } catch(Exception ex){Info(ex.Message);}
    }
    public void Selected(object c){
        try{
            dynamic sel=app.Selection.Range.Duplicate;
            if(sel.Start==sel.End || sel.StoryType!=1 || sel.Tables.Count!=0){
                Info("Chọn một đoạn văn bản trong phần thân đề, ngoài bảng. Với bảng, hãy dùng Toàn bộ đề.");return;
            }
            string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"SmartMathWord-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            string path=Path.Combine(dir,"Vung-chon.docx");
            dynamic doc=app.Documents.Add(Visible:false);
            try{doc.Content.FormattedText=sel.FormattedText;doc.SaveAs2(FileName:path,FileFormat:12,AddToRecentFiles:false);}
            finally{doc.Close(0);}
            range=sel;original=sel.Document;oldText=sel.Text;reply=Path.Combine(dir,"reply.txt");
            Start("\""+path+"\" --word-result \""+reply+"\"");
        } catch(Exception ex){Info(ex.Message);}
    }
    public void InsertResult(object c){
        try{
            if(range==null || !File.Exists(reply)){Info("Hãy chuyển vùng chọn rồi xuất Word bằng Smart Math trước.");return;}
            string path=File.ReadAllText(reply);
            if(!Path.IsPathRooted(path) || path.StartsWith(@"\\") || !path.EndsWith(".docx",StringComparison.OrdinalIgnoreCase) || !File.Exists(path)){
                Info("Chưa có kết quả trên máy.");return;
            }
            if(!Object.ReferenceEquals((object)app.ActiveDocument,(object)original) || oldText!=(string)range.Text){
                Info("Tài liệu hoặc vùng chọn đã đổi. Hãy chọn và chuyển lại.");return;
            }
            if(MessageBox.Show("Thay vùng đã chọn bằng nội dung từ\n"+path+"?\nTài liệu chưa được lưu tự động.","Smart Math",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
            dynamic doc=app.Documents.Open(FileName:path,ReadOnly:true,Visible:false,AddToRecentFiles:false);
            try {
                dynamic src=doc.Content.Duplicate;
                if(!oldText.EndsWith("\r") && src.End>src.Start)src.End=src.End-1;
                range.FormattedText=src.FormattedText;
                range=original=null;reply=null;
            } finally {doc.Close(0);}
        } catch(Exception ex){Info(ex.Message);}
    }
 }
}
