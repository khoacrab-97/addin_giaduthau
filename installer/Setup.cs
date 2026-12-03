// Bộ cài add-in Giá dự thầu (build bằng build.py, file GiaDuThau.xlam được nhúng trong exe).
// Cài cho người dùng hiện tại, không cần quyền Administrator:
//   1. Chép GiaDuThau.xlam vào %AppData%\Microsoft\AddIns (thư mục Excel tin cậy sẵn)
//   2. Ghi khóa OPEN/OPENn trong HKCU\Software\Microsoft\Office\<phiên bản>\Excel\Options
//      để Excel tự nạp add-in mỗi khi mở.
// Tham số kiểm thử: /silent  /dir:<thư mục cài>  /reg:<khóa thay cho Software\Microsoft\Office>
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Cài đặt add-in Giá dự thầu")]
[assembly: AssemblyDescription("Cài đặt add-in Excel Giá dự thầu (GiaDuThau.xlam)")]
[assembly: AssemblyCompany("addin_giaduthau - github.com/khoacrab-97/addin_giaduthau")]
[assembly: AssemblyProduct("Add-in Giá dự thầu")]
[assembly: AssemblyCopyright("addin_giaduthau")]
[assembly: AssemblyVersion("{VERSION}.0")]
[assembly: AssemblyFileVersion("{VERSION}.0")]
[assembly: AssemblyInformationalVersion("{VERSION}")]

static class Setup
{
    const string Version = "{VERSION}";
    const string FileName = "GiaDuThau.xlam";
    const string Title = "Cài đặt add-in Giá dự thầu";

    [STAThread]
    static int Main(string[] args)
    {
        bool silent = false;
        string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"Microsoft\AddIns");
        string regBase = @"Software\Microsoft\Office";
        foreach (string a in args)
        {
            if (a.Equals("/silent", StringComparison.OrdinalIgnoreCase)) silent = true;
            else if (a.StartsWith("/dir:", StringComparison.OrdinalIgnoreCase)) dir = a.Substring(5);
            else if (a.StartsWith("/reg:", StringComparison.OrdinalIgnoreCase)) regBase = a.Substring(5);
        }

        Application.EnableVisualStyles();
        if (!silent)
        {
            if (Ask("Cài đặt add-in Giá dự thầu phiên bản " + Version + " cho Excel?", MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Question) != DialogResult.OK) return 1;
            while (Process.GetProcessesByName("EXCEL").Length > 0)
            {
                if (Ask("Excel đang mở.\n\nHãy lưu và đóng TẤT CẢ cửa sổ Excel rồi bấm Retry.",
                        MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) != DialogResult.Retry) return 1;
            }
        }

        try
        {
            Directory.CreateDirectory(dir);
            string target = Path.Combine(dir, FileName);
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(FileName))
            using (FileStream f = File.Create(target))
            {
                s.CopyTo(f);
            }
            if (File.Exists(target + ".new")) File.Delete(target + ".new");   // bản cập nhật dở dang (v1.2.0 trở về trước)
            List<string> vers = RegisterOpen(regBase, target);

            if (silent)
            {
                Console.WriteLine(target);
                Console.WriteLine(string.Join(",", vers.ToArray()));
            }
            else if (Ask("Đã cài đặt xong add-in Giá dự thầu " + Version + ".\n\n" +
                         "Mở Excel sẽ có tab \"Giá dự thầu\" trên Ribbon.\n\nMở Excel ngay bây giờ?",
                         MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
            {
                try { Process.Start("excel.exe"); } catch { }
            }
            return 0;
        }
        catch (Exception ex)
        {
            if (silent) Console.Error.WriteLine(ex.Message);
            else Ask("Cài đặt không thành công:\n" + ex.Message, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 2;
        }
    }

    static DialogResult Ask(string text, MessageBoxButtons b, MessageBoxIcon i)
    {
        return MessageBox.Show(text, Title, b, i);
    }

    // Ghi đường dẫn add-in vào khóa OPEN của mọi phiên bản Office có Excel (mặc định 16.0).
    // Nếu đã có khóa trỏ tới GiaDuThau.xlam thì ghi đè khóa đó, không tạo trùng.
    static List<string> RegisterOpen(string regBase, string path)
    {
        List<string> vers = new List<string>();
        using (RegistryKey office = Registry.CurrentUser.OpenSubKey(regBase))
        {
            if (office != null)
            {
                foreach (string v in office.GetSubKeyNames())
                {
                    if (!Regex.IsMatch(v, @"^\d+\.\d+$")) continue;
                    using (RegistryKey xl = office.OpenSubKey(v + @"\Excel"))
                    {
                        if (xl != null) vers.Add(v);
                    }
                }
            }
        }
        if (vers.Count == 0) vers.Add("16.0");

        foreach (string v in vers)
        {
            using (RegistryKey opt = Registry.CurrentUser.CreateSubKey(regBase + @"\" + v + @"\Excel\Options"))
            {
                string name = null;
                foreach (string n in opt.GetValueNames())
                {
                    if (!Regex.IsMatch(n, @"^OPEN\d*$", RegexOptions.IgnoreCase)) continue;
                    string val = Convert.ToString(opt.GetValue(n));
                    if (val.IndexOf(FileName, StringComparison.OrdinalIgnoreCase) >= 0) { name = n; break; }
                }
                if (name == null)
                {
                    name = "OPEN";
                    for (int i = 1; opt.GetValue(name) != null; i++) name = "OPEN" + i;
                }
                opt.SetValue(name, "\"" + path + "\"");
            }
        }
        return vers;
    }
}
