// WordFix Pro AI 2.3 - Trình cài đặt & Gỡ cài đặt chuẩn Windows (.NET Framework 4.x)
// Tác giả: Phạm Bá Nhật Minh - Trường THPT Đắk Mil, Tỉnh Lâm Đồng - SĐT: 0935983240

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("WordFix Pro AI 2.3 Setup")]
[assembly: AssemblyDescription("Trình cài đặt tiện ích sửa phân trang, dọn khoảng trắng & soát lỗi tiếng Việt Gemini AI cho Microsoft Word")]
[assembly: AssemblyConfiguration("")]
[assembly: AssemblyCompany("Trường THPT Đắk Mil, Tỉnh Lâm Đồng")]
[assembly: AssemblyProduct("WordFix Pro AI 2.3")]
[assembly: AssemblyCopyright("Copyright © 2026 Phạm Bá Nhật Minh (SĐT: 0935983240)")]
[assembly: AssemblyTrademark("WordFix Pro AI")]
[assembly: AssemblyVersion("2.3.0.0")]
[assembly: AssemblyFileVersion("2.3.0.0")]

namespace WordFixProSetup
{
    static class Program
    {
        public const string AppTitle = "WordFix Pro AI 2.3";
        public const string AppVersion = "2.3.0";
        public const string AuthorName = "Phạm Bá Nhật Minh";
        public const string AuthorUnit = "Trường THPT Đắk Mil, Tỉnh Lâm Đồng";
        public const string AuthorPhone = "0935983240";
        public const string UninstallRegPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\WordFixProAI";
        public const string StartMenuFolderName = "WordFix Pro AI";

        [STAThread]
        static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool isUninstall = false;
            bool isQuiet = false;
            bool openSettings = false;
            bool openGuide = false;
            string captureDir = null;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i].Trim().ToLowerInvariant();
                if (a == "/uninstall" || a == "-uninstall") isUninstall = true;
                else if (a == "/quiet" || a == "-quiet" || a == "/s") isQuiet = true;
                else if (a == "/settings") openSettings = true;
                else if (a == "/guide") openGuide = true;
                else if (a == "/capture" && i + 1 < args.Length) { captureDir = args[i + 1]; i++; }
            }

            if (openSettings)
            {
                LaunchInstalledHelper("GeminiSettings.ps1", "");
                return 0;
            }
            if (openGuide)
            {
                LaunchInstalledHelper("AboutDialog.ps1", "-Tab Guide");
                return 0;
            }

            if (isUninstall)
            {
                if (isQuiet)
                {
                    string err;
                    bool ok = InstallerEngine.RunUninstall(null, out err);
                    return ok ? 0 : 1;
                }
                Application.Run(new UninstallForm());
                return 0;
            }

            if (!string.IsNullOrEmpty(captureDir))
            {
                CaptureWizardScreenshots(captureDir);
                return 0;
            }

            Application.Run(new SetupWizardForm());
            return 0;
        }

        static void LaunchInstalledHelper(string scriptName, string extraArgs)
        {
            string localRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");
            string scriptPath = Path.Combine(localRoot, scriptName);
            if (!File.Exists(scriptPath))
            {
                MessageBox.Show("Không tìm thấy tệp trợ giúp: " + scriptPath + "\r\nVui lòng cài đặt lại WordFix Pro AI.", AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string psExe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = psExe;
            psi.Arguments = string.Format("-NoProfile -STA -ExecutionPolicy Bypass -File \"{0}\" {1}", scriptPath, extraArgs);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WindowStyle = ProcessWindowStyle.Hidden;
            Process.Start(psi);
        }

        static void CaptureWizardScreenshots(string dir)
        {
            Directory.CreateDirectory(dir);
            using (SetupWizardForm wiz = new SetupWizardForm())
            {
                wiz.Show();
                for (int step = 0; step < 4; step++)
                {
                    if (step == 2) wiz.ShowProgressPreview();
                    else if (step == 3) wiz.ShowFinishPreview(true);
                    else wiz.GoToStepForPreview(step);
                    wiz.Refresh();
                    Application.DoEvents();
                    using (Bitmap bmp = new Bitmap(wiz.Width, wiz.Height))
                    {
                        wiz.DrawToBitmap(bmp, new Rectangle(0, 0, wiz.Width, wiz.Height));
                        bmp.Save(Path.Combine(dir, "setup_step" + step + ".png"), System.Drawing.Imaging.ImageFormat.Png);
                    }
                }
                wiz.Close();
            }
            using (UninstallForm uf = new UninstallForm())
            {
                uf.Show();
                uf.Refresh();
                Application.DoEvents();
                using (Bitmap bmp = new Bitmap(uf.Width, uf.Height))
                {
                    uf.DrawToBitmap(bmp, new Rectangle(0, 0, uf.Width, uf.Height));
                    bmp.Save(Path.Combine(dir, "uninstall_ui.png"), System.Drawing.Imaging.ImageFormat.Png);
                }
                uf.Close();
            }
        }
    }

    static class ResourceHelper
    {
        public const string PrebuiltDotm = "WordFixPro.dotm";

        public static bool HasResource(string resourceName)
        {
            try
            {
                using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
                {
                    return s != null;
                }
            }
            catch { return false; }
        }

        // Bộ cài có kèm WordFixPro.dotm dựng sẵn => người dùng KHÔNG cần bật "Trust access to the VBA project object model"
        public static bool HasPrebuiltDotm { get { return HasResource(PrebuiltDotm); } }

        public static byte[] ReadBytes(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(resourceName))
            {
                if (s == null) throw new InvalidOperationException("Thiếu tài nguyên nhúng: " + resourceName);
                byte[] buf = new byte[s.Length];
                int read = 0;
                while (read < buf.Length)
                {
                    int n = s.Read(buf, read, buf.Length - read);
                    if (n <= 0) break;
                    read += n;
                }
                return buf;
            }
        }

        public static Icon LoadAppIcon()
        {
            try
            {
                byte[] data = ReadBytes("icons.wordfix.ico");
                using (MemoryStream ms = new MemoryStream(data))
                {
                    return new Icon(ms);
                }
            }
            catch { return SystemIcons.Application; }
        }

        public static Bitmap LoadLogo(int w, int h)
        {
            try
            {
                byte[] data = ReadBytes("icons.wordfix_logo.png");
                using (MemoryStream ms = new MemoryStream(data))
                using (Image img = Image.FromStream(ms))
                {
                    return new Bitmap(img, w, h);
                }
            }
            catch { return null; }
        }

        public static void ExtractAllPayload(string targetDir)
        {
            Directory.CreateDirectory(targetDir);
            string iconsDir = Path.Combine(targetDir, "icons");
            Directory.CreateDirectory(iconsDir);

            string[] rootFiles = new string[]
            {
                "WordFixPro.bas", "WordFixAI.bas", "Ribbon.xml", "WFPProgressForm.vba", "WFPSettingsForm.vba", "WFPReviewForm.vba", "WFPTemplateForm.vba", "WFPUnitForm.vba", "WordFixTemplates.bas", "WordFixUpdate.bas", "mau-van-ban.txt",
                "GeminiCommon.ps1", "GeminiSettings.ps1", "SpellCheck.ps1",
                "ReviewDialog.ps1", "AboutDialog.ps1",
                "Setup.ps1", "Uninstall.ps1", "HUONG-DAN.txt"
            };
            foreach (string f in rootFiles)
            {
                File.WriteAllBytes(Path.Combine(targetDir, f), ReadBytes(f));
            }
            if (HasPrebuiltDotm)
            {
                File.WriteAllBytes(Path.Combine(targetDir, PrebuiltDotm), ReadBytes(PrebuiltDotm));
            }

            string[] iconFiles = new string[]
            {
                "table_fix.png", "deep_fix.png", "clean_space.png",
                "ai_selection.png", "ai_document.png", "gemini_config.png",
                "help_guide.png", "author_info.png", "nd30_format.png", "templates.png", "unit_info.png", "wordfix_logo.png", "wordfix.ico"
            };
            foreach (string ic in iconFiles)
            {
                File.WriteAllBytes(Path.Combine(iconsDir, ic), ReadBytes("icons." + ic));
            }
        }
    }

    static class EnvChecker
    {
        public static bool IsWordInstalled(out string wordPath)
        {
            wordPath = null;
            try
            {
                using (RegistryKey k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe"))
                {
                    if (k != null)
                    {
                        object v = k.GetValue(null);
                        if (v != null && File.Exists(v.ToString()))
                        {
                            wordPath = v.ToString();
                            return true;
                        }
                    }
                }
                using (RegistryKey k2 = Registry.ClassesRoot.OpenSubKey("Word.Application"))
                {
                    if (k2 != null) return true;
                }
            }
            catch { }
            return false;
        }

        public static bool IsWordRunning()
        {
            return Process.GetProcessesByName("WINWORD").Length > 0;
        }

        // Chỉ ĐỌC trạng thái AccessVBOM để báo cho người dùng biết, tuyệt đối không tự ý ghi đè bảo mật Office
        public static string CheckAccessVbomStatus(out bool isEnabled)
        {
            isEnabled = false;
            string[] versions = new string[] { "16.0", "15.0", "14.0" };
            foreach (string ver in versions)
            {
                try
                {
                    using (RegistryKey pol = Registry.CurrentUser.OpenSubKey(@"Software\Policies\Microsoft\Office\" + ver + @"\Word\Security"))
                    {
                        if (pol != null)
                        {
                            object pv = pol.GetValue("AccessVBOM");
                            if (pv != null)
                            {
                                int pval = Convert.ToInt32(pv);
                                if (pval == 0) return "Bị khóa bởi chính sách cơ quan (Group Policy). Hãy liên hệ quản trị viên CNTT.";
                                if (pval == 1) { isEnabled = true; return "Đã được bật sẵn (Office " + ver + ")."; }
                            }
                        }
                    }
                    using (RegistryKey usr = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + ver + @"\Word\Security"))
                    {
                        if (usr != null)
                        {
                            object uv = usr.GetValue("AccessVBOM");
                            if (uv != null && Convert.ToInt32(uv) == 1)
                            {
                                isEnabled = true;
                                return "Đã bật sẵn trong Trust Center (Office " + ver + ").";
                            }
                        }
                    }
                }
                catch { }
            }
            return "Chưa bật (xem hướng dẫn khung vàng bên dưới).";
        }
    }

    static class InstallerEngine
    {
        // Ghi lua chon thong ke vao %LOCALAPPDATA%\WordFixPro\telemetry.ini (giu nguyen cac dong khac nhu id).
        public static void SaveStatsChoice(bool enabled)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");
                Directory.CreateDirectory(dir);
                string ini = Path.Combine(dir, "telemetry.ini");
                StringBuilder sb = new StringBuilder();
                if (File.Exists(ini))
                {
                    foreach (string line in File.ReadAllLines(ini, Encoding.UTF8))
                    {
                        if (line.Trim().Length == 0 || line.StartsWith("stats=", StringComparison.OrdinalIgnoreCase)) continue;
                        sb.Append(line).Append("\r\n");
                    }
                }
                sb.Append("stats=").Append(enabled ? "1" : "0").Append("\r\n");
                File.WriteAllText(ini, sb.ToString(), new UTF8Encoding(true));
            }
            catch { }
        }

        public static bool RunInstall(
            bool createStartMenu,
            bool createDesktop,
            bool registerUninstall,
            bool closeWord,
            Action<int, string> reportProgress,
            out string installedDotmPath,
            out string errorMsg)
        {
            installedDotmPath = "";
            errorMsg = "";
            string staging = Path.Combine(Path.GetTempPath(), "WordFixProPkg-" + Guid.NewGuid().ToString("N"));
            string localRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");

            try
            {
                if (reportProgress != null) reportProgress(8, "Đang giải nén tệp nguồn WordFix Pro AI 2.3...");
                ResourceHelper.ExtractAllPayload(staging);
                Directory.CreateDirectory(localRoot);

                if (reportProgress != null) reportProgress(18, "Đang sao chép tài liệu hướng dẫn và biểu tượng...");
                File.Copy(Path.Combine(staging, "HUONG-DAN.txt"), Path.Combine(localRoot, "HUONG-DAN.txt"), true);
                File.Copy(Path.Combine(staging, "Uninstall.ps1"), Path.Combine(localRoot, "Uninstall.ps1"), true);

                // Sao chép bản thân file Setup EXE thành trình gỡ cài đặt chuẩn trong %LOCALAPPDATA%\WordFixPro
                string uninstallerExe = Path.Combine(localRoot, "WordFixPro_Uninstaller.exe");
                string currentExe = Application.ExecutablePath;
                if (!string.Equals(Path.GetFullPath(currentExe), Path.GetFullPath(uninstallerExe), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(currentExe, uninstallerExe, true);
                }

                if (reportProgress != null) reportProgress(28, "Đang chạy trình tạo WordFixPro.dotm bằng Microsoft Word...");
                string psExe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = psExe;
                psi.Arguments = string.Format("-NoProfile -STA -ExecutionPolicy Bypass -File \"{0}\"{1}", Path.Combine(staging, "Setup.ps1"), closeWord ? " -CloseWord" : "");
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.UTF8;
                psi.StandardErrorEncoding = Encoding.UTF8;

                StringBuilder errBuf = new StringBuilder();
                string capturedDotmPath = "";
                int pct = 30;
                using (Process proc = new Process())
                {
                    proc.StartInfo = psi;
                    proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (!string.IsNullOrWhiteSpace(e.Data))
                        {
                            string line = e.Data.Trim();
                            if (line.StartsWith("->")) pct = Math.Min(86, pct + 8);
                            if (line.StartsWith("Đã cài đặt:"))
                            {
                                capturedDotmPath = line.Substring("Đã cài đặt:".Length).Trim();
                            }
                            if (reportProgress != null) reportProgress(pct, line);
                        }
                    };
                    proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (!string.IsNullOrWhiteSpace(e.Data)) errBuf.AppendLine(e.Data);
                    };
                    proc.Start();
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();
                    proc.WaitForExit();
                    installedDotmPath = capturedDotmPath;

                    if (proc.ExitCode != 0)
                    {
                        string logPath = Path.Combine(localRoot, "setup-error.log");
                        if (File.Exists(logPath))
                        {
                            errorMsg = File.ReadAllText(logPath, Encoding.UTF8);
                        }
                        else if (errBuf.Length > 0)
                        {
                            errorMsg = errBuf.ToString();
                        }
                        else
                        {
                            errorMsg = "Cài đặt thất bại (mã lỗi " + proc.ExitCode + ").";
                        }
                        return false;
                    }
                }

                string manifestPath = Path.Combine(localRoot, "install-path.txt");
                if (string.IsNullOrEmpty(installedDotmPath) && File.Exists(manifestPath))
                {
                    installedDotmPath = File.ReadAllText(manifestPath, Encoding.UTF8).Trim();
                }

                string icoPath = Path.Combine(localRoot, @"icons\wordfix.ico");
                List<string> shortcutWarnings = new List<string>();
                if (createStartMenu)
                {
                    if (reportProgress != null) reportProgress(90, "Đang tạo nhóm lối tắt trong Start Menu...");
                    string smDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), Program.StartMenuFolderName);
                    Directory.CreateDirectory(smDir);
                    TryCreateShortcut(shortcutWarnings, Path.Combine(smDir, "Cấu hình Gemini AI.lnk"), uninstallerExe, "/settings", "Thiết lập API Key và mô hình Google Gemini", icoPath);
                    TryCreateShortcut(shortcutWarnings, Path.Combine(smDir, "Giới thiệu & Hướng dẫn.lnk"), uninstallerExe, "/guide", "Xem hướng dẫn và thông tin tác giả WordFix Pro AI", icoPath);
                    TryCreateShortcut(shortcutWarnings, Path.Combine(smDir, "Hướng dẫn chi tiết (TXT).lnk"), Path.Combine(localRoot, "HUONG-DAN.txt"), "", "Mở tệp hướng dẫn sử dụng", null);
                    TryCreateShortcut(shortcutWarnings, Path.Combine(smDir, "Gỡ cài đặt WordFix Pro AI.lnk"), uninstallerExe, "/uninstall", "Gỡ cài đặt tiện ích khỏi Word", icoPath);
                }

                if (createDesktop)
                {
                    if (reportProgress != null) reportProgress(94, "Đang tạo biểu tượng trên Desktop...");
                    string deskDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                    TryCreateShortcut(shortcutWarnings, Path.Combine(deskDir, "Cấu hình WordFix Pro AI.lnk"), uninstallerExe, "/settings", "Cấu hình Google Gemini cho WordFix Pro AI", icoPath);
                }
                foreach (string w in shortcutWarnings)
                {
                    if (reportProgress != null) reportProgress(95, "Cảnh báo: không tạo được lối tắt " + w);
                }

                if (registerUninstall)
                {
                    if (reportProgress != null) reportProgress(97, "Đang đăng ký thông tin phần mềm trong Windows...");
                    RegisterWindowsUninstall(localRoot, uninstallerExe, icoPath);
                }

                if (reportProgress != null) reportProgress(100, "Hoàn tất cài đặt WordFix Pro AI 2.3!");
                return true;
            }
            catch (Exception ex)
            {
                string log = WriteErrorLog("install-error.log", ex);
                errorMsg = GetRootMessage(ex) + (log != null ? "\r\n\r\nChi tiết kỹ thuật đã lưu tại: " + log : "");
                return false;
            }
            finally
            {
                try { if (Directory.Exists(staging)) Directory.Delete(staging, true); } catch { }
            }
        }

        public static bool RunUninstall(Action<string> reportLog, out string errorMsg)
        {
            errorMsg = "";
            string localRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");
            string staging = Path.Combine(Path.GetTempPath(), "WordFixProUninst-" + Guid.NewGuid().ToString("N"));
            try
            {
                if (EnvChecker.IsWordRunning())
                {
                    errorMsg = "Vui lòng lưu tài liệu và đóng tất cả cửa sổ Microsoft Word trước khi gỡ cài đặt.";
                    return false;
                }

                if (reportLog != null) reportLog("Đang gỡ bỏ add-in WordFixPro.dotm và tệp cấu hình...");
                string uninstPs = Path.Combine(localRoot, "Uninstall.ps1");
                if (!File.Exists(uninstPs))
                {
                    Directory.CreateDirectory(staging);
                    uninstPs = Path.Combine(staging, "Uninstall.ps1");
                    File.WriteAllBytes(uninstPs, ResourceHelper.ReadBytes("Uninstall.ps1"));
                }

                string psExe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = psExe;
                psi.Arguments = string.Format("-NoProfile -ExecutionPolicy Bypass -File \"{0}\"", uninstPs);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.UTF8;
                psi.StandardErrorEncoding = Encoding.UTF8;
                using (Process proc = Process.Start(psi))
                {
                    string outTxt = proc.StandardOutput.ReadToEnd();
                    string errTxt = proc.StandardError.ReadToEnd();
                    proc.WaitForExit();
                    if (proc.ExitCode != 0)
                    {
                        errorMsg = !string.IsNullOrWhiteSpace(outTxt) ? outTxt.Trim() : errTxt.Trim();
                        if (string.IsNullOrEmpty(errorMsg)) errorMsg = "Lỗi gỡ cài đặt (mã " + proc.ExitCode + ").";
                        return false;
                    }
                }

                if (reportLog != null) reportLog("Đang xóa lối tắt Start Menu, Desktop và mục Windows Apps...");
                string smDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), Program.StartMenuFolderName);
                try { if (Directory.Exists(smDir)) Directory.Delete(smDir, true); } catch { }

                string deskLink = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Cấu hình WordFix Pro AI.lnk");
                try { if (File.Exists(deskLink)) File.Delete(deskLink); } catch { }

                foreach (string f in new string[] { "HUONG-DAN.txt", "Uninstall.ps1", "setup-error.log" })
                {
                    try { string p = Path.Combine(localRoot, f); if (File.Exists(p)) File.Delete(p); } catch { }
                }

                try { Registry.CurrentUser.DeleteSubKeyTree(Program.UninstallRegPath, false); } catch { }

                // Lên lịch tự xóa WordFixPro_Uninstaller.exe nếu đang chạy từ %LOCALAPPDATA%\WordFixPro
                string selfUninst = Path.Combine(localRoot, "WordFixPro_Uninstaller.exe");
                if (string.Equals(Path.GetFullPath(Application.ExecutablePath), Path.GetFullPath(selfUninst), StringComparison.OrdinalIgnoreCase))
                {
                    ScheduleSelfDelete(selfUninst);
                }
                else
                {
                    try { if (File.Exists(selfUninst)) File.Delete(selfUninst); } catch { }
                }

                if (reportLog != null) reportLog("Đã gỡ cài đặt WordFix Pro AI 2.3 hoàn tất.");
                return true;
            }
            catch (Exception ex)
            {
                string log = WriteErrorLog("install-error.log", ex);
                errorMsg = GetRootMessage(ex) + (log != null ? "\r\n\r\nChi tiết kỹ thuật đã lưu tại: " + log : "");
                return false;
            }
            finally
            {
                try { if (Directory.Exists(staging)) Directory.Delete(staging, true); } catch { }
            }
        }

        static void ScheduleSelfDelete(string exePath)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = "cmd.exe";
                psi.Arguments = string.Format("/c ping -n 2 127.0.0.1 >nul & del /f /q \"{0}\"", exePath);
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                Process.Start(psi);
            }
            catch { }
        }

        // Tạo lối tắt bằng IShellLinkW (hỗ trợ đầy đủ tên tiếng Việt Unicode; WScript.Shell có thể lỗi với tên có dấu)
        static void CreateShortcut(string shortcutPath, string targetPath, string arguments, string description, string iconLocation)
        {
            IShellLinkW link = (IShellLinkW)new ShellLinkCoClass();
            try
            {
                link.SetPath(targetPath);
                if (!string.IsNullOrEmpty(arguments)) link.SetArguments(arguments);
                if (!string.IsNullOrEmpty(description)) link.SetDescription(description.Length > 250 ? description.Substring(0, 250) : description);
                if (!string.IsNullOrEmpty(iconLocation) && File.Exists(iconLocation)) link.SetIconLocation(iconLocation, 0);
                string wd = Path.GetDirectoryName(targetPath);
                if (!string.IsNullOrEmpty(wd)) link.SetWorkingDirectory(wd);
                if (File.Exists(shortcutPath)) File.Delete(shortcutPath);
                ((System.Runtime.InteropServices.ComTypes.IPersistFile)link).Save(shortcutPath, true);
            }
            finally
            {
                Marshal.FinalReleaseComObject(link);
            }
        }

        // Lối tắt là tùy chọn: lỗi tạo lối tắt chỉ ghi cảnh báo, không làm hỏng cả quá trình cài đặt
        static void TryCreateShortcut(List<string> warnings, string shortcutPath, string targetPath, string arguments, string description, string iconLocation)
        {
            try { CreateShortcut(shortcutPath, targetPath, arguments, description, iconLocation); }
            catch (Exception ex)
            {
                warnings.Add(Path.GetFileName(shortcutPath) + ": " + GetRootMessage(ex));
            }
        }

        public static string GetRootMessage(Exception ex)
        {
            Exception e = ex;
            while ((e is TargetInvocationException || e is AggregateException) && e.InnerException != null) e = e.InnerException;
            return e.Message;
        }

        public static string WriteErrorLog(string fileName, Exception ex)
        {
            try
            {
                string localRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");
                Directory.CreateDirectory(localRoot);
                string log = Path.Combine(localRoot, fileName);
                File.WriteAllText(log, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n" + ex.ToString(), new UTF8Encoding(true));
                return log;
            }
            catch { return null; }
        }

        static void RegisterWindowsUninstall(string localRoot, string uninstallerExe, string icoPath)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Program.UninstallRegPath))
            {
                key.SetValue("DisplayName", Program.AppTitle);
                key.SetValue("DisplayVersion", Program.AppVersion);
                key.SetValue("Publisher", Program.AuthorName + " - " + Program.AuthorUnit);
                key.SetValue("Contact", Program.AuthorPhone);
                key.SetValue("DisplayIcon", icoPath);
                key.SetValue("UninstallString", "\"" + uninstallerExe + "\" /uninstall");
                key.SetValue("QuietUninstallString", "\"" + uninstallerExe + "\" /uninstall /quiet");
                key.SetValue("InstallLocation", localRoot);
                key.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                key.SetValue("Comments", "Tiện ích chuẩn hóa bố cục & soát lỗi tiếng Việt Gemini AI cho Microsoft Word");
                key.SetValue("EstimatedSize", 350, RegistryValueKind.DWord);
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }
        }
    }

    static class UiTheme
    {
        public static Panel CreateGradientBanner(string title, string subtitle, out Label lblTitle, out Label lblSub)
        {
            Panel banner = new Panel();
            banner.Dock = DockStyle.Top;
            banner.Height = 82;
            banner.Paint += delegate(object sender, PaintEventArgs e)
            {
                Rectangle rect = banner.ClientRectangle;
                if (rect.Width > 0 && rect.Height > 0)
                {
                    using (LinearGradientBrush br = new LinearGradientBrush(
                        rect,
                        ColorTranslator.FromHtml("#1D4ED8"),
                        ColorTranslator.FromHtml("#6D28D9"),
                        15f))
                    {
                        e.Graphics.FillRectangle(br, rect);
                    }
                }
            };

            PictureBox pic = new PictureBox();
            pic.SetBounds(18, 15, 52, 52);
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            pic.BackColor = Color.Transparent;
            Bitmap logo = ResourceHelper.LoadLogo(52, 52);
            if (logo != null) pic.Image = logo;
            banner.Controls.Add(pic);

            lblTitle = new Label();
            lblTitle.Text = title;
            lblTitle.UseMnemonic = false;
            lblTitle.ForeColor = Color.White;
            lblTitle.BackColor = Color.Transparent;
            lblTitle.Font = new Font("Segoe UI", 13.5f, FontStyle.Bold);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(82, 16);
            banner.Controls.Add(lblTitle);

            lblSub = new Label();
            lblSub.Text = subtitle;
            lblSub.UseMnemonic = false;
            lblSub.ForeColor = ColorTranslator.FromHtml("#E0F2FE");
            lblSub.BackColor = Color.Transparent;
            lblSub.Font = new Font("Segoe UI", 9.3f);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(83, 46);
            banner.Controls.Add(lblSub);

            return banner;
        }

        public static Panel CreateAuthorFooter()
        {
            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 28;
            footer.BackColor = ColorTranslator.FromHtml("#F1F5F9");

            Panel sep = new Panel();
            sep.Dock = DockStyle.Top;
            sep.Height = 1;
            sep.BackColor = ColorTranslator.FromHtml("#CBD5E1");
            footer.Controls.Add(sep);

            Label lbl = new Label();
            lbl.Text = "WordFix Pro AI 2.3  •  Phạm Bá Nhật Minh  •  THPT Đắk Mil, Lâm Đồng  •  SĐT: 0935983240";
            lbl.UseMnemonic = false;
            lbl.Dock = DockStyle.Fill;
            lbl.TextAlign = ContentAlignment.MiddleCenter;
            lbl.ForeColor = ColorTranslator.FromHtml("#475569");
            lbl.Font = new Font("Segoe UI", 8.5f);
            footer.Controls.Add(lbl);
            lbl.BringToFront();
            return footer;
        }

        public static Button CreateButton(string text, int x, int y, int w, int h, string bgHex, string fgHex, bool bold)
        {
            Button b = new Button();
            b.Text = text;
            b.SetBounds(x, y, w, h);
            b.FlatStyle = FlatStyle.Flat;
            b.Cursor = Cursors.Hand;
            if (!string.IsNullOrEmpty(bgHex))
            {
                b.BackColor = ColorTranslator.FromHtml(bgHex);
                b.ForeColor = string.IsNullOrEmpty(fgHex) ? Color.White : ColorTranslator.FromHtml(fgHex);
                b.FlatAppearance.BorderSize = 0;
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = ColorTranslator.FromHtml("#1E293B");
                b.FlatAppearance.BorderColor = ColorTranslator.FromHtml("#CBD5E1");
            }
            if (bold) b.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            return b;
        }
    }

    class SetupWizardForm : Form
    {
        private Panel _banner;
        private Label _bannerTitle;
        private Label _bannerSub;
        private Panel _footer;
        private Panel _navBar;
        private Panel _contentHost;

        private Button _btnBack;
        private Button _btnNext;
        private Button _btnCancel;

        private Panel[] _pages = new Panel[4];
        private int _currentStep = 0;

        // Page 1 controls (Checks & Options)
        private Label _lblWordApp;
        private Label _lblWordProc;
        private Label _lblVbom;
        private Label _lblVbomGuide;
        private CheckBox _chkStartMenu;
        private CheckBox _chkDesktop;
        private CheckBox _chkRegisterApp;
        private CheckBox _chkStats;
        private bool _wordRunningBlocking = false;

        // Page 2 controls (Progress)
        private Label _lblProgTitle;
        private ProgressBar _progBar;
        private TextBox _txtLog;

        // Page 3 controls (Finish)
        private Label _lblFinishHeadline;
        private Label _lblFinishDetail;
        private CheckBox _chkLaunchSettings;
        private CheckBox _chkOpenGuide;
        private Button _btnOpenErrorLog;
        private bool _installSucceeded = false;
        private string _installedPath = "";
        private string _lastError = "";

        public SetupWizardForm()
        {
            this.Text = "Cài đặt WordFix Pro AI 2.3";
            this.ClientSize = new Size(700, 560);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = true;
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.BackColor = Color.White;
            this.Font = new Font("Segoe UI", 9.5f);
            this.Icon = ResourceHelper.LoadAppIcon();

            _footer = UiTheme.CreateAuthorFooter();
            _banner = UiTheme.CreateGradientBanner(
                "Trình cài đặt WordFix Pro AI 2.3",
                "Tiện ích sửa phân trang, xóa khoảng trắng & soát lỗi tiếng Việt Gemini AI",
                out _bannerTitle, out _bannerSub);

            _navBar = new Panel();
            _navBar.Dock = DockStyle.Bottom;
            _navBar.Height = 56;
            _navBar.BackColor = ColorTranslator.FromHtml("#F8FAFC");
            Panel navTopLine = new Panel();
            navTopLine.Dock = DockStyle.Top;
            navTopLine.Height = 1;
            navTopLine.BackColor = ColorTranslator.FromHtml("#E2E8F0");
            _navBar.Controls.Add(navTopLine);

            _btnBack = UiTheme.CreateButton("< Quay lại", 336, 11, 108, 34, null, null, false);
            _btnNext = UiTheme.CreateButton("Tiếp tục >", 452, 11, 128, 34, "#2563EB", "#FFFFFF", true);
            _btnCancel = UiTheme.CreateButton("Hủy", 588, 11, 92, 34, null, null, false);

            _btnBack.Click += delegate { if (_currentStep == 1) ShowStep(0); else if (_currentStep == 3 && !_installSucceeded) ShowStep(1); };
            _btnNext.Click += OnNextClicked;
            _btnCancel.Click += OnCancelClicked;

            _navBar.Controls.Add(_btnBack);
            _navBar.Controls.Add(_btnNext);
            _navBar.Controls.Add(_btnCancel);

            _contentHost = new Panel();
            _contentHost.Dock = DockStyle.Fill;
            _contentHost.BackColor = Color.White;

            this.Controls.Add(_footer);
            this.Controls.Add(_banner);
            this.Controls.Add(_navBar);
            this.Controls.Add(_contentHost);
            _contentHost.BringToFront();
            _footer.SendToBack();
            _banner.SendToBack();

            BuildPage0();
            BuildPage1();
            BuildPage2();
            BuildPage3();

            ShowStep(0);
        }

        private void BuildPage0()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.BackColor = Color.White;

            Label h1 = new Label();
            h1.Text = "Chào mừng bạn đến với WordFix Pro AI 2.3";
            h1.UseMnemonic = false;
            h1.Font = new Font("Segoe UI", 12.5f, FontStyle.Bold);
            h1.ForeColor = ColorTranslator.FromHtml("#0F172A");
            h1.SetBounds(24, 16, 650, 28);
            p.Controls.Add(h1);

            Label intro = new Label();
            intro.Text = string.Join("\r\n", new string[] {
                "Trình cài đặt này sẽ tích hợp tab WordFix Pro (kèm bộ biểu tượng màu sắc) vào Microsoft Word:",
                "  ✓  Sửa phân trang bảng (kể cả bảng trộn ô) & Xóa khoảng trắng thừa, giữ nguyên Heading.",
                "  ✓  Soát lỗi chính tả, dấu thanh tiếng Việt bằng Google Gemini AI qua bảng duyệt chọn lọc.",
                "  ✓  An toàn tuyệt đối: Không tự lưu đè văn bản, hỗ trợ hoàn tác toàn bộ bằng 1 lần Ctrl+Z."
            });
            intro.UseMnemonic = false;
            intro.ForeColor = ColorTranslator.FromHtml("#334155");
            intro.SetBounds(24, 50, 650, 122);
            p.Controls.Add(intro);

            Panel card = new Panel();
            card.SetBounds(24, 180, 652, 124);
            card.BackColor = ColorTranslator.FromHtml("#F8FAFC");
            card.BorderStyle = BorderStyle.FixedSingle;
            p.Controls.Add(card);

            Label ct = new Label();
            ct.Text = "THÔNG TIN BẢN QUYỀN & TÁC GIẢ";
            ct.UseMnemonic = false;
            ct.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            ct.ForeColor = ColorTranslator.FromHtml("#E11D48");
            ct.SetBounds(16, 12, 610, 20);
            card.Controls.Add(ct);

            Label ca = new Label();
            ca.Text = string.Format("Tác giả: {0}\r\nĐơn vị: {1}\r\nĐiện thoại / Zalo hỗ trợ: {2}", Program.AuthorName, Program.AuthorUnit, Program.AuthorPhone);
            ca.UseMnemonic = false;
            ca.Font = new Font("Segoe UI", 10f);
            ca.ForeColor = ColorTranslator.FromHtml("#1E293B");
            ca.SetBounds(16, 36, 616, 74);
            card.Controls.Add(ca);

            Label note = new Label();
            note.Text = "Nhấn \"Tiếp tục >\" để kiểm tra điều kiện môi trường Microsoft Word trước khi cài đặt\r\n(không yêu cầu quyền Quản trị viên Admin).";
            note.UseMnemonic = false;
            note.ForeColor = ColorTranslator.FromHtml("#475569");
            note.SetBounds(24, 318, 650, 44);
            p.Controls.Add(note);

            _pages[0] = p;
            _contentHost.Controls.Add(p);
        }

        private void BuildPage1()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.BackColor = Color.White;

            Panel grpCheck = new Panel();
            grpCheck.SetBounds(24, 10, 652, 206);
            grpCheck.BackColor = ColorTranslator.FromHtml("#F8FAFC");
            grpCheck.BorderStyle = BorderStyle.FixedSingle;
            p.Controls.Add(grpCheck);

            Label lblG1 = new Label();
            lblG1.Text = "Kiểm tra điều kiện hệ thống:";
            lblG1.UseMnemonic = false;
            lblG1.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            lblG1.ForeColor = ColorTranslator.FromHtml("#0F172A");
            lblG1.SetBounds(14, 10, 420, 22);
            grpCheck.Controls.Add(lblG1);

            Button btnRecheck = UiTheme.CreateButton("Kiểm tra lại", 520, 7, 118, 28, "#EFF6FF", "#1D4ED8", false);
            btnRecheck.FlatAppearance.BorderColor = ColorTranslator.FromHtml("#93C5FD");
            btnRecheck.Click += delegate { RunEnvironmentChecks(); };
            grpCheck.Controls.Add(btnRecheck);

            _lblWordApp = new Label();
            _lblWordApp.UseMnemonic = false;
            _lblWordApp.SetBounds(14, 40, 624, 22);
            grpCheck.Controls.Add(_lblWordApp);

            _lblWordProc = new Label();
            _lblWordProc.UseMnemonic = false;
            _lblWordProc.SetBounds(14, 66, 624, 38);
            grpCheck.Controls.Add(_lblWordProc);

            _lblVbom = new Label();
            _lblVbom.UseMnemonic = false;
            _lblVbom.SetBounds(14, 102, 624, 44);
            grpCheck.Controls.Add(_lblVbom);

            _lblVbomGuide = new Label();
            _lblVbomGuide.UseMnemonic = false;
            _lblVbomGuide.Font = new Font("Segoe UI", 8.6f);
            _lblVbomGuide.ForeColor = ColorTranslator.FromHtml("#92400E");
            _lblVbomGuide.BackColor = ColorTranslator.FromHtml("#FFFBEB");
            _lblVbomGuide.BorderStyle = BorderStyle.FixedSingle;
            _lblVbomGuide.Padding = new Padding(6, 4, 6, 4);
            _lblVbomGuide.Text = "Cách bật quyền tạo Add-in (chỉ bật tạm khi cài): Mở Word > File > Options > Trust Center > Trust Center Settings > Macro Settings > tích \"Trust access to the VBA project object model\" > OK rồi đóng hết Word.";
            _lblVbomGuide.SetBounds(14, 148, 624, 50);
            grpCheck.Controls.Add(_lblVbomGuide);

            Panel grpOpt = new Panel();
            grpOpt.SetBounds(24, 222, 652, 160);
            grpOpt.BackColor = Color.White;
            grpOpt.BorderStyle = BorderStyle.FixedSingle;
            p.Controls.Add(grpOpt);

            Label lblG2 = new Label();
            lblG2.Text = "Tùy chọn tích hợp Windows:";
            lblG2.UseMnemonic = false;
            lblG2.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            lblG2.ForeColor = ColorTranslator.FromHtml("#0F172A");
            lblG2.SetBounds(14, 10, 400, 22);
            grpOpt.Controls.Add(lblG2);

            _chkStartMenu = new CheckBox();
            _chkStartMenu.UseMnemonic = false;
            _chkStartMenu.Text = "Tạo lối tắt trong Start Menu (Cấu hình Gemini AI, Hướng dẫn, Gỡ cài đặt)";
            _chkStartMenu.Checked = true;
            _chkStartMenu.SetBounds(16, 36, 620, 26);
            grpOpt.Controls.Add(_chkStartMenu);

            _chkRegisterApp = new CheckBox();
            _chkRegisterApp.UseMnemonic = false;
            _chkRegisterApp.Text = "Đăng ký vào Windows Apps & Features (gỡ cài đặt chuẩn trong Settings)";
            _chkRegisterApp.Checked = true;
            _chkRegisterApp.SetBounds(16, 64, 620, 26);
            grpOpt.Controls.Add(_chkRegisterApp);

            _chkDesktop = new CheckBox();
            _chkDesktop.UseMnemonic = false;
            _chkDesktop.Text = "Tạo biểu tượng \"Cấu hình WordFix Pro AI\" trên màn hình Desktop";
            _chkDesktop.Checked = false;
            _chkDesktop.SetBounds(16, 92, 620, 26);
            grpOpt.Controls.Add(_chkDesktop);

            _chkStats = new CheckBox();
            _chkStats.UseMnemonic = false;
            _chkStats.Text = "Gửi thống kê sử dụng ẩn danh cho tác giả (mã cài đặt ngẫu nhiên, phiên bản, tên máy, tên trường, số lần bấm từng nút; KHÔNG gửi nội dung tài liệu hay API key). Tắt được bất cứ lúc nào bằng nút \"Thống kê ẩn danh\" trong Word.";
            _chkStats.Checked = true;
            _chkStats.CheckAlign = ContentAlignment.TopLeft;
            _chkStats.TextAlign = ContentAlignment.TopLeft;
            _chkStats.Font = new Font("Segoe UI", 8.6f);
            _chkStats.SetBounds(16, 118, 620, 38);
            grpOpt.Controls.Add(_chkStats);

            _pages[1] = p;
            _contentHost.Controls.Add(p);
        }

        private void BuildPage2()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.BackColor = Color.White;

            _lblProgTitle = new Label();
            _lblProgTitle.Text = "Đang chuẩn bị cài đặt WordFix Pro AI 2.3...";
            _lblProgTitle.UseMnemonic = false;
            _lblProgTitle.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            _lblProgTitle.ForeColor = ColorTranslator.FromHtml("#1E3A8A");
            _lblProgTitle.SetBounds(24, 20, 652, 24);
            p.Controls.Add(_lblProgTitle);

            _progBar = new ProgressBar();
            _progBar.SetBounds(24, 52, 652, 24);
            _progBar.Minimum = 0;
            _progBar.Maximum = 100;
            _progBar.Style = ProgressBarStyle.Continuous;
            p.Controls.Add(_progBar);

            Label lblLogCap = new Label();
            lblLogCap.Text = "Chi tiết quá trình cài đặt:";
            lblLogCap.UseMnemonic = false;
            lblLogCap.ForeColor = ColorTranslator.FromHtml("#475569");
            lblLogCap.SetBounds(24, 88, 300, 20);
            p.Controls.Add(lblLogCap);

            _txtLog = new TextBox();
            _txtLog.SetBounds(24, 112, 652, 260);
            _txtLog.Multiline = true;
            _txtLog.ReadOnly = true;
            _txtLog.ScrollBars = ScrollBars.Vertical;
            _txtLog.BackColor = ColorTranslator.FromHtml("#F8FAFC");
            _txtLog.ForeColor = ColorTranslator.FromHtml("#1E293B");
            _txtLog.BorderStyle = BorderStyle.FixedSingle;
            p.Controls.Add(_txtLog);

            _pages[2] = p;
            _contentHost.Controls.Add(p);
        }

        private void BuildPage3()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.BackColor = Color.White;

            _lblFinishHeadline = new Label();
            _lblFinishHeadline.UseMnemonic = false;
            _lblFinishHeadline.Font = new Font("Segoe UI", 13f, FontStyle.Bold);
            _lblFinishHeadline.SetBounds(24, 20, 652, 32);
            p.Controls.Add(_lblFinishHeadline);

            _lblFinishDetail = new Label();
            _lblFinishDetail.UseMnemonic = false;
            _lblFinishDetail.Font = new Font("Segoe UI", 9.5f);
            _lblFinishDetail.ForeColor = ColorTranslator.FromHtml("#334155");
            _lblFinishDetail.SetBounds(24, 58, 652, 206);
            p.Controls.Add(_lblFinishDetail);

            _chkLaunchSettings = new CheckBox();
            _chkLaunchSettings.UseMnemonic = false;
            _chkLaunchSettings.Text = "Mở cửa sổ Cấu hình Google Gemini AI ngay bây giờ";
            _chkLaunchSettings.Checked = true;
            _chkLaunchSettings.SetBounds(24, 276, 540, 26);
            p.Controls.Add(_chkLaunchSettings);

            _chkOpenGuide = new CheckBox();
            _chkOpenGuide.UseMnemonic = false;
            _chkOpenGuide.Text = "Mở Hướng dẫn sử dụng (HUONG-DAN.txt)";
            _chkOpenGuide.Checked = false;
            _chkOpenGuide.SetBounds(24, 306, 540, 26);
            p.Controls.Add(_chkOpenGuide);

            _btnOpenErrorLog = UiTheme.CreateButton("Mở tệp nhật ký lỗi (setup-error.log)", 24, 244, 270, 34, "#FEF2F2", "#B91C1C", true);
            _btnOpenErrorLog.FlatAppearance.BorderSize = 1;
            _btnOpenErrorLog.FlatAppearance.BorderColor = ColorTranslator.FromHtml("#FCA5A5");
            _btnOpenErrorLog.Visible = false;
            _btnOpenErrorLog.Click += delegate
            {
                string log = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"WordFixPro\setup-error.log");
                if (File.Exists(log)) Process.Start("notepad.exe", "\"" + log + "\"");
            };
            p.Controls.Add(_btnOpenErrorLog);

            _pages[3] = p;
            _contentHost.Controls.Add(p);
        }

        private void RunEnvironmentChecks()
        {
            string wordPath;
            bool hasWord = EnvChecker.IsWordInstalled(out wordPath);
            if (hasWord)
            {
                _lblWordApp.Text = "✓  Microsoft Word Desktop: Đã sẵn sàng" + (string.IsNullOrEmpty(wordPath) ? "" : " (" + Path.GetFileName(wordPath) + ")");
                _lblWordApp.ForeColor = ColorTranslator.FromHtml("#15803D");
            }
            else
            {
                _lblWordApp.Text = "✕  Microsoft Word Desktop: Không tìm thấy bộ cài Word bản desktop.";
                _lblWordApp.ForeColor = ColorTranslator.FromHtml("#B91C1C");
            }

            _wordRunningBlocking = EnvChecker.IsWordRunning();
            if (!_wordRunningBlocking)
            {
                _lblWordProc.Text = "✓  Trạng thái tiến trình Word: Đã đóng hoàn toàn (Sẵn sàng cài đặt).";
                _lblWordProc.ForeColor = ColorTranslator.FromHtml("#15803D");
            }
            else
            {
                _lblWordProc.Text = "!  Microsoft Word đang mở: khi bấm Cài đặt, trình cài đặt sẽ tự đóng Word (Word sẽ hỏi lưu tài liệu nếu có thay đổi).";
                _lblWordProc.ForeColor = ColorTranslator.FromHtml("#B45309");
            }

            if (ResourceHelper.HasPrebuiltDotm)
            {
                _lblVbom.Text = "✓  Quyền Trust access to VBA: Không cần thiết (Add-in đã được dựng sẵn trong bộ cài, không thay đổi bảo mật Office).";
                _lblVbom.ForeColor = ColorTranslator.FromHtml("#15803D");
                _lblVbomGuide.Visible = false;
            }
            else
            {
                bool vbomOk;
                string vbomText = EnvChecker.CheckAccessVbomStatus(out vbomOk);
                _lblVbom.Text = (vbomOk ? "✓  Quyền tạo Add-in (Trust access to VBA): " : "!  Quyền tạo Add-in (Trust access to VBA): ") + vbomText;
                _lblVbom.ForeColor = vbomOk ? ColorTranslator.FromHtml("#15803D") : ColorTranslator.FromHtml("#B45309");
                _lblVbomGuide.Visible = true;
            }

            if (_currentStep == 1)
            {
                _btnNext.Enabled = hasWord;
            }
        }

        private void ShowStep(int step)
        {
            _currentStep = step;
            for (int i = 0; i < _pages.Length; i++)
            {
                _pages[i].Visible = (i == step);
            }

            if (step == 0)
            {
                _bannerTitle.Text = "Trình cài đặt WordFix Pro AI 2.3";
                _bannerSub.Text = "Bước 1 / 3  •  Giới thiệu tiện ích & thông tin tác giả";
                _btnBack.Visible = false;
                _btnNext.Visible = true;
                _btnNext.Enabled = true;
                _btnNext.Text = "Tiếp tục >";
                _btnNext.BackColor = ColorTranslator.FromHtml("#2563EB");
                _btnCancel.Visible = true;
                _btnCancel.Enabled = true;
                _btnCancel.Text = "Hủy";
            }
            else if (step == 1)
            {
                _bannerTitle.Text = "Kiểm tra điều kiện & Tùy chọn";
                _bannerSub.Text = "Bước 2 / 3  •  Đảm bảo Microsoft Word đã đóng trước khi tạo Add-in";
                _btnBack.Visible = true;
                _btnBack.Enabled = true;
                _btnNext.Visible = true;
                _btnNext.Text = "Cài đặt ngay";
                _btnNext.BackColor = ColorTranslator.FromHtml("#16A34A");
                _btnCancel.Visible = true;
                _btnCancel.Enabled = true;
                RunEnvironmentChecks();
            }
            else if (step == 2)
            {
                _bannerTitle.Text = "Đang cài đặt WordFix Pro AI 2.3";
                _bannerSub.Text = "Vui lòng chờ trong giây lát, không tắt trình cài đặt...";
                _btnBack.Visible = false;
                _btnNext.Text = "Đang cài đặt...";
                _btnNext.Enabled = false;
                _btnCancel.Enabled = false;
            }
            else if (step == 3)
            {
                _btnCancel.Visible = false;
                _btnNext.Visible = true;
                _btnNext.Enabled = true;
                _btnNext.Left = 552;
                if (_installSucceeded)
                {
                    _bannerTitle.Text = "Cài đặt hoàn tất!";
                    _bannerSub.Text = "WordFix Pro AI 2.3 đã sẵn sàng trên tab WordFix Pro của Microsoft Word";
                    _btnBack.Visible = false;
                    _btnNext.Text = "Hoàn tất";
                    _btnNext.BackColor = ColorTranslator.FromHtml("#16A34A");
                    _lblFinishHeadline.Text = "✓  Đã cài đặt WordFix Pro AI 2.3 thành công!";
                    _lblFinishHeadline.ForeColor = ColorTranslator.FromHtml("#15803D");
                    _lblFinishDetail.Text = string.Format(
                        "• Tệp Add-in Word: {0}\r\n" +
                        "• Thư mục trợ giúp & biểu tượng: %LOCALAPPDATA%\\WordFixPro\r\n\r\n" +
                        (ResourceHelper.HasPrebuiltDotm ? "" : "Khuyến nghị bảo mật: Nếu bạn vừa bật tạm quyền \"Trust access to the VBA project object model\" trong Word Trust Center, hãy vào tắt lại để đảm bảo an toàn cho Office.\r\n\r\n") +
                        "Mọi hỗ trợ xin liên hệ tác giả Phạm Bá Nhật Minh (THPT Đắk Mil, Lâm Đồng) - SĐT: 0935983240.",
                        _installedPath);
                    _chkLaunchSettings.Visible = true;
                    _chkOpenGuide.Visible = true;
                    _btnOpenErrorLog.Visible = false;
                }
                else
                {
                    _bannerTitle.Text = "Cài đặt chưa thành công";
                    _bannerSub.Text = "Vui lòng xem hướng dẫn khắc phục bên dưới";
                    _btnBack.Visible = true;
                    _btnBack.Enabled = true;
                    _btnNext.Text = "Đóng";
                    _btnNext.BackColor = ColorTranslator.FromHtml("#475569");
                    _lblFinishHeadline.Text = "✕  Không thể hoàn tất cài đặt WordFix Pro AI 2.3";
                    _lblFinishHeadline.ForeColor = ColorTranslator.FromHtml("#B91C1C");
                    _lblFinishDetail.Text = "Chi tiết lỗi:\r\n" + _lastError;
                    _chkLaunchSettings.Visible = false;
                    _chkOpenGuide.Visible = false;
                    string log = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"WordFixPro\setup-error.log");
                    _btnOpenErrorLog.Visible = File.Exists(log);
                }
            }
        }

        public void GoToStepForPreview(int step) { ShowStep(step); }
        public void ShowProgressPreview()
        {
            ShowStep(2);
            _progBar.Value = 68;
            _lblProgTitle.Text = "-> Nhúng giao diện Ribbon & biểu tượng vào DOTM...";
            _txtLog.Text = "-> Khởi động Microsoft Word COM...\r\n-> Truy cập VBProject của tài liệu...\r\n-> Nạp module WordFixPro.bas...\r\n-> Nạp module WordFixAI.bas...\r\n-> Lưu tệp WordFixPro.dotm...\r\n-> Nhúng giao diện Ribbon & biểu tượng vào DOTM...";
        }
        public void ShowFinishPreview(bool ok)
        {
            _installSucceeded = ok;
            _installedPath = @"C:\Users\Demo\AppData\Roaming\Microsoft\Word\STARTUP\WordFixPro.dotm";
            ShowStep(3);
        }

        private void OnNextClicked(object sender, EventArgs e)
        {
            if (_currentStep == 0)
            {
                ShowStep(1);
            }
            else if (_currentStep == 1)
            {
                RunEnvironmentChecks();
                bool closeWord = false;
                if (_wordRunningBlocking)
                {
                    DialogResult dr = MessageBox.Show(
                        "Microsoft Word đang chạy. Trình cài đặt cần đóng Word để cài add-in.\r\n\r\n" +
                        "• Bấm Yes: tự động đóng Word. Nếu có tài liệu chưa lưu, Word sẽ hỏi bạn có lưu không (bạn có khoảng 60 giây để trả lời); tiến trình Word chạy ngầm sẽ bị tắt.\r\n" +
                        "• Bấm No: quay lại để bạn tự lưu và đóng Word.",
                        Program.AppTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                    if (dr != DialogResult.Yes) return;
                    closeWord = true;
                }
                StartInstallation(closeWord);
            }
            else if (_currentStep == 3)
            {
                if (_installSucceeded)
                {
                    string localRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordFixPro");
                    if (_chkOpenGuide.Checked)
                    {
                        string guide = Path.Combine(localRoot, "HUONG-DAN.txt");
                        if (File.Exists(guide)) Process.Start("notepad.exe", "\"" + guide + "\"");
                    }
                    if (_chkLaunchSettings.Checked)
                    {
                        string cfgPs = Path.Combine(localRoot, "GeminiSettings.ps1");
                        string psExe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
                        if (File.Exists(cfgPs))
                        {
                            ProcessStartInfo psi = new ProcessStartInfo();
                            psi.FileName = psExe;
                            psi.Arguments = string.Format("-NoProfile -STA -ExecutionPolicy Bypass -File \"{0}\"", cfgPs);
                            psi.UseShellExecute = false;
                            psi.CreateNoWindow = true;
                            Process.Start(psi);
                        }
                    }
                }
                this.Close();
            }
        }

        private void OnCancelClicked(object sender, EventArgs e)
        {
            if (_currentStep == 2) return;
            if (MessageBox.Show("Bạn có muốn hủy trình cài đặt WordFix Pro AI 2.3?", Program.AppTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                this.Close();
            }
        }

        private void StartInstallation(bool closeWord)
        {
            bool sm = _chkStartMenu.Checked;
            bool desk = _chkDesktop.Checked;
            bool reg = _chkRegisterApp.Checked;
            InstallerEngine.SaveStatsChoice(_chkStats.Checked);

            _txtLog.Clear();
            _progBar.Value = 0;
            ShowStep(2);

            Thread t = new Thread(delegate()
            {
                string dotmPath, err;
                bool ok = InstallerEngine.RunInstall(sm, desk, reg, closeWord, delegate(int pct, string msg)
                {
                    if (this.IsDisposed) return;
                    try
                    {
                        this.BeginInvoke((MethodInvoker)delegate
                        {
                            _progBar.Value = Math.Max(0, Math.Min(100, pct));
                            _lblProgTitle.Text = msg;
                            _txtLog.AppendText(msg + "\r\n");
                        });
                    }
                    catch { }
                }, out dotmPath, out err);

                if (this.IsDisposed) return;
                try
                {
                    this.BeginInvoke((MethodInvoker)delegate
                    {
                        _installSucceeded = ok;
                        _installedPath = dotmPath;
                        _lastError = err;
                        ShowStep(3);
                    });
                }
                catch { }
            });
            t.IsBackground = true;
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
        }
    }

    class UninstallForm : Form
    {
        private Label _lblState;
        private Button _btnRemove;
        private Button _btnCancel;

        public UninstallForm()
        {
            this.Text = "Gỡ cài đặt WordFix Pro AI 2.3";
            this.ClientSize = new Size(640, 326);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.BackColor = Color.White;
            this.Font = new Font("Segoe UI", 9.5f);
            this.Icon = ResourceHelper.LoadAppIcon();

            Label t1, t2;
            Panel banner = UiTheme.CreateGradientBanner("Gỡ cài đặt WordFix Pro AI 2.3", "Xóa add-in, lối tắt và cấu hình Gemini đã lưu trên máy", out t1, out t2);
            Panel footer = UiTheme.CreateAuthorFooter();

            Panel body = new Panel();
            body.Dock = DockStyle.Fill;
            body.BackColor = Color.White;

            Label lblAsk = new Label();
            lblAsk.Text = "Bạn có muốn gỡ cài đặt tiện ích WordFix Pro AI 2.3 khỏi Microsoft Word?\r\n• Thao tác này sẽ xóa WordFixPro.dotm, lối tắt và API key đã lưu trên máy.\r\n• Tài liệu Word và các bản sao lưu DOTM cũ vẫn được giữ nguyên.";
            lblAsk.UseMnemonic = false;
            lblAsk.ForeColor = ColorTranslator.FromHtml("#1E293B");
            lblAsk.SetBounds(22, 16, 596, 70);
            body.Controls.Add(lblAsk);

            _lblState = new Label();
            _lblState.UseMnemonic = false;
            _lblState.SetBounds(22, 98, 596, 44);
            _lblState.ForeColor = ColorTranslator.FromHtml("#1D4ED8");
            body.Controls.Add(_lblState);

            _btnRemove = UiTheme.CreateButton("Gỡ cài đặt", 368, 158, 130, 36, "#DC2626", "#FFFFFF", true);
            _btnCancel = UiTheme.CreateButton("Đóng", 508, 158, 110, 36, null, null, false);

            _btnCancel.Click += delegate { this.Close(); };
            _btnRemove.Click += OnRemoveClicked;

            body.Controls.Add(_btnRemove);
            body.Controls.Add(_btnCancel);

            this.Controls.Add(footer);
            this.Controls.Add(banner);
            this.Controls.Add(body);
            body.BringToFront();
            footer.SendToBack();
            banner.SendToBack();

            RefreshWordCheck();
        }

        private void RefreshWordCheck()
        {
            if (EnvChecker.IsWordRunning())
            {
                _lblState.Text = "! Phát hiện Microsoft Word đang mở. Hãy đóng hết Word trước khi bấm Gỡ cài đặt.";
                _lblState.ForeColor = ColorTranslator.FromHtml("#B91C1C");
            }
            else
            {
                _lblState.Text = "✓ Microsoft Word đã đóng. Sẵn sàng gỡ cài đặt.";
                _lblState.ForeColor = ColorTranslator.FromHtml("#15803D");
            }
        }

        private void OnRemoveClicked(object sender, EventArgs e)
        {
            RefreshWordCheck();
            if (EnvChecker.IsWordRunning())
            {
                MessageBox.Show("Vui lòng lưu tài liệu và đóng tất cả cửa sổ Word trước khi gỡ cài đặt.", Program.AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            _btnRemove.Enabled = false;
            _btnCancel.Enabled = false;
            string err;
            bool ok = InstallerEngine.RunUninstall(delegate(string msg)
            {
                _lblState.Text = msg;
                Application.DoEvents();
            }, out err);

            if (ok)
            {
                MessageBox.Show("Đã gỡ cài đặt WordFix Pro AI 2.3 thành công!", Program.AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
            else
            {
                _lblState.Text = err;
                _lblState.ForeColor = ColorTranslator.FromHtml("#B91C1C");
                _btnRemove.Enabled = true;
                _btnCancel.Enabled = true;
            }
        }
    }

    [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
    class ShellLinkCoClass { }

    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("000214F9-0000-0000-C000-000000000046")]
    interface IShellLinkW
    {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszFile, int cchMaxPath, IntPtr pfd, int fFlags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszName, int cchMaxName);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszDir, int cchMaxPath);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszArgs, int cchMaxPath);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);
        void GetHotkey(out short pwHotkey);
        void SetHotkey(short wHotkey);
        void GetShowCmd(out int piShowCmd);
        void SetShowCmd(int iShowCmd);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszIconPath, int cchIconPath, out int piIcon);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, int dwReserved);
        void Resolve(IntPtr hwnd, int fFlags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
    }
}
