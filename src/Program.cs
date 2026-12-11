using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using FormatPresets;

[assembly: AssemblyVersion(ProductVersion.AssemblyVersion)]
[assembly: AssemblyFileVersion(ProductVersion.FileVersion)]
[assembly: AssemblyInformationalVersion(ProductVersion.DisplayVersion)]

internal static class Program
{
    const string StartupKey = "Software\\Microsoft\\Windows\\CurrentVersion\\Run";
    const string StartupName = "TableFormatPresets";
    static string AppRoot { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets"); } }
    static string Bin { get { return Path.Combine(AppRoot, "bin"); } }
    static string InstalledExe { get { return Path.Combine(Bin, "TableFormatPresets.exe"); } }
    static string DiagnosticPath { get { return Path.Combine(AppRoot, "diagnostics.txt"); } }
    static string StartupShortcut { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Startup), "WPS表格格式预设.lnk"); } }

    [STAThread]
    static int Main(string[] args)
    {
        FloatingNative.EnableDpi();
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            using (var filter = new OfficeMessageFilter()) return Run(args);
        }
        catch (Exception e)
        {
            RuntimeLog.Write("fatal", e.ToString());
            bool background = args.Contains("--watch") || args.Contains("--float");
            if (!background) MessageBox.Show(e.Message + "\n\n诊断报告：\n" + SafeDiagnostic(), "表格格式预设", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 1;
        }
    }

    static int Run(string[] args)
    {
        if (args.Contains("--stop-float")) return FloatingLifetime.Stop() ? 0 : 1;
        if (args.Contains("--install-float") || args.Contains("--install-compatible") || args.Contains("--install") || args.Contains("--repair")) { Install(!args.Contains("--silent")); return 0; }
        if (args.Contains("--uninstall")) { Uninstall(!args.Contains("--silent")); return 0; }
        if (args.Contains("--diagnose")) { string path = WriteDiagnostic(); if (args.Contains("--show-report")) ShowReport(path); return 0; }
        if (args.Contains("--float")) { RuntimeLog.Write("worker", "悬浮组件启动"); FloatingLifetime.Run(); RuntimeLog.Write("worker", "悬浮组件退出"); return 0; }
        if (args.Length == 0 || args.Contains("--watch")) { RuntimeLog.Write("watch", "后台监视启动：" + Assembly.GetExecutingAssembly().Location); FloatingLifetime.Watch(Assembly.GetExecutingAssembly().Location); RuntimeLog.Write("watch", "后台监视退出"); return 0; }
        var store = new Store();
        if (args.Length >= 3 && args[0] == "--preview") store = new Store(args[2]);
        if (args.Contains("--apply"))
        {
            var window = FloatingNative.ForegroundTarget();
            if (window == null || !window.CanShow) throw new InvalidOperationException("请先打开一个实际的 WPS 表格工作簿并选中单元格。WPS 首页或后台预加载进程不会显示悬浮图标。");
            using (var actions = new PresetIconActions(delegate { return FloatingNative.ResolveApplication(window.Handle); }, store)) actions.ApplyDefault();
            return 0;
        }
        if (!args.Contains("--settings") && (args.Length < 2 || args[0] != "--preview")) throw new ArgumentException("未知启动参数。");
        using (var panel = new PresetPanel(null, store))
        {
            if (args.Length >= 2 && args[0] == "--preview")
            {
                panel.ShowInTaskbar = false; panel.Opacity = 0; panel.Show(); Application.DoEvents();
                using (var image = new Bitmap(panel.Width, panel.Height)) { panel.DrawToBitmap(image, new Rectangle(Point.Empty, panel.Size)); image.Save(args[1], System.Drawing.Imaging.ImageFormat.Png); }
                panel.Close(); return 0;
            }
            Application.Run(panel);
        }
        return 0;
    }

    static void RemoveOldRegistration()
    {
        Action<RegistryKey> remove = delegate(RegistryKey root) {
            string[] ids = { "TableFormatPresets.Ribbon", "TableFormatPresets.Connect" };
            foreach (string id in ids)
            {
                foreach (string prefix in new[] { "Software\\Classes\\", "Software\\Microsoft\\Office\\Excel\\Addins\\", "Software\\Kingsoft\\Office\\ET\\Addins\\" }) root.DeleteSubKeyTree(prefix + id, false);
                using (var wl = root.OpenSubKey("Software\\Kingsoft\\Office\\ET\\AddinsWL", true)) if (wl != null) wl.DeleteValue(id, false);
            }
            foreach (string id in new[] { "{5FA72920-C46C-4924-AD50-35C0D24E378B}", "{82BDBE56-3124-4E65-9084-EA17E8FD3528}" }) root.DeleteSubKeyTree("Software\\Classes\\CLSID\\" + id, false);
        };
        using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32)) remove(root);
        if (Environment.Is64BitOperatingSystem) using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64)) remove(root);
    }

    static void Shortcut(string path, string exe, string arguments, string description)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        dynamic shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
        dynamic link = shell.CreateShortcut(path); link.TargetPath = exe; link.Arguments = arguments; link.WorkingDirectory = Bin;
        link.Description = description; link.IconLocation = exe + ",0"; link.Save();
    }

    static void StartWatcher(string executable)
    {
        Process.Start(new ProcessStartInfo(executable, "--watch") { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden });
    }

    static string Hash(string path)
    {
        using (var stream = File.OpenRead(path))
        using (var hash = SHA256.Create()) return BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", "");
    }

    static void CopyWithRetry(string source, string destination)
    {
        Exception last = null;
        for (int attempt = 0; attempt < 5; attempt++)
        {
            try { File.Copy(source, destination, true); if (Hash(source) != Hash(destination)) throw new IOException("复制后的文件校验不一致：" + Path.GetFileName(source)); return; }
            catch (Exception e) { last = e; Thread.Sleep(300); }
        }
        throw new IOException("无法更新 " + Path.GetFileName(destination) + "。请关闭本工具的设置窗口后重试。", last);
    }

    static void Install(bool notify)
    {
        RuntimeLog.Write("install", "开始安装/修复，来源：" + Assembly.GetExecutingAssembly().Location);
        if (!FloatingLifetime.Stop()) throw new IOException("旧的悬浮图标尚未退出，请关闭本工具的设置窗口后重试。不会结束 WPS 或其他软件。");
        string source = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        Directory.CreateDirectory(Bin);
        foreach (string file in new[] { "TableFormatPresets.exe", "FormatPresets.dll", "TableFormatPresets.exe.config" })
        {
            string dest = Path.Combine(Bin, file), src = Path.Combine(source, file);
            if (!File.Exists(src)) { if (file.EndsWith(".config", StringComparison.OrdinalIgnoreCase)) continue; throw new FileNotFoundException("安装包缺少文件", src); }
            if (!String.Equals(Path.GetFullPath(src), Path.GetFullPath(dest), StringComparison.OrdinalIgnoreCase)) CopyWithRetry(src, dest);
        }
        RemoveOldRegistration();
        string startupCommand = "\"" + InstalledExe + "\" --watch";
        using (var key = Registry.CurrentUser.CreateSubKey(StartupKey)) key.SetValue(StartupName, startupCommand, RegistryValueKind.String);
        Shortcut(StartupShortcut, InstalledExe, "--watch", "WPS 表格格式预设后台监视（登录启动备用入口）");
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
        Shortcut(Path.Combine(desktop, "表格格式预设.lnk"), InstalledExe, "--settings", "WPS 表格格式预设设置");
        foreach (string name in new[] { "启动WPS格式图标.lnk", "一键套用表格预设.lnk" }) { string path = Path.Combine(desktop, name); if (File.Exists(path)) File.Delete(path); }
        StartWatcher(InstalledExe);
        var clock = Stopwatch.StartNew();
        while (!FloatingLifetime.IsRunning(FloatingLifetime.WatchMutexName) && clock.ElapsedMilliseconds < 5000) Thread.Sleep(100);
        if (!FloatingLifetime.IsRunning(FloatingLifetime.WatchMutexName)) throw new IOException("后台监视程序未能启动。请打开诊断报告查看原因。");
        string report = WriteDiagnostic();
        RuntimeLog.Write("install", "安装/修复完成");
        if (notify) MessageBox.Show("安装/修复完成，并已验证后台监视程序正在运行。\n\n请注意：必须打开一个实际的 WPS 表格工作簿；仅停留在 WPS 首页或后台预加载状态时不会显示图标。\n\n右键图标 → 设置；左键图标 → 应用默认预设。\n\n诊断报告：\n" + report, "WPS 格式预设 " + ProductVersion.DisplayVersion);
    }

    static void Uninstall(bool notify)
    {
        if (!FloatingLifetime.Stop()) throw new IOException("本工具尚未退出，请关闭设置窗口后重试。不会结束 WPS 或其他软件。");
        using (var key = Registry.CurrentUser.OpenSubKey(StartupKey, true)) if (key != null) key.DeleteValue(StartupName, false);
        if (File.Exists(StartupShortcut)) File.Delete(StartupShortcut);
        RemoveOldRegistration();
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
        foreach (string name in new[] { "表格格式预设.lnk", "启动WPS格式图标.lnk", "一键套用表格预设.lnk" }) { string path = Path.Combine(desktop, name); if (File.Exists(path)) File.Delete(path); }
        RuntimeLog.Write("uninstall", "已移除启动项和快捷方式，保留用户预设");
        if (notify) MessageBox.Show("已停止悬浮图标和后台监视，并移除登录启动项、启动文件夹备用入口及桌面快捷方式。\n预设、诊断报告和日志仍保留。", "WPS 格式预设");
    }

    static string SafeDiagnostic()
    {
        try { return WriteDiagnostic(); }
        catch { return DiagnosticPath; }
    }

    static string WriteDiagnostic()
    {
        Directory.CreateDirectory(AppRoot);
        var text = new StringBuilder();
        text.AppendLine("表格格式预设兼容性诊断");
        text.AppendLine("生成时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
        text.AppendLine("程序版本：" + ProductVersion.DisplayVersion);
        text.AppendLine("系统版本：" + Environment.OSVersion + "；64 位系统=" + Environment.Is64BitOperatingSystem + "；64 位进程=" + Environment.Is64BitProcess);
        text.AppendLine(".NET CLR：" + Environment.Version);
        text.AppendLine("当前程序：" + Assembly.GetExecutingAssembly().Location);
        text.AppendLine("安装目录：" + Bin);
        string runValue = null; using (var key = Registry.CurrentUser.OpenSubKey(StartupKey)) if (key != null) runValue = Convert.ToString(key.GetValue(StartupName));
        text.AppendLine("登录启动项：" + (String.IsNullOrEmpty(runValue) ? "缺失" : runValue));
        text.AppendLine("启动文件夹备用入口：" + (File.Exists(StartupShortcut) ? StartupShortcut : "缺失"));
        text.AppendLine("后台监视：" + (FloatingLifetime.IsRunning(FloatingLifetime.WatchMutexName) ? "正在运行" : "未运行"));
        text.AppendLine("悬浮组件：" + (FloatingLifetime.IsRunning(FloatingLifetime.MutexName) ? "正在运行" : "未运行"));
        int processes = FloatingNative.WpsProcessCount(), windows = FloatingNative.VisibleWpsWindowCount();
        text.AppendLine("WPS 表格进程数：" + processes);
        text.AppendLine("可用的 WPS 表格窗口数：" + windows);
        if (processes > 0 && windows == 0) text.AppendLine("提示：当前只有 WPS 后台预加载进程。请新建或打开一个实际的表格工作簿。");
        List<WpsInstallation> installs = WpsCompatibility.FindInstallations();
        text.AppendLine("检测到的 WPS 安装：" + installs.Count);
        foreach (WpsInstallation install in installs) text.AppendLine("  - " + install);
        text.AppendLine(); text.AppendLine("最近运行日志："); text.AppendLine(RuntimeLog.Tail(80));
        File.WriteAllText(DiagnosticPath, text.ToString(), new UTF8Encoding(true));
        return DiagnosticPath;
    }

    static void ShowReport(string path)
    {
        Process.Start(new ProcessStartInfo("notepad.exe", "\"" + path + "\"") { UseShellExecute = true });
    }
}
