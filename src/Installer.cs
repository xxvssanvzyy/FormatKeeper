using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyVersion(Installer.AssemblyVersion)]
[assembly: AssemblyFileVersion(ProductVersion.FileVersion)]
[assembly: AssemblyInformationalVersion(Installer.AppVersion)]
[assembly: AssemblyProduct("WPS 表格预设")]
[assembly: AssemblyTitle("WPS 表格预设安装程序")]

// Single-file installer/uninstaller for the WPS 表格 "预设" ribbon add-in.
// Requires administrator (HKLM COM registration). Embeds FormatPresets.dll as a resource.
internal static class Installer
{
    const string ProgId = "TableFormatPresets.Ribbon";
    const string ConnectClsid = "{5FA72920-C46C-4924-AD50-35C0D24E378B}";
    const string ServerName = "FormatPresets.Connect";
    const string AssemblyIdentity = "FormatPresets, Version=" + AssemblyVersion + ", Culture=neutral, PublicKeyToken=null";
    internal const string AssemblyVersion = ProductVersion.AssemblyVersion;
    const string RuntimeVersion = "v4.0.30319";
    const string DllResource = "Setup.FormatPresets.dll";
    const string AppName = "WPS 表格预设";
    internal const string AppVersion = ProductVersion.DisplayVersion;
    static readonly string[] BridgeArchitectures = { "x86", "x64" };
    const string ArpKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\TableFormatPresets";
    const string ComServerKey = @"Software\Classes\CLSID\" + ConnectClsid + @"\InprocServer32";
    static readonly Version ReleaseVersion = new Version(AssemblyVersion);

    static string InstallDir;
    static string ProgramFilesDir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "TableFormatPresets"); } }
    static string DllPath { get { return Path.Combine(InstallDir, "FormatPresets." + ProductVersion.PayloadVersion + ".dll"); } }
    static string BridgePath(string arch) { return Path.Combine(InstallDir, "PresetUndoBridge." + ProductVersion.PayloadVersion + "." + arch + ".xll"); }
    static string SetupCopy { get { return Path.Combine(InstallDir, "Setup.exe"); } }
    static string LogPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets", "install.log"); } }

    [STAThread]
    static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        bool uninstall = Array.IndexOf(args, "--uninstall") >= 0;
        bool silent = Array.IndexOf(args, "--silent") >= 0;
        try
        {
            string extra = uninstall ? Uninstall() : Install();
            if (!silent) MessageBox.Show((uninstall
                    ? "已卸载。\n\n请完全关闭并重新打开 WPS 表格，【预设】按钮即会消失。"
                    : "安装完成。\n\n请重新打开 WPS 表格。点击【开始】→【预设】可套用默认预设。套用后，可用 WPS 的撤销按钮或 Ctrl+Z，也可从【预设】右侧菜单选择【撤销上次应用】。\n\n若重启后没出现：文件→选项→信任中心，勾选“启用第三方 COM 加载项”。")
                    + (String.IsNullOrEmpty(extra) ? "" : "\n\n" + extra),
                AppName + " " + AppVersion, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 0;
        }
        catch (Exception e)
        {
            Log("失败：" + e);
            string hint = e is InvalidOperationException ? e.Message : "安装失败：" + e.Message + "\n\n详细日志：\n" + LogPath;
            if (!silent) MessageBox.Show(hint, AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 1;
        }
    }

    // returns an optional extra note appended to the success dialog
    static string Install()
    {
        EnsureAdmin();
        EnsureDotNet();
        InstallDir = FindInstallDir() ?? CreateInstallDir();
        EnsurePayloadsAvailable();
        foreach (string arch in BridgeArchitectures)
            WritePayload(BridgePath(arch), temporary => ExtractResource("Setup.PresetUndoBridge." + arch + ".xll", temporary));
        WritePayload(DllPath, temporary => ExtractResource(DllResource, temporary));
        string self = Process.GetCurrentProcess().MainModule.FileName;
        if (!String.Equals(Path.GetFullPath(self), Path.GetFullPath(SetupCopy), StringComparison.OrdinalIgnoreCase))
            WritePayload(SetupCopy, temporary => File.Copy(self, temporary));
        RegisterCom();
        RegisterAddin();
        RegisterArp();
        CleanupObsoletePayloads();
        Log("安装完成，目录：" + InstallDir);
        return WpsPresent() ? "" : "提示：本机未检测到 WPS Office 的注册信息。请确认已安装 WPS 表格后再重启 WPS 查看【预设】。";
    }

    static string Uninstall()
    {
        InstallDir = FindInstallDir() ?? ProgramFilesDir;
        UnregisterAddin();
        UnregisterCom();
        RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64).DeleteSubKeyTree(ArpKey, false);
        RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32).DeleteSubKeyTree(ArpKey, false);
        DeleteInstallDirLater();
        Log("卸载完成，目录：" + InstallDir);
        return "";
    }

    static string FindInstallDir()
    {
        foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            try
            {
                using (var k = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view).OpenSubKey(ArpKey))
                {
                    string loc = k == null ? null : Convert.ToString(k.GetValue("InstallLocation"));
                    if (!string.IsNullOrEmpty(loc) && Directory.Exists(loc)) return loc;
                }
            }
            catch { }
        return null;
    }

    static string CreateInstallDir()
    {
        try { return Directory.CreateDirectory(ProgramFilesDir).FullName; }
        catch (UnauthorizedAccessException e) { Log(e.Message); }
        catch (IOException e) { Log(e.Message); }
        return Directory.CreateDirectory(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets", "bin")).FullName;
    }

    // ---- preconditions ----
    static void EnsureAdmin()
    {
        try
        {
            using (var id = WindowsIdentity.GetCurrent())
                if (!new WindowsPrincipal(id).IsInRole(WindowsBuiltInRole.Administrator))
                    throw new InvalidOperationException("需要管理员权限：本加载项要写入机器级注册表（HKEY_LOCAL_MACHINE），这是 WPS 可靠加载 .NET 加载项的前提。\n\n请右键安装程序 →“以管理员身份运行”。");
        }
        catch (InvalidOperationException) { throw; }
        catch (Exception e) { Log("管理员检测异常（忽略）：" + e.Message); }
    }
    static void EnsureDotNet()
    {
        foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            try
            {
                using (var k = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view).OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"))
                    if (k != null && Convert.ToInt32(k.GetValue("Release", 0)) >= 378389) return; // .NET 4.5+
            }
            catch { }
        throw new InvalidOperationException("未检测到 .NET Framework 4.5 或更高版本，加载项无法运行。\n\n请先安装 .NET Framework 4.x（控制面板→“启用或关闭 Windows 功能”勾选 .NET Framework 4.x，或从微软官网下载），再重新运行安装。");
    }
    static bool WpsPresent()
    {
        foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                try { using (var k = RegistryKey.OpenBaseKey(hive, view).OpenSubKey(@"Software\Kingsoft\Office")) if (k != null) return true; }
                catch { }
        return false;
    }

    // ---- payload ----
    static void EnsurePayloadsAvailable()
    {
        try
        {
            // Earlier DLL and XLL versions stay in place. Check only files this installation replaces.
            CheckFileAvailable(DllPath);
            foreach (string arch in BridgeArchitectures) CheckFileAvailable(BridgePath(arch));
        }
        catch (IOException)
        {
            throw new InvalidOperationException("WPS 表格正在使用旧版加载项（文件被占用），无法更新。\n\n请先【完全关闭 WPS】——包括右下角托盘里的 WPS 图标，确认任务管理器中已无 wps.exe / et.exe，然后重新运行安装。");
        }
    }
    static void CheckFileAvailable(string path)
    {
        if (!File.Exists(path)) return;
        using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None)) { }
    }
    static void ExtractResource(string resource, string target)
    {
        using (var stream = typeof(Installer).Assembly.GetManifestResourceStream(resource))
        {
            if (stream == null) throw new InvalidOperationException("安装程序缺少内嵌资源 " + resource + "。");
            using (var file = File.Create(target)) stream.CopyTo(file);
        }
    }
    static void WritePayload(string target, Action<string> prepare)
    {
        string temporary = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            prepare(temporary);
            if (File.Exists(target)) File.Replace(temporary, target, null);
            else File.Move(temporary, target);
        }
        finally
        {
            try { File.Delete(temporary); }
            catch (IOException e) { Log(e.Message); }
            catch (UnauthorizedAccessException e) { Log(e.Message); }
        }
    }

    static void CleanupObsoletePayloads()
    {
        try
        {
            if ((File.GetAttributes(InstallDir) & FileAttributes.ReparsePoint) != 0) return;
            var obsoleteDlls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string path in Directory.GetFiles(InstallDir, "FormatPresets*.dll"))
                if (IsObsoleteDll(path) && IsFileAvailable(path)) obsoleteDlls.Add(Path.GetFullPath(path));

            RemoveObsoleteRegistrations(obsoleteDlls);
            var registeredPaths = ReadRegisteredPaths();
            foreach (string path in obsoleteDlls)
                if (!registeredPaths.Contains(path)) DeleteObsoleteFile(path);

            foreach (string path in Directory.GetFiles(InstallDir, "PresetUndoBridge.*.xll"))
                if (IsObsoleteBridge(path, registeredPaths)) DeleteObsoleteFile(path);
        }
        catch (Exception e) { Log("暂未完成旧版本清理：" + e.Message); }
    }

    static bool IsObsoleteDll(string path)
    {
        AssemblyName identity = ReadAssemblyName(path);
        if (identity == null || identity.Name != "FormatPresets" || identity.Version >= ReleaseVersion) return false;
        string fileName = Path.GetFileName(path);
        return SamePath(fileName, "FormatPresets.dll") || SamePath(fileName, "FormatPresets.v9.dll")
            || SamePath(fileName, "FormatPresets." + identity.Version.ToString(3) + ".dll");
    }

    static bool IsObsoleteBridge(string path, HashSet<string> registeredPaths)
    {
        AssemblyName identity = ReadAssemblyName(path);
        if (identity == null || identity.Name != "PresetUndoBridge") return false;
        string fileName = Path.GetFileName(path);
        foreach (string arch in BridgeArchitectures)
        {
            string suffix = "." + arch + ".xll";
            if (SamePath(fileName, "PresetUndoBridge" + suffix))
            {
                // A loaded DLL can be locked even before it loads its companion bridge.
                foreach (string dll in new[] { "FormatPresets.1.3.5.dll", "FormatPresets.dll", "FormatPresets.v9.dll" })
                {
                    string legacyDll = Path.GetFullPath(Path.Combine(InstallDir, dll));
                    if (File.Exists(legacyDll) || registeredPaths.Contains(legacyDll)) return false;
                }
                return true;
            }
            const string prefix = "PresetUndoBridge.";
            if (!fileName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                !fileName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) continue;
            string versionText = fileName.Substring(prefix.Length, fileName.Length - prefix.Length - suffix.Length);
            Version version;
            if (!Version.TryParse(versionText, out version) || version.Build < 0 || version.Revision >= 0 ||
                version.ToString(3) != versionText || version >= new Version(ProductVersion.PayloadVersion)) return false;
            string companion = Path.GetFullPath(Path.Combine(InstallDir, "FormatPresets." + versionText + ".dll"));
            return !File.Exists(companion) && !registeredPaths.Contains(companion);
        }
        return false;
    }

    static AssemblyName ReadAssemblyName(string path)
    {
        try
        {
            if ((File.GetAttributes(path) & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0) return null;
            return AssemblyName.GetAssemblyName(path);
        }
        catch (IOException) { return null; }
        catch (BadImageFormatException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
    }

    static bool IsFileAvailable(string path)
    {
        try { CheckFileAvailable(path); return true; }
        catch (IOException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
    }

    static void DeleteObsoleteFile(string path)
    {
        if (!IsFileAvailable(path)) return;
        try
        {
            File.Delete(path);
            Log("已清理旧版文件 " + Path.GetFileName(path));
        }
        catch (IOException e) { Log(e.Message); }
        catch (UnauthorizedAccessException e) { Log(e.Message); }
    }

    static void RemoveObsoleteRegistrations(HashSet<string> obsoleteDlls)
    {
        ForBothViews(RegistryHive.LocalMachine, root =>
        {
            using (var server = root.OpenSubKey(ComServerKey, true))
            {
                if (server == null || !SamePath(RegisteredPath(server), Path.GetFullPath(DllPath))) return;
                foreach (string keyName in server.GetSubKeyNames())
                {
                    Version version;
                    if (!Version.TryParse(keyName, out version) || version >= ReleaseVersion) continue;
                    bool obsolete;
                    using (var entry = server.OpenSubKey(keyName))
                        obsolete = entry != null && entry.SubKeyCount == 0 &&
                            String.Equals(entry.GetValue("Class") as string, ServerName, StringComparison.Ordinal) &&
                            obsoleteDlls.Contains(RegisteredPath(entry));
                    if (obsolete) server.DeleteSubKey(keyName, false);
                }
            }
        });
    }

    static HashSet<string> ReadRegisteredPaths()
    {
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Action<RegistryKey> read = root =>
        {
            using (var server = root.OpenSubKey(ComServerKey))
            {
                if (server == null) return;
                paths.Add(RegisteredPath(server));
                foreach (string keyName in server.GetSubKeyNames())
                    using (var entry = server.OpenSubKey(keyName)) if (entry != null) paths.Add(RegisteredPath(entry));
            }
        };
        ForBothViews(RegistryHive.LocalMachine, read);
        ForBothViews(RegistryHive.CurrentUser, read);
        return paths;
    }

    static string RegisteredPath(RegistryKey key)
    {
        Uri uri;
        string value = key.GetValue("CodeBase") as string;
        return Uri.TryCreate(value, UriKind.Absolute, out uri) && uri.IsFile ? Path.GetFullPath(uri.LocalPath) : null;
    }

    static bool SamePath(string left, string right) { return String.Equals(left, right, StringComparison.OrdinalIgnoreCase); }

    // ---- COM registration (HKLM, both 32/64-bit views) ----
    static void RegisterCom()
    {
        string codeBase = "file:///" + DllPath.Replace('\\', '/');
        Action<RegistryKey> write = root =>
        {
            using (var pk = root.CreateSubKey("Software\\Classes\\" + ProgId))
            {
                pk.SetValue(null, ServerName);
                using (var c = pk.CreateSubKey("CLSID")) c.SetValue(null, ConnectClsid);
            }
            WriteClass(root, ConnectClsid, ServerName, ProgId, codeBase);
        };
        ForBothViews(RegistryHive.LocalMachine, write);
    }
    static void UnregisterCom()
    {
        Action<RegistryKey> del = root =>
        {
            root.DeleteSubKeyTree("Software\\Classes\\" + ProgId, false);
            root.DeleteSubKeyTree("Software\\Classes\\CLSID\\" + ConnectClsid, false);
        };
        ForBothViews(RegistryHive.LocalMachine, del);
    }
    static void WriteClass(RegistryKey root, string clsid, string server, string progId, string codeBase)
    {
        using (var k = root.CreateSubKey("Software\\Classes\\CLSID\\" + clsid))
        {
            k.SetValue(null, server);
            using (var i = k.CreateSubKey("InprocServer32"))
            {
                i.SetValue(null, "mscoree.dll");
                i.SetValue("ThreadingModel", "Both");
                SetValue(i, codeBase);
                using (var v = i.CreateSubKey(AssemblyVersion)) SetValue(v, codeBase);
            }
            using (var p = k.CreateSubKey("ProgId")) p.SetValue(null, progId);
            using (k.CreateSubKey(@"Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}")) { }
        }
    }
    static void SetValue(RegistryKey inproc, string codeBase)
    {
        inproc.SetValue("Class", ServerName);
        inproc.SetValue("Assembly", AssemblyIdentity);
        inproc.SetValue("RuntimeVersion", RuntimeVersion);
        inproc.SetValue("CodeBase", codeBase);
    }

    // ---- WPS add-in load keys + personal whitelist (HKLM + HKCU, both views) ----
    static void RegisterAddin()
    {
        Action<RegistryKey> write = root =>
        {
            foreach (string prefix in new[] { @"Software\Microsoft\Office\Excel\Addins\", @"Software\Kingsoft\Office\ET\Addins\" })
            {
                using (var a = root.CreateSubKey(prefix + ProgId))
                {
                    a.SetValue("FriendlyName", "表格预设");
                    a.SetValue("Description", "WPS 表格格式预设");
                    a.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    a.SetValue("CommandLineSafe", 1, RegistryValueKind.DWord);
                }
            }
            foreach (string wl in new[] { @"Software\Kingsoft\Office\ET\AddinsWL", @"Software\Microsoft\Office\Excel\AddinsWL" })
                using (var key = root.CreateSubKey(wl)) key.SetValue(ProgId, "", RegistryValueKind.String);
        };
        ForBothViews(RegistryHive.LocalMachine, write);
        ForBothViews(RegistryHive.CurrentUser, write);
    }
    static void UnregisterAddin()
    {
        Action<RegistryKey> del = root =>
        {
            foreach (string prefix in new[] { @"Software\Microsoft\Office\Excel\Addins\", @"Software\Kingsoft\Office\ET\Addins\" })
                root.DeleteSubKeyTree(prefix + ProgId, false);
            foreach (string wl in new[] { @"Software\Kingsoft\Office\ET\AddinsWL", @"Software\Microsoft\Office\Excel\AddinsWL" })
                using (var key = root.OpenSubKey(wl, true)) if (key != null) key.DeleteValue(ProgId, false);
        };
        ForBothViews(RegistryHive.LocalMachine, del);
        ForBothViews(RegistryHive.CurrentUser, del);
    }

    // ---- Add/Remove Programs entry ----
    static void RegisterArp()
    {
        long bytes = 0; try { bytes = new FileInfo(DllPath).Length + new FileInfo(SetupCopy).Length; } catch { }
        using (var k = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64).CreateSubKey(ArpKey))
        {
            k.SetValue("DisplayName", AppName + " " + AppVersion);
            k.SetValue("Publisher", "TableFormatPresets");
            k.SetValue("DisplayVersion", AppVersion);
            k.SetValue("InstallLocation", InstallDir);
            k.SetValue("DisplayIcon", DllPath);
            k.SetValue("UninstallString", "\"" + SetupCopy + "\" --uninstall");
            k.SetValue("QuietUninstallString", "\"" + SetupCopy + "\" --uninstall --silent");
            k.SetValue("NoModify", 1, RegistryValueKind.DWord);
            k.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            k.SetValue("EstimatedSize", (int)(bytes / 1024), RegistryValueKind.DWord);
        }
    }

    static void ForBothViews(RegistryHive hive, Action<RegistryKey> action)
    {
        using (var r32 = RegistryKey.OpenBaseKey(hive, RegistryView.Registry32)) action(r32);
        using (var r64 = RegistryKey.OpenBaseKey(hive, RegistryView.Registry64)) action(r64);
    }

    static void Log(string message)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(LogPath));
            File.AppendAllText(LogPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine, new UTF8Encoding(true));
        }
        catch { }
    }

    // The uninstaller runs from InstallDir\Setup.exe, so it cannot delete itself directly.
    static void DeleteInstallDirLater()
    {
        try
        {
            string dir = InstallDir;
            if (!Directory.Exists(dir) || !File.Exists(DllPath)) return; // only touch a folder that actually holds the add-in
            string cmd = "/c ping 127.0.0.1 -n 3 >nul & del /f /q \"" + SetupCopy + "\" & rmdir /s /q \"" + dir + "\"";
            Process.Start(new ProcessStartInfo("cmd.exe", cmd) { CreateNoWindow = true, UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden });
        }
        catch { }
    }
}
