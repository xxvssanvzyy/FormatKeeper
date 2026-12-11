using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace FormatPresets
{
    public static class RuntimeLog
    {
        static readonly object Gate = new object();
        public static string Folder { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets", "logs"); } }
        public static string PathName { get { return Path.Combine(Folder, "runtime.log"); } }

        public static void Write(string area, string message)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(Folder);
                    if (File.Exists(PathName) && new FileInfo(PathName).Length > 512 * 1024)
                    {
                        string previous = PathName + ".old";
                        if (File.Exists(previous)) File.Delete(previous);
                        File.Move(PathName, previous);
                    }
                    File.AppendAllText(PathName, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " [" + area + "] " + message + Environment.NewLine);
                }
            }
            catch { }
        }

        public static string Tail(int maximumLines)
        {
            try
            {
                if (!File.Exists(PathName)) return "（尚无运行日志）";
                string[] lines = File.ReadAllLines(PathName);
                int start = Math.Max(0, lines.Length - maximumLines);
                return String.Join(Environment.NewLine, new ArraySegment<string>(lines, start, lines.Length - start).ToArray());
            }
            catch (Exception e) { return "读取日志失败：" + e.Message; }
        }
    }

    public sealed class WpsInstallation
    {
        public string Root;
        public string EtPath;
        public string Architecture;
        public string Version;
        public override string ToString()
        {
            return (String.IsNullOrEmpty(Version) ? "未知版本" : Version) + " / " + (String.IsNullOrEmpty(Architecture) ? "未知架构" : Architecture) + " / " + EtPath;
        }
    }

    public static class WpsCompatibility
    {
        static void Add(List<WpsInstallation> list, HashSet<string> seen, string root, string architecture)
        {
            if (String.IsNullOrWhiteSpace(root)) return;
            try
            {
                root = Path.GetFullPath(Environment.ExpandEnvironmentVariables(root.Trim().Trim('"')));
                string office = String.Equals(Path.GetFileName(root), "office6", StringComparison.OrdinalIgnoreCase) ? root : Path.Combine(root, "office6");
                string et = Path.Combine(office, "et.exe");
                if (!File.Exists(et) || !seen.Add(et)) return;
                FileVersionInfo version = FileVersionInfo.GetVersionInfo(et);
                list.Add(new WpsInstallation { Root = root, EtPath = et, Architecture = architecture, Version = version.FileVersion });
            }
            catch { }
        }

        static void AddRegistry(List<WpsInstallation> list, HashSet<string> seen, RegistryHive hive, RegistryView view)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey("Software\\Kingsoft\\Office\\6.0\\Common"))
                    if (key != null) Add(list, seen, Convert.ToString(key.GetValue("InstallRoot")), Convert.ToString(key.GetValue("Architecture")));
            }
            catch { }
        }

        static void AddFolder(List<WpsInstallation> list, HashSet<string> seen, string parent)
        {
            try
            {
                if (!Directory.Exists(parent)) return;
                Add(list, seen, parent, null);
                foreach (string child in Directory.GetDirectories(parent)) Add(list, seen, child, null);
            }
            catch { }
        }

        public static List<WpsInstallation> FindInstallations()
        {
            var list = new List<WpsInstallation>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                AddRegistry(list, seen, hive, RegistryView.Registry32);
                if (Environment.Is64BitOperatingSystem) AddRegistry(list, seen, hive, RegistryView.Registry64);
            }
            AddFolder(list, seen, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Kingsoft", "WPS Office"));
            AddFolder(list, seen, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Kingsoft", "WPS Office"));
            if (Environment.Is64BitOperatingSystem) AddFolder(list, seen, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Kingsoft", "WPS Office"));
            return list;
        }
    }
}
