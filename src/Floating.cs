using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace FormatPresets
{
    [DataContract]
    public sealed class FloatingPreferences
    {
        [DataMember] public bool Pinned = true;
        [DataMember] public bool CustomPosition;
        [DataMember] public double Right = 12;
        [DataMember] public double Top = 82;
        public void Validate()
        {
            if (Double.IsNaN(Right) || Double.IsInfinity(Right) || Double.IsNaN(Top) || Double.IsInfinity(Top) || Right < 0 || Top < 0 || Right > 100000 || Top > 100000)
                throw new InvalidDataException("悬浮图标位置无效。");
        }
    }
    public sealed class FloatingPreferencesStore
    {
        readonly string path;
        public FloatingPreferencesStore() : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets", "floating.json")) { }
        public FloatingPreferencesStore(string file) { path = file; }
        public FloatingPreferences Load()
        {
            if (!File.Exists(path)) return new FloatingPreferences();
            var value = Json.Read<FloatingPreferences>(File.ReadAllBytes(path)); value.Validate(); return value;
        }
        public void Save(FloatingPreferences value)
        {
            value.Validate(); Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path)));
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try { File.WriteAllBytes(temp, Json.Bytes(value)); if (File.Exists(path)) File.Replace(temp, path, path + ".bak"); else File.Move(temp, path); }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
    }
    public sealed class FloatingTarget
    {
        public IntPtr Handle;
        public bool IsWps, Visible = true, Enabled = true, Minimized;
        public Rectangle ClientBounds;
        public int Dpi = 96;
        public bool CanShow { get { return IsWps && Visible && Enabled && !Minimized && ClientBounds.Width >= 80 && ClientBounds.Height >= 80; } }
    }
    public static class FloatingLayout
    {
        public static Rectangle Place(Rectangle client, FloatingPreferences preferences, int dpi)
        {
            double scale = Math.Max(96, dpi) / 96.0; int size = (int)Math.Round(48 * scale);
            int x = client.Right - size - (int)Math.Round(preferences.Right * scale), y = client.Top + (int)Math.Round(preferences.Top * scale);
            x = Math.Max(client.Left, Math.Min(x, client.Right - size)); y = Math.Max(client.Top, Math.Min(y, client.Bottom - size));
            return new Rectangle(x, y, size, size);
        }
        public static Rectangle Clamp(Rectangle bounds, Rectangle client)
        {
            return new Rectangle(Math.Max(client.Left, Math.Min(bounds.X, client.Right - bounds.Width)), Math.Max(client.Top, Math.Min(bounds.Y, client.Bottom - bounds.Height)), bounds.Width, bounds.Height);
        }
    }
    public static class FloatingNative
    {
        const int OwnerIndex = -8;
        [StructLayout(LayoutKind.Sequential)] struct Rect { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)] struct PointNative { public int X, Y; }
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr hwnd, out Rect rect);
        [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr hwnd, ref PointNative point);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hwnd, StringBuilder text, int maximum);
        [DllImport("user32.dll")] static extern uint GetDpiForWindow(IntPtr hwnd);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] static extern IntPtr SetWindowLongPtr64(IntPtr hwnd, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")] static extern int SetWindowLong32(IntPtr hwnd, int index, int value);
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [DllImport("shcore.dll")] static extern int SetProcessDpiAwareness(int awareness);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern bool QueryFullProcessImageName(IntPtr process, int flags, StringBuilder text, ref int length);
        [DllImport("kernel32.dll")] static extern IntPtr OpenProcess(uint access, bool inherit, uint pid);
        [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
        delegate bool EnumChildProc(IntPtr child, IntPtr parameter);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr hwnd, EnumChildProc callback, IntPtr parameter);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumChildProc callback, IntPtr parameter);
        [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out object result);
        enum WpsHostKind { None, LegacyEt, UnifiedWps }
        static readonly Dictionary<string, WpsHostKind> pathCache = new Dictionary<string, WpsHostKind>(StringComparer.OrdinalIgnoreCase);
        public static void EnableDpi()
        {
            try { if (SetProcessDpiAwareness(2) == 0) return; } catch { }
            try { SetProcessDPIAware(); } catch { }
        }
        public static uint ProcessId(IntPtr hwnd) { uint value; GetWindowThreadProcessId(hwnd, out value); return value; }
        public static void SetOwner(IntPtr hwnd, IntPtr owner)
        {
            if (IntPtr.Size == 8) SetWindowLongPtr64(hwnd, OwnerIndex, owner); else SetWindowLong32(hwnd, OwnerIndex, owner.ToInt32());
        }
        public static bool IsWpsPath(string path, string company, string product)
        {
            if (!String.Equals(Path.GetFileName(path), "et.exe", StringComparison.OrdinalIgnoreCase)) return false;
            return HasWpsIdentity(path, company, product);
        }
        public static bool IsWpsContainerPath(string path, string company, string product)
        {
            if (!String.Equals(Path.GetFileName(path), "wps.exe", StringComparison.OrdinalIgnoreCase)) return false;
            return HasWpsIdentity(path, company, product);
        }
        static bool HasWpsIdentity(string path, string company, string product)
        {
            string description = (company ?? "") + " " + (product ?? "");
            bool trustedMetadata = description.IndexOf("Kingsoft", StringComparison.OrdinalIgnoreCase) >= 0 || description.IndexOf("WPS", StringComparison.OrdinalIgnoreCase) >= 0 || description.Contains("金山");
            string normalized = (path ?? "").Replace('/', '\\');
            bool trustedLocation = normalized.IndexOf("\\Kingsoft\\WPS Office\\", StringComparison.OrdinalIgnoreCase) >= 0;
            return trustedMetadata || trustedLocation;
        }
        static WpsHostKind HostKind(uint pid)
        {
            WpsHostKind result = WpsHostKind.None; IntPtr process = OpenProcess(0x1000, false, pid);
            try
            {
                if (process != IntPtr.Zero)
                {
                    var text = new StringBuilder(32768); int length = text.Capacity;
                    if (QueryFullProcessImageName(process, 0, text, ref length))
                    {
                        string path = text.ToString();
                        WpsHostKind cached; if (pathCache.TryGetValue(path, out cached)) return cached;
                        var version = FileVersionInfo.GetVersionInfo(path);
                        if (IsWpsPath(path, version.CompanyName, version.ProductName)) result = WpsHostKind.LegacyEt;
                        else if (IsWpsContainerPath(path, version.CompanyName, version.ProductName)) result = WpsHostKind.UnifiedWps;
                        if (pathCache.Count >= 64) pathCache.Clear(); pathCache[path] = result;
                    }
                }
            }
            catch { }
            finally { if (process != IntPtr.Zero) CloseHandle(process); }
            return result;
        }
        static bool HasClass(IntPtr hwnd, string expected)
        {
            var text = new StringBuilder(128);
            return GetClassName(hwnd, text, text.Capacity) > 0 && String.Equals(text.ToString(), expected, StringComparison.OrdinalIgnoreCase);
        }
        static bool HasSpreadsheetSurface(IntPtr hwnd, WpsHostKind kind)
        {
            if (kind == WpsHostKind.LegacyEt) return true;
            if (kind != WpsHostKind.UnifiedWps) return false;
            if (HasClass(hwnd, "EXCEL7")) return true;
            bool found = false; int visited = 0;
            EnumChildWindows(hwnd, delegate(IntPtr child, IntPtr unused) {
                if (++visited > 500) return false;
                if (HasClass(child, "EXCEL7")) { found = true; return false; }
                return true;
            }, IntPtr.Zero);
            return found;
        }
        static bool IsSpreadsheetWindow(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero || !IsWindow(hwnd)) return false;
            WpsHostKind kind = HostKind(ProcessId(hwnd));
            return HasSpreadsheetSurface(hwnd, kind);
        }
        static HashSet<uint> WpsProcessIds()
        {
            var ids = new HashSet<uint>();
            foreach (var process in Process.GetProcessesByName("et"))
                using (process) { try { if (HostKind((uint)process.Id) == WpsHostKind.LegacyEt) ids.Add((uint)process.Id); } catch { } }
            var unified = new HashSet<uint>();
            foreach (var process in Process.GetProcessesByName("wps"))
                using (process) { try { if (HostKind((uint)process.Id) == WpsHostKind.UnifiedWps) unified.Add((uint)process.Id); } catch { } }
            if (unified.Count != 0) EnumWindows(delegate(IntPtr hwnd, IntPtr unused) {
                uint pid = ProcessId(hwnd);
                if (unified.Contains(pid) && HasSpreadsheetSurface(hwnd, WpsHostKind.UnifiedWps)) ids.Add(pid);
                return true;
            }, IntPtr.Zero);
            return ids;
        }
        public static int WpsProcessCount() { return WpsProcessIds().Count; }
        public static int VisibleWpsWindowCount()
        {
            var ids = WpsProcessIds();
            if (ids.Count == 0) return 0;
            int found = 0;
            EnumWindows(delegate(IntPtr hwnd, IntPtr unused) {
                if (!ids.Contains(ProcessId(hwnd)) || !IsWindowVisible(hwnd) || !IsSpreadsheetWindow(hwnd)) return true;
                Rect rect;
                if (GetClientRect(hwnd, out rect) && rect.Right - rect.Left >= 80 && rect.Bottom - rect.Top >= 80) found++;
                return true;
            }, IntPtr.Zero);
            return found;
        }
        public static bool HasWpsWindows() { return VisibleWpsWindowCount() > 0; }
        public static FloatingTarget ReadTarget(IntPtr handle)
        {
            if (handle == IntPtr.Zero || !IsWindow(handle)) return null;
            IntPtr root = GetAncestor(handle, 3); if (root != IntPtr.Zero) handle = root;
            if (!IsSpreadsheetWindow(handle)) return null;
            Rect rect; var point = new PointNative(); if (!GetClientRect(handle, out rect) || !ClientToScreen(handle, ref point)) return null;
            int dpi = 96; try { dpi = (int)GetDpiForWindow(handle); } catch { }
            return new FloatingTarget { Handle = handle, IsWps = true, Visible = IsWindowVisible(handle), Enabled = IsWindowEnabled(handle), Minimized = IsIconic(handle), Dpi = dpi < 96 ? 96 : dpi,
                ClientBounds = new Rectangle(point.X, point.Y, rect.Right - rect.Left, rect.Bottom - rect.Top) };
        }
        public static FloatingTarget ForegroundTarget()
        {
            IntPtr foreground = GetForegroundWindow();
            return ReadTarget(GetAncestor(foreground, 3));
        }
        static bool MatchesApplication(object application, IntPtr target)
        {
            try
            {
                IntPtr actual = new IntPtr(Convert.ToInt64(((dynamic)application).Hwnd));
                uint actualPid = ProcessId(actual), targetPid = ProcessId(target);
                if (actual == target) return actualPid == targetPid;
                if (GetAncestor(actual, 3) != target) return false;
                if (actualPid == targetPid) return true;
                // WPS 12.1 unified mode owns the visible workbook in wps.exe while
                // the EXCEL7 automation window and Application object live in et.exe.
                return HostKind(targetPid) == WpsHostKind.UnifiedWps && HostKind(actualPid) == WpsHostKind.LegacyEt;
            }
            catch { return false; }
        }
        static object NativeApplication(IntPtr hwnd, IntPtr target)
        {
            object native; Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
            try
            {
                if (AccessibleObjectFromWindow(hwnd, 0xFFFFFFF0, ref iid, out native) >= 0 && native != null)
                {
                    dynamic app = ((dynamic)native).Application;
                    if (MatchesApplication(app,target)) return app;
                }
            }
            catch { }
            return null;
        }
        public static object ResolveApplication(IntPtr target)
        {
            var window = ReadTarget(target); if (window == null || !window.CanShow) throw new InvalidOperationException("请先打开 WPS 表格，并选中要套用的单元格。");
            foreach (var host in Host.Find())
            {
                if (MatchesApplication(host.App,target)) return host.App;
            }
            object result = NativeApplication(target, target);
            if (result != null) { RuntimeLog.Write("bind", "已从 WPS 根窗口连接表格接口"); return result; }
            int visited = 0;
            EnumChildWindows(target, delegate(IntPtr child, IntPtr parameter) { if (++visited > 100) return false; result = NativeApplication(child, target); return result == null; }, IntPtr.Zero);
            if (result != null) { RuntimeLog.Write("bind", "已从 WPS 子窗口连接表格接口，检查窗口数=" + visited); return result; }
            RuntimeLog.Write("bind", "连接表格接口失败，目标进程=" + ProcessId(target) + "，检查窗口数=" + visited);
            throw new InvalidOperationException("已找到 WPS 窗口，但未连接到表格接口。请结束单元格编辑后重试，并让本工具与 WPS 以相同用户和权限运行。多个独立 WPS 进程可能需要关闭多余实例。");
        }
    }
    public static class FloatingLifetime
    {
        static string Suffix { get { return System.Security.Principal.WindowsIdentity.GetCurrent().User.Value; } }
        public static string MutexName { get { return "Local\\TableFormatPresets.Float." + Suffix; } }
        public static string StopName { get { return "Local\\TableFormatPresets.Float.Stop." + Suffix; } }
        public static string WatchMutexName { get { return MutexName + ".Launcher"; } }
        public static string WatchStopName { get { return StopName + ".Launcher"; } }
        public static bool IsRunning(string name)
        {
            try { using (var mutex = Mutex.OpenExisting(name)) return true; }
            catch (WaitHandleCannotBeOpenedException) { return false; }
        }
        public static bool Stop()
        {
            return StopOne(WatchStopName, WatchMutexName) && StopOne(StopName, MutexName);
        }
        static bool StopOne(string stopName, string mutexName)
        {
            var clock = Stopwatch.StartNew();
            while (true)
            {
                try { using (var signal = EventWaitHandle.OpenExisting(stopName)) signal.Set(); break; }
                catch (WaitHandleCannotBeOpenedException)
                {
                    if (!IsRunning(mutexName)) return true;
                    if (clock.ElapsedMilliseconds >= 1000) return false;
                    Thread.Sleep(50);
                }
            }
            try
            {
                using (var mutex = Mutex.OpenExisting(mutexName))
                {
                    bool acquired; try { acquired = mutex.WaitOne(4000); } catch (AbandonedMutexException) { acquired = true; }
                    if (acquired) mutex.ReleaseMutex(); return acquired;
                }
            }
            catch (WaitHandleCannotBeOpenedException) { return true; }
        }
        public static void Run()
        {
            if (!FloatingNative.HasWpsWindows()) { RuntimeLog.Write("worker", "未发现可见的 WPS 表格编辑窗口，悬浮组件暂不启动"); return; }
            bool created;
            using (var mutex = new Mutex(true, MutexName, out created))
            {
                if (!created) { RuntimeLog.Write("worker", "已有悬浮组件实例，退出重复实例"); return; }
                try { using (var context = new FloatingContext(new Store(), new FloatingPreferencesStore(), null, null)) Application.Run(context); }
                finally { mutex.ReleaseMutex(); }
            }
        }
        public static void Watch(string executable)
        {
            bool created;
            using (var mutex = new Mutex(true, WatchMutexName, out created))
            {
                if (!created) { RuntimeLog.Write("watch", "已有后台监视实例，退出重复实例"); return; }
                try
                {
                    using (var signal = new EventWaitHandle(false, EventResetMode.ManualReset, WatchStopName))
                    using (var context = new WpsLauncherContext(FloatingNative.HasWpsWindows,
                        delegate { return IsRunning(MutexName); },
                        delegate { Process.Start(new ProcessStartInfo(executable, "--float") { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden }); },
                        delegate { return signal.WaitOne(0); })) Application.Run(context);
                }
                finally { mutex.ReleaseMutex(); }
            }
        }
    }
    // Only observes WPS window existence. No foreign process injection, input hooks or file associations.
    public sealed class WpsLauncherContext : ApplicationContext
    {
        readonly Func<bool> windows, running, stopped;
        readonly Action start;
        readonly System.Windows.Forms.Timer timer;
        DateTime nextAttempt;
        public WpsLauncherContext(Func<bool> hasWindows, Func<bool> isRunning, Action startWorker, Func<bool> stopRequested)
        {
            windows = hasWindows; running = isRunning; start = startWorker; stopped = stopRequested;
            timer = new System.Windows.Forms.Timer { Interval = 1000 }; timer.Tick += delegate { CheckNow(); }; timer.Start(); CheckNow();
        }
        public void CheckNow()
        {
            if (stopped()) { ExitThread(); return; }
            if (DateTime.UtcNow < nextAttempt || !windows() || running()) return;
            nextAttempt = DateTime.UtcNow.AddSeconds(2);
            try { RuntimeLog.Write("watch", "发现可见的 WPS 表格窗口，启动悬浮组件"); start(); }
            catch (Exception e) { RuntimeLog.Write("watch", "启动悬浮组件失败：" + e.Message); nextAttempt = DateTime.UtcNow.AddSeconds(10); }
        }
        protected override void Dispose(bool disposing) { if (disposing) { timer.Stop(); timer.Dispose(); } base.Dispose(disposing); }
    }
    public sealed class FloatingSurface : Form
    {
        public new readonly PresetIconControl Icon;
        public FloatingSurface(PresetIconActions actions)
        {
            FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None; ClientSize = new Size(48, 48); Text = "WPS 格式预设悬浮图标";
            Icon = new PresetIconControl(actions) { Dock = DockStyle.Fill }; Icon.PreserveHostFocus(); Controls.Add(Icon);
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams
        {
            get { var value = base.CreateParams; value.ExStyle |= 0x08000000 | 0x00000080; return value; }
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x21) { m.Result = new IntPtr(3); return; }
            base.WndProc(ref m);
        }
    }
    public sealed class FloatingContext : ApplicationContext
    {
        readonly FloatingPreferencesStore preferenceStore;
        FloatingPreferences preferences;
        readonly Func<FloatingTarget> observe;
        readonly Func<IntPtr, object> resolve;
        readonly PresetIconActions actions;
        readonly System.Windows.Forms.Timer timer;
        readonly EventWaitHandle stopSignal;
        readonly ToolStripMenuItem pinMenu;
        readonly Func<bool> alive;
        DateTime nextLifeCheck;
        FloatingTarget target;
        Point dragOrigin;
        bool dragging, disposed;
        public readonly FloatingSurface Surface;
        public bool Pinned { get { return preferences.Pinned; } }
        public FloatingContext(Store presets, FloatingPreferencesStore position, Func<FloatingTarget> observer, Func<IntPtr, object> resolver)
            : this(presets, position, observer, resolver, observer == null ? (Func<bool>)FloatingNative.HasWpsWindows : null) { }
        public FloatingContext(Store presets, FloatingPreferencesStore position, Func<FloatingTarget> observer, Func<IntPtr, object> resolver, Func<bool> stillOpen)
        {
            alive = stillOpen;
            preferenceStore = position;
            try { preferences = preferenceStore.Load(); } catch { preferences = new FloatingPreferences(); }
            resolve = resolver ?? FloatingNative.ResolveApplication;
            actions = new PresetIconActions(delegate { return target == null ? null : resolve(target.Handle); }, presets);
            Surface = new FloatingSurface(actions);
            actions.SettingsOwner = delegate { return target == null || target.Handle == IntPtr.Zero ? null : new HostOwner(target.Handle); };
            pinMenu = new ToolStripMenuItem(); pinMenu.Click += delegate { TogglePin(); }; Surface.Icon.SettingsMenu.Items.Add(pinMenu); UpdatePin();
            Surface.Icon.DragStarted += delegate { dragOrigin = Surface.Location; dragging = true; };
            Surface.Icon.DragMoved += delegate(object sender, IconDragEventArgs e) {
                if (!preferences.Pinned && target != null) Surface.Bounds = FloatingLayout.Clamp(new Rectangle(new Point(dragOrigin.X + e.Delta.X, dragOrigin.Y + e.Delta.Y), Surface.Size), target.ClientBounds);
            };
            Surface.Icon.DragCompleted += delegate { dragging = false; SavePosition(); };
            if (observer != null) observe = observer;
            else observe = delegate {
                IntPtr foreground = FloatingNative.GetForegroundWindow();
                if (FloatingNative.ProcessId(foreground) == (uint)Process.GetCurrentProcess().Id && Surface.Icon.SettingsMenu.Visible)
                    return target == null ? null : FloatingNative.ReadTarget(target.Handle);
                return FloatingNative.ForegroundTarget();
            };
            if (observer == null) stopSignal = new EventWaitHandle(false, EventResetMode.ManualReset, FloatingLifetime.StopName);
            timer = new System.Windows.Forms.Timer { Interval = 200 }; timer.Tick += delegate { if (stopSignal != null && stopSignal.WaitOne(0)) ExitThread(); else RefreshNow(); }; timer.Start();
            // Native lifetime checks start once the message loop is running: exiting from
            // the constructor would otherwise leave an empty Application.Run loop alive.
            if (observer != null) RefreshNow();
        }
        sealed class HostOwner : IWin32Window { readonly IntPtr value; public HostOwner(IntPtr hwnd) { value = hwnd; } public IntPtr Handle { get { return value; } } }
        void UpdatePin() { pinMenu.Text = preferences.Pinned ? "取消固定" : "固定"; Surface.Icon.AllowDrag = !preferences.Pinned; }
        void TogglePin()
        {
            bool old = preferences.Pinned; preferences.Pinned = !old;
            try { preferenceStore.Save(preferences); UpdatePin(); }
            catch (Exception e) { preferences.Pinned = old; MessageBox.Show(e.Message, "保存固定状态失败"); }
        }
        void SavePosition()
        {
            if (preferences.Pinned || target == null) return;
            double scale = Math.Max(96, target.Dpi) / 96.0;
            preferences.Right = Math.Max(0, (target.ClientBounds.Right - Surface.Right) / scale);
            preferences.Top = Math.Max(0, (Surface.Top - target.ClientBounds.Top) / scale); preferences.CustomPosition = true;
            try { preferenceStore.Save(preferences); } catch (Exception e) { MessageBox.Show(e.Message, "保存图标位置失败"); }
        }
        public void RefreshNow()
        {
            if (disposed) return;
            if (Surface.IsDisposed) { ExitThread(); return; }
            if (alive != null && DateTime.UtcNow >= nextLifeCheck)
            {
                nextLifeCheck = DateTime.UtcNow.AddSeconds(1);
                if (!alive()) { ExitThread(); return; }
            }
            FloatingTarget next;
            try { next = observe(); } catch { next = null; }
            if (next == null || !next.CanShow)
            {
                dragging = false; Surface.Icon.CancelDrag();
                if (Surface.Icon.SettingsMenu.Visible) Surface.Icon.SettingsMenu.Close();
                Surface.Hide(); return;
            }
            if (target == null || target.Handle != next.Handle)
            {
                target = next;
                if (next.Handle != IntPtr.Zero) FloatingNative.SetOwner(Surface.Handle, next.Handle);
            }
            else target = next;
            if (!dragging) Surface.Bounds = FloatingLayout.Place(next.ClientBounds, preferences, next.Dpi);
            if (!Surface.Visible) Surface.Show();
        }
        protected override void ExitThreadCore()
        {
            Cleanup(); base.ExitThreadCore();
        }
        void Cleanup()
        {
            if (disposed) return; disposed = true; timer.Stop(); timer.Dispose(); actions.Dispose(); Surface.Dispose();
            if (stopSignal != null) stopSignal.Dispose();
        }
        protected override void Dispose(bool disposing) { if (disposing) Cleanup(); base.Dispose(disposing); }
    }
}
