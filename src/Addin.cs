using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion(ProductVersion.AssemblyVersion)]
[assembly: System.Reflection.AssemblyFileVersion(ProductVersion.FileVersion)]
[assembly: System.Reflection.AssemblyInformationalVersion(ProductVersion.DisplayVersion)]
[assembly: System.Reflection.AssemblyProduct("Table Format Presets")]

namespace FormatPresets
{
    [ComImport, ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual), TypeLibType(TypeLibTypeFlags.FDual | TypeLibTypeFlags.FDispatchable)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int connectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object addin, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
    [ComImport, ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual), TypeLibType(TypeLibTypeFlags.FDual | TypeLibTypeFlags.FDispatchable)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }
    [ComVisible(true), Guid("8F82B5A6-8917-45DA-B8CA-304A98D5790D"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IPresetCallbacks
    {
        [DispId(101)] void OpenPanel([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(102)] void ApplyDefault([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(103)] string GetStatus();
        [DispId(104)] [return: MarshalAs(UnmanagedType.IDispatch)] object GetPresetImage([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(105)] void UndoLast([MarshalAs(UnmanagedType.IDispatch)] object control);
    }
    [ComVisible(true), Guid("5FA72920-C46C-4924-AD50-35C0D24E378B"), ProgId("TableFormatPresets.Ribbon"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IPresetCallbacks))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, IPresetCallbacks
    {
        object app;
        PresetIconActions iconActions;
        Image iconArtwork;
        object ribbonPicture;
        public Connect() { Trace("constructed"); }
        static void Trace(string message)
        {
            try
            {
                string path = Environment.GetEnvironmentVariable("TABLE_FORMAT_PRESETS_TRACE");
                string marker = typeof(Connect).Assembly.Location + ".trace-enable";
                if (System.IO.File.Exists(marker)) path = typeof(Connect).Assembly.Location + ".trace";
                if (!String.IsNullOrEmpty(path)) System.IO.File.AppendAllText(path, System.Diagnostics.Process.GetCurrentProcess().Id + " " + message + Environment.NewLine);
            }
            catch { }
        }
        public void OnConnection(object application, int connectMode, object addin, ref Array custom)
        {
            Trace("OnConnection " + connectMode);
            app = application;
            iconActions = new PresetIconActions(delegate { return app; }, new Store());
            try { ((dynamic)addin).Object = this; } catch { }
        }
        public string GetStatus() { return app == null ? "disconnected" : "TableFormatPresets " + ProductVersion.DisplayVersion + " connected"; }
        public void OnDisconnection(int removeMode, ref Array custom) { Close(); app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Close(); }
        void Close()
        {
            NativeUndo.Drop();
            try { if (iconActions != null) iconActions.Dispose(); } catch { }
            iconActions = null;
            try { if (ribbonPicture != null && Marshal.IsComObject(ribbonPicture)) Marshal.ReleaseComObject(ribbonPicture); } catch { }
            ribbonPicture = null;
            if (iconArtwork != null) { iconArtwork.Dispose(); iconArtwork = null; }
        }
        PresetIconActions Actions()
        {
            if (iconActions == null) iconActions = new PresetIconActions(delegate { return app; }, new Store());
            return iconActions;
        }
        public object GetPresetImage(object control)
        {
            if (ribbonPicture == null)
            {
                iconArtwork = PresetArtwork.Load();
                ribbonPicture = PictureConverter.Convert(iconArtwork);
            }
            return ribbonPicture;
        }
        sealed class PictureConverter : AxHost
        {
            PictureConverter() : base("") { }
            public static object Convert(Image value) { return GetIPictureDispFromPicture(value); }
        }
        public string GetCustomUI(string ribbonId)
        {
            Trace("GetCustomUI " + ribbonId);
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"><ribbon><tabs>" +
                "<tab idMso=\"TabHome\">" +
                "<group id=\"TableFormatPresetsGroup\" label=\"预设\">" +
                "<splitButton id=\"PresetSplitButton\" size=\"large\">" +
                "<button id=\"PresetApplyButton\" label=\"预设\" size=\"large\" getImage=\"GetPresetImage\" onAction=\"ApplyDefault\" screentip=\"套用默认表格预设\" supertip=\"把默认预设套用到当前选中的单元格。点右侧箭头可打开设置或撤销上次应用。\"/>" +
                "<menu id=\"PresetMenu\" itemSize=\"large\">" +
                "<button id=\"PresetSettingsButton\" label=\"设置\" imageMso=\"ToolsOptionsCatchAll\" onAction=\"OpenPanel\" screentip=\"打开预设设置\" supertip=\"管理、保存和修改表格预设。\"/>" +
                "<button id=\"PresetUndoButton\" label=\"撤销上次应用\" imageMso=\"Undo\" onAction=\"UndoLast\" screentip=\"撤销上次套用预设\" supertip=\"在原工作簿中恢复最近一次应用预设前的格式。\"/>" +
                "</menu>" +
                "</splitButton>" +
                "</group>" +
                "</tab>" +
                "</tabs></ribbon></customUI>";
        }
        public void OpenPanel(object control)
        {
            try
            {
                Actions().OpenSettings();
            }
            catch (Exception e) { MessageBox.Show(e.Message, "表格格式预设"); }
        }
        public void ApplyDefault(object control)
        {
            try
            {
                Actions().ApplyDefault();
            }
            catch (SnapshotLimitException e) { MessageBox.Show(e.Message, "表格格式预设"); }
            catch (Exception e) { MessageBox.Show("应用未完成，部分格式可能已改变，可用\"撤销上次应用\"恢复。\n" + e.Message, "表格格式预设"); }
        }
        public void UndoLast(object control)
        {
            try
            {
                Actions().UndoLast();
            }
            catch (Exception e) { MessageBox.Show(e.Message, "表格格式预设"); }
        }
    }
}
