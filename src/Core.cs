using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace FormatPresets
{
    [ComVisible(true), Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info);
        [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int reject);
        [PreserveSig] int MessagePending(IntPtr callee, int tick, int pending);
    }
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class OfficeMessageFilter : IOleMessageFilter, IDisposable
    {
        IOleMessageFilter previous;
        [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
        public OfficeMessageFilter() { CoRegisterMessageFilter(this, out previous); }
        public int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info) { return 0; }
        public int RetryRejectedCall(IntPtr callee, int tick, int reject) { return (reject == 1 || reject == 2) && tick < 5000 ? 150 : -1; }
        public int MessagePending(IntPtr callee, int tick, int pending) { return 2; }
        public void Dispose() { IOleMessageFilter ignored; CoRegisterMessageFilter(previous, out ignored); }
    }
    [DataContract]
    public sealed class Preset
    {
        static readonly int[] HorizontalAlignments = { 1, -4131, -4108, -4152, -4130, -4117, 5, 7 };
        static readonly int[] VerticalAlignments = { -4160, -4108, -4107, -4130, -4117 };

        [DataMember] public string Id = Guid.NewGuid().ToString("N");
        [DataMember] public string Name = "日常居中";
        [DataMember] public string FontName = "宋体";
        [DataMember] public double? FontSize = 12;
        [DataMember] public double? RowHeight = 26;
        [DataMember] public double? ColumnWidth = 16;
        [DataMember] public int? Horizontal = -4108;
        [DataMember] public int? Vertical = -4108;
        [DataMember] public bool? Bold = false;
        [DataMember] public bool? Wrap = true;
        [DataMember] public double[] RowHeights;
        [DataMember] public double[] ColumnWidths;
        [DataMember] public bool DeleteSingleOrphan = false;
        [DataMember] public bool DeleteMultiOrphan = false;
        [DataMember] public bool DeleteBlankRows = false;
        [DataMember] public int MaxOrphanBlockRows = 3;

        public Preset Clone() { return Json.Read<Preset>(Json.Bytes(this)); }
        public override string ToString() { return Name; }

        public void Validate()
        {
            if (String.IsNullOrWhiteSpace(Id) || Id.Length > 80) throw new InvalidDataException("预设编号无效。");
            if (String.IsNullOrWhiteSpace(Name) || Name.Length > 60) throw new InvalidDataException("预设名称须为 1–60 个字。");
            if (FontName != null && (String.IsNullOrWhiteSpace(FontName) || FontName.Length > 100)) throw new InvalidDataException("字体名称无效。");
            Check(FontSize, 1, 409, "字号"); Check(RowHeight, 0, 409, "行高"); Check(ColumnWidth, 0, 255, "列宽");
            if (Horizontal.HasValue && !IsHorizontalAlignment(Horizontal.Value)) throw new InvalidDataException("水平对齐值无效。");
            if (Vertical.HasValue && !IsVerticalAlignment(Vertical.Value)) throw new InvalidDataException("垂直对齐值无效。");
            CheckArray(RowHeights, 2000, 409, "逐行行高"); CheckArray(ColumnWidths, 512, 255, "逐列列宽");
            if (MaxOrphanBlockRows < 0 || MaxOrphanBlockRows > 100) throw new InvalidDataException("孤单多行最大行数须为 0–100。");
        }
        internal static bool IsHorizontalAlignment(int value) { return Array.IndexOf(HorizontalAlignments, value) >= 0; }
        internal static bool IsVerticalAlignment(int value) { return Array.IndexOf(VerticalAlignments, value) >= 0; }
        static void Check(double? n, double min, double max, string title)
        {
            if (n.HasValue && (Double.IsNaN(n.Value) || Double.IsInfinity(n.Value) || n < min || n > max))
                throw new InvalidDataException(title + "超出范围（" + min + "–" + max + "）。");
        }
        static void CheckArray(double[] a, int maxCount, double max, string title)
        {
            if (a == null) return;
            if (a.Length == 0 || a.Length > maxCount) throw new InvalidDataException(title + "数量无效。");
            foreach (double d in a) Check(d, 0, max, title);
        }
    }
    [DataContract]
    public sealed class PresetFile
    {
        [DataMember] public int Version = 1;
        [DataMember] public string DefaultId;
        [DataMember] public List<Preset> Presets = new List<Preset>();
        public void Validate()
        {
            if (Version != 1) throw new InvalidDataException("不支持此预设文件版本。");
            if (Presets == null || Presets.Count < 1 || Presets.Count > 200) throw new InvalidDataException("预设数量须为 1–200 个。");
            var ids = new HashSet<string>();
            foreach (var p in Presets) { if (p == null) throw new InvalidDataException("预设为空。"); p.Validate(); if (!ids.Add(p.Id)) throw new InvalidDataException("预设编号重复。"); }
            if (!Presets.Any(p => p.Id == DefaultId)) throw new InvalidDataException("默认预设不存在。");
        }
        public Preset Default { get { return Presets.First(p => p.Id == DefaultId); } }
    }
    public static class Json
    {
        public static byte[] Bytes<T>(T value)
        {
            using (var m = new MemoryStream()) { new DataContractJsonSerializer(typeof(T)).WriteObject(m, value); return m.ToArray(); }
        }
        public static T Read<T>(byte[] data)
        {
            if (data.Length > 2 * 1024 * 1024) throw new InvalidDataException("预设文件过大（上限 2 MB）。");
            using (var m = new MemoryStream(data)) return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(m);
        }
    }
    public sealed class Store
    {
        public readonly string PathName;
        public Store() : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TableFormatPresets", "presets.json")) { }
        public Store(string path) { PathName = path; }
        public static PresetFile NewFile()
        {
            var p = new Preset();
            return new PresetFile { DefaultId = p.Id, Presets = new List<Preset> { p } };
        }
        public PresetFile Load()
        {
            if (!File.Exists(PathName)) return NewFile();
            var f = Json.Read<PresetFile>(File.ReadAllBytes(PathName)); f.Validate(); return f;
        }
        public void Save(PresetFile f)
        {
            f.Validate(); Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(PathName)));
            string temp = PathName + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllBytes(temp, Json.Bytes(f));
                if (File.Exists(PathName)) File.Replace(temp, PathName, PathName + ".bak");
                else File.Move(temp, PathName);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
        public static PresetFile Import(string path)
        {
            if (new FileInfo(path).Length > 2 * 1024 * 1024) throw new InvalidDataException("预设文件过大（上限 2 MB）。");
            var f = Json.Read<PresetFile>(File.ReadAllBytes(path)); f.Validate(); return f;
        }
    }
    public sealed class Host
    {
        public object App;
        public string Label;
        public string Key;
        public override string ToString() { return Label; }
        public static List<Host> Find()
        {
            var list = new List<Host>(); var windows = new HashSet<string>();
            foreach (string id in new[] {"ket.Application", "et.Application"})
            {
                try
                {
                    dynamic a = Marshal.GetActiveObject(id);
                    string hwnd = Convert.ToString(a.Hwnd, CultureInfo.InvariantCulture);
                    if (!windows.Add(hwnd)) continue;
                    if (FloatingNative.ReadTarget(new IntPtr(Int64.Parse(hwnd, CultureInfo.InvariantCulture))) == null) continue;
                    list.Add(new Host { App = a, Key = hwnd, Label = "WPS 表格 · " + Convert.ToString(a.ActiveWorkbook.Name) });
                }
                catch { }
            }
            return list;
        }
    }
    internal sealed class WorksheetEditScope : IDisposable
    {
        const int ManualCalculation = -4135;
        readonly dynamic application;
        readonly bool? screenUpdating;
        readonly int? calculation;

        public WorksheetEditScope(object app, bool changesRows)
        {
            application = app;
            try
            {
                screenUpdating = Convert.ToBoolean(application.ScreenUpdating);
                if (screenUpdating == true) application.ScreenUpdating = false;
            }
            catch { }
            if (!changesRows) return;
            try
            {
                int mode = Convert.ToInt32(application.Calculation);
                if (mode == ManualCalculation) return;
                application.Calculation = ManualCalculation;
                calculation = mode;
            }
            catch { }
        }

        public void Dispose()
        {
            if (calculation.HasValue) try { application.Calculation = calculation.Value; } catch { }
            if (screenUpdating == true) try { application.ScreenUpdating = true; } catch { }
        }
    }

    public sealed class Engine
    {
        public readonly object Application;
        public Engine(object app) { Application = app; }
        public object Target(bool usedRange)
        {
            dynamic app = Application;
            if (app.ActiveWorkbook == null) throw new InvalidOperationException("请先打开一个表格文件。");
            dynamic range = usedRange ? app.ActiveSheet.UsedRange : app.Selection;
            try { int count = Convert.ToInt32(range.Areas.Count); int row = Convert.ToInt32(range.Row); if (count < 1 || row < 1) throw new Exception(); }
            catch { throw new InvalidOperationException("请先选中单元格区域，不要选中图片或图表；编辑单元格时请先按回车。"); }
            return range;
        }
        public string Describe(object target)
        {
            dynamic app = Application; dynamic r = target;
            return Convert.ToString(app.ActiveWorkbook.Name) + " / " + Convert.ToString(r.Worksheet.Name) + " / " + Convert.ToString(r.Address);
        }
        public Preset Capture(object target, bool dimensions)
        {
            dynamic r = target;
            if (Convert.ToInt32(r.Areas.Count) != 1) throw new InvalidOperationException("读取格式时，请选择一块连续区域。");
            int rows = Convert.ToInt32(r.Rows.Count), cols = Convert.ToInt32(r.Columns.Count);
            if (dimensions && (rows > 2000 || cols > 512)) throw new InvalidOperationException("记录逐行逐列尺寸最多支持 2000 行、512 列，请缩小选区，或取消记录逐行逐列尺寸。");
            dynamic first = r.Cells[1, 1];
            var p = new Preset {
                FontName = Convert.ToString(first.Font.Name), FontSize = Convert.ToDouble(first.Font.Size),
                Bold = Convert.ToBoolean(first.Font.Bold), Wrap = Convert.ToBoolean(first.WrapText),
                Horizontal = Convert.ToInt32(first.HorizontalAlignment), Vertical = Convert.ToInt32(first.VerticalAlignment),
                RowHeight = Convert.ToDouble(r.Rows[1].RowHeight), ColumnWidth = Convert.ToDouble(r.Columns[1].ColumnWidth)
            };
            if (dimensions)
            {
                p.RowHeights = new double[rows]; p.ColumnWidths = new double[cols];
                for (int i = 0; i < rows; i++) p.RowHeights[i] = Convert.ToDouble(r.Rows[i + 1].RowHeight);
                for (int i = 0; i < cols; i++) p.ColumnWidths[i] = Convert.ToDouble(r.Columns[i + 1].ColumnWidth);
            }
            p.Validate(); return p;
        }
        public void Apply(Preset p, object target)
        {
            p.Validate(); dynamic app = Application; dynamic range = target;
            int count = Convert.ToInt32(range.Areas.Count);
            if (count > 128) throw new InvalidOperationException("一次最多处理 128 块不连续选区。");
            if (Convert.ToBoolean(range.Worksheet.ProtectContents)) throw new InvalidOperationException("工作表已保护，请先在 WPS 中取消工作表保护。");
            if ((p.DeleteSingleOrphan || p.DeleteMultiOrphan) && count > 1)
                throw new InvalidOperationException("删除孤立行仅支持单块连续区域，请改用一整块选区或\"当前工作表已用区域\"。");
            var snapshot = UndoSnapshot.Capture(Application, target, p);
            try
            {
                using (var edit = new WorksheetEditScope(Application, snapshot.DeletedRows.Count > 0))
                {
                    for (int n = 1; n <= count; n++)
                    {
                        dynamic r = range.Areas[n];
                        if (p.FontName != null || p.FontSize.HasValue || p.Bold.HasValue)
                        {
                            dynamic font = r.Font;
                            if (p.FontName != null) font.Name = p.FontName;
                            if (p.FontSize.HasValue) font.Size = p.FontSize.Value;
                            if (p.Bold.HasValue) font.Bold = p.Bold.Value;
                        }
                        if (p.Horizontal.HasValue) r.HorizontalAlignment = p.Horizontal.Value;
                        if (p.Vertical.HasValue) r.VerticalAlignment = p.Vertical.Value;
                        if (p.Wrap.HasValue) r.WrapText = p.Wrap.Value;
                        if (p.RowHeights != null)
                        {
                            dynamic rows = r.Rows;
                            int size = Math.Min(p.RowHeights.Length, Convert.ToInt32(rows.Count));
                            for (int i = 0; i < size; i++) rows[i + 1].RowHeight = p.RowHeights[i];
                        }
                        else if (p.RowHeight.HasValue) r.RowHeight = p.RowHeight.Value;
                        if (p.ColumnWidths != null)
                        {
                            dynamic cols = r.Columns;
                            int size = Math.Min(p.ColumnWidths.Length, Convert.ToInt32(cols.Count));
                            for (int i = 0; i < size; i++) cols[i + 1].ColumnWidth = p.ColumnWidths[i];
                        }
                        else if (p.ColumnWidth.HasValue) r.ColumnWidth = p.ColumnWidth.Value;
                    }
                    if (snapshot.DeletedRows.Count > 0) DeleteIsolatedRows(range, snapshot);
                    if (!snapshot.DeletedRows.Exists(row => row.Deleted))
                        try { app.StatusBar = "已应用预设“" + p.Name + "”。"; } catch { }
                }
            }
            finally
            {
                UndoManager.Register(snapshot);
                UndoManager.ArmNative(Application, snapshot);
            }
        }
        void DeleteIsolatedRows(dynamic range, UndoSnapshot snapshot)
        {
            dynamic sheet = range.Worksheet; dynamic app = sheet.Application;
            var rows = snapshot.DeletedRows;
            dynamic sheetRows = sheet.Rows;
            int deleted = 0;
            for (int i = rows.Count - 1; i >= 0; i--)
            {
                try { sheetRows[rows[i].Index].Delete(); rows[i].Deleted = true; deleted++; } catch { }
            }
            if (deleted > 0) { try { app.StatusBar = "已删除 " + deleted + " 行（可用“撤销上次应用”恢复）。"; } catch { } }
        }
    }
}
