using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Reflection;
using Microsoft.Win32;
using System.Linq;
using System.Windows.Forms;
using System.Drawing;
using FormatPresets;

public class FakeFont
{
    public string Name = "原字体";
    public bool Bold = true;
    public bool Fail;
    double size = 9;
    public double Size { get { return size; } set { if (Fail) throw new InvalidOperationException("模拟写入失败"); size = value; } }
}
public class FakeDimension { public double RowHeight = 15; public double ColumnWidth = 8; }
public class FakeDimensions
{
    public int Count;
    public FakeDimension[] Data;
    public FakeDimensions(int n) { Count = n; Data = new FakeDimension[Math.Min(3000, n)]; for (int i = 0; i < Data.Length; i++) Data[i] = new FakeDimension(); }
    public FakeDimension this[int i] { get { return Data[i - 1]; } }
}
public class FakeAreas
{
    public List<FakeRange> Items = new List<FakeRange>();
    public int Count { get { return Items.Count; } }
    public FakeRange this[int i] { get { return Items[i - 1]; } }
}
public class FakeCells
{
    readonly FakeRange range;
    public FakeCells(FakeRange r) { range = r; }
    public FakeRange this[int i, int j] { get { return range; } }
}
public class FakeSheet { public bool ProtectContents; public string Name = "工作表"; public FakeRange UsedRange; }
public class FakeRange
{
    public FakeFont Font = new FakeFont();
    public FakeDimensions Rows = new FakeDimensions(3), Columns = new FakeDimensions(3);
    public FakeAreas Areas = new FakeAreas();
    public FakeCells Cells;
    public FakeSheet Worksheet = new FakeSheet();
    public string Address = "$A$1:$C$3";
    public int Row = 1, HorizontalAlignment = 1, VerticalAlignment = -4107;
    public bool WrapText;
    public double RowHeight = 15, ColumnWidth = 8;
    public string Value = "保留内容", Formula = "=SUM(A1:A2)";
    public FakeRange() { Cells = new FakeCells(this); Areas.Items.Add(this); }
}
public class FakeBook { public string Name = "测试.xlsx"; }
public class FakeApp
{
    public FakeBook ActiveWorkbook = new FakeBook();
    public FakeRange Selection = new FakeRange();
    public FakeSheet ActiveSheet;
    public bool ScreenUpdating = true;
    public FakeApp() { ActiveSheet = Selection.Worksheet; ActiveSheet.UsedRange = Selection; }
}
public class GApp { public bool ScreenUpdating = true; public string StatusBar; public FakeBook ActiveWorkbook = new FakeBook(); }
public class GDim { public int Count; }
public class GRow
{
    public GSheet S;
    public int I;
    public void Delete() { S.Deleted.Add(I); }
    public void Insert()
    {
        if (S.FailInsertAt == I) throw new InvalidOperationException("模拟插入行失败");
        S.Inserted.Add(I);
    }
}
public class GRowCol { public GSheet S; public GRow this[int i] { get { return new GRow { S = S, I = i }; } } }
public class GSheet { public GApp App; public GRowCol Rows; public bool ProtectContents; public int FailInsertAt; public List<int> Deleted = new List<int>(); public List<int> Inserted = new List<int>(); public GApp Application { get { return App; } } }
public class GAreas { public GRange Only; public int Count { get { return 1; } } public GRange this[int i] { get { return Only; } } }
public class GRange
{
    public GAreas Areas; public GSheet Sheet; public int Row; public GDim Rows = new GDim(); public GDim Columns = new GDim();
    public object[,] Data;
    public GSheet Worksheet { get { return Sheet; } }
    public object Value2 { get { return Data; } }
}
public static class Grid
{
    public static object[,] New(int rows, int cols) { return (object[,])Array.CreateInstance(typeof(object), new int[] { rows, cols }, new int[] { 1, 1 }); }
    public static GRange Build(int firstRow, object[,] data, GApp app)
    {
        var sheet = new GSheet { App = app }; sheet.Rows = new GRowCol { S = sheet };
        var range = new GRange { Sheet = sheet, Row = firstRow, Data = data };
        range.Areas = new GAreas { Only = range };
        range.Rows.Count = data.GetLength(0); range.Columns.Count = data.GetLength(1);
        return range;
    }
}
public class IconProbe : PresetIconControl
{
    public IconProbe(PresetIconActions actions) : base(actions) { }
    public void MouseRelease(MouseButtons button) { OnMouseUp(new MouseEventArgs(button, 1, 5, 5, 0)); }
}
public static class Tests
{
    static readonly List<string> results = new List<string>();
    static void Assert(bool ok, string message) { if (!ok) throw new Exception(message); }
    static void Test(string name, Action action) { action(); results.Add("PASS " + name); }
    [STAThread]
    public static int Main(string[] args)
    {
        using (var filter = new OfficeMessageFilter()) return Run(args);
    }
    static int Run(string[] args)
    {
        try
        {
            string root = Path.GetFullPath(args.Length > 0 ? args[0] : "."); Directory.CreateDirectory(root);
            if (args.Length > 2 && args[2] == "--float-real") { FloatingIntegration(root,args[1]); }
            else if (args.Length > 2 && args[2].StartsWith("--addin")) { AddinIntegration(root, args[1], args[2] == "--addin-direct"); }
            else if (args.Length > 1) { Integration(root, args[1]); }
            else
            {
                Test("preset persistence and backup", delegate {
                    var s = new Store(Path.Combine(root, "store.json")); var f = Store.NewFile(); s.Save(f);
                    f.Default.Name = "中文预设"; f.Default.ColumnWidths = new double[] {8, 20, 0}; s.Save(f);
                    var loaded = s.Load(); Assert(loaded.Default.Name == "中文预设" && loaded.Default.ColumnWidths[1] == 20, "roundtrip");
                    Assert(File.Exists(s.PathName + ".bak"), "backup");
                });
                Test("reject malformed presets before writing", delegate {
                    var p = new Preset { FontSize = Double.NaN }; try { p.Validate(); throw new Exception("accepted NaN"); } catch (InvalidDataException) { }
                    p = new Preset { ColumnWidths = new double[] {-1} }; try { p.Validate(); throw new Exception("accepted negative width"); } catch (InvalidDataException) { }
                    var f = Store.NewFile(); f.DefaultId = "missing"; try { f.Validate(); throw new Exception("accepted missing default"); } catch (InvalidDataException) { }
                    f = Store.NewFile(); f.Presets.Add(f.Default.Clone()); try { f.Validate(); throw new Exception("accepted duplicate id"); } catch (InvalidDataException) { }
                });
                Test("uniform formatting preserves values and formulas", delegate {
                    var a = new FakeApp(); var p = new Preset(); new Engine(a).Apply(p, a.Selection);
                    Assert(a.Selection.Font.Size == 12 && a.Selection.Font.Name == "宋体", "font");
                    Assert(a.Selection.RowHeight == 26 && a.Selection.ColumnWidth == 16, "dimensions");
                    Assert(a.Selection.HorizontalAlignment == -4108 && a.Selection.VerticalAlignment == -4108, "alignment");
                    Assert(a.Selection.Value == "保留内容" && a.Selection.Formula == "=SUM(A1:A2)", "content changed");
                    Assert(a.ScreenUpdating, "screen not restored");
                });
                Test("unchecked fields remain unchanged", delegate {
                    var a = new FakeApp(); var p = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null };
                    new Engine(a).Apply(p, a.Selection); Assert(a.Selection.Font.Name == "原字体" && a.Selection.Font.Size == 9 && a.Selection.ColumnWidth == 8 && a.Selection.Font.Bold, "untouched fields changed");
                });
                Test("delete isolated rows by neighbor emptiness", delegate {
                    var app = new GApp(); var d = Grid.New(7, 3);
                    d[1, 1] = "标题"; d[3, 1] = "备注"; d[5, 1] = "a"; d[5, 2] = "b"; d[6, 1] = "c";
                    var range = Grid.Build(1, d, app);
                    var p = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null, DeleteSingleOrphan = true, DeleteMultiOrphan = true, MaxOrphanBlockRows = 2 };
                    new Engine(app).Apply(p, range);
                    var got = range.Sheet.Deleted.OrderBy(x => x).ToArray();
                    Assert(got.SequenceEqual(new[] { 1, 3, 5, 6 }), "isolated rows mismatch: " + string.Join(",", got));
                    var app2 = new GApp(); var d2 = Grid.New(7, 3);
                    d2[1, 1] = "标题"; d2[3, 1] = "备注"; d2[5, 1] = "a"; d2[5, 2] = "b"; d2[6, 1] = "c";
                    var range2 = Grid.Build(1, d2, app2);
                    var p2 = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null, DeleteSingleOrphan = true, DeleteMultiOrphan = false, MaxOrphanBlockRows = 2 };
                    new Engine(app2).Apply(p2, range2);
                    var got2 = range2.Sheet.Deleted.OrderBy(x => x).ToArray();
                    Assert(got2.SequenceEqual(new[] { 1, 3 }), "single-only mismatch: " + string.Join(",", got2));
                });
                Test("delete blank rows together with orphans", delegate {
                    var app = new GApp(); var d = Grid.New(10, 2);
                    d[1, 1] = "t"; d[3, 1] = "t"; d[5, 1] = "a"; d[6, 1] = "b"; d[7, 1] = "c"; d[8, 1] = "d"; d[9, 1] = "e"; d[10, 1] = "f";
                    var range = Grid.Build(1, d, app);
                    var p = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null, DeleteSingleOrphan = true, DeleteMultiOrphan = true, MaxOrphanBlockRows = 2, DeleteBlankRows = true };
                    new Engine(app).Apply(p, range);
                    var got = range.Sheet.Deleted.OrderBy(x => x).ToArray();
                    Assert(got.SequenceEqual(new[] { 1, 2, 3, 4 }), "blank+orphan mismatch: " + string.Join(",", got));
                });
                Test("layout capture and bounded dimension replay", delegate {
                    var a = new FakeApp(); a.Selection.Rows[1].RowHeight = 28; a.Selection.Rows[2].RowHeight = 32; a.Selection.Columns[2].ColumnWidth = 25;
                    var e = new Engine(a); var p = e.Capture(a.Selection, true); Assert(p.RowHeights[1] == 32 && p.ColumnWidths[1] == 25, "capture");
                    p.RowHeights = new double[] {31, 36}; p.ColumnWidths = new double[] {22}; var b = new FakeRange(); e.Apply(p, b);
                    Assert(b.Rows[0 + 1].RowHeight == 31 && b.Rows[2].RowHeight == 36 && b.Rows[3].RowHeight == 15, "row overflow");
                    Assert(b.Columns[1].ColumnWidth == 22 && b.Columns[2].ColumnWidth == 8, "column overflow");
                });
                Test("multiple selection areas", delegate {
                    var a = new FakeApp(); var b = new FakeRange(); a.Selection.Areas.Items.Add(b); new Engine(a).Apply(new Preset(), a.Selection);
                    Assert(b.Font.Size == 12 && b.RowHeight == 26, "second area");
                });
                Test("protected sheet rejected before edits", delegate {
                    var a = new FakeApp(); a.Selection.Worksheet.ProtectContents = true;
                    try { new Engine(a).Apply(new Preset(), a.Selection); throw new Exception("accepted protected sheet"); } catch (InvalidOperationException) { }
                    Assert(a.Selection.Font.Name == "原字体", "partial protected edit");
                });
                Test("screen state restored on failure", delegate {
                    var a = new FakeApp(); a.Selection.Font.Fail = true;
                    try { new Engine(a).Apply(new Preset(), a.Selection); throw new Exception("expected failure"); } catch (InvalidOperationException) { }
                    Assert(a.ScreenUpdating, "screen disabled after error");
                    a.ScreenUpdating = false; a.Selection.Font.Fail = false; new Engine(a).Apply(new Preset(), a.Selection); Assert(!a.ScreenUpdating, "original screen state lost");
                });
                Test("undo restores formatting changed by apply", delegate {
                    var a = new FakeApp(); new Engine(a).Apply(new Preset(), a.Selection);
                    Assert(UndoManager.CanUndo, "apply did not record undo");
                    UndoManager.UndoLast();
                    Assert(a.Selection.Font.Size == 9 && a.Selection.Font.Name == "原字体" && a.Selection.Font.Bold, "font not restored");
                    Assert(a.Selection.HorizontalAlignment == 1 && a.Selection.VerticalAlignment == -4107 && !a.Selection.WrapText, "alignment/wrap not restored");
                    Assert(a.Selection.Rows[1].RowHeight == 15 && a.Selection.Columns[1].ColumnWidth == 8, "dimensions not restored");
                    Assert(!UndoManager.CanUndo, "undo record not consumed");
                });
                Test("undo without a record is rejected", delegate {
                    try { UndoManager.UndoLast(); throw new Exception("accepted empty undo"); } catch (InvalidOperationException) { }
                });
                Test("undo remains available after switching workbooks or protecting the sheet", delegate {
                    var a = new FakeApp();
                    var originalBook = a.ActiveWorkbook;
                    new Engine(a).Apply(new Preset(), a.Selection);
                    a.ActiveWorkbook = new FakeBook();
                    try { UndoManager.UndoLast(); throw new Exception("accepted undo from another workbook"); } catch (InvalidOperationException) { }
                    Assert(UndoManager.CanUndo && a.Selection.Font.Size == 12, "wrong workbook consumed the undo");
                    a.ActiveWorkbook = originalBook;
                    a.Selection.Worksheet.ProtectContents = true;
                    try { UndoManager.UndoLast(); throw new Exception("accepted undo on a protected sheet"); } catch (InvalidOperationException) { }
                    Assert(UndoManager.CanUndo && a.Selection.Font.Size == 12, "protected sheet consumed the undo");
                    a.Selection.Worksheet.ProtectContents = false;
                    UndoManager.UndoLast();
                    Assert(!UndoManager.CanUndo && a.Selection.Font.Size == 9, "retry did not restore formatting");
                });
                Test("undo reinserts deleted isolated rows once even after an interrupted retry", delegate {
                    var app = new GApp(); var d = Grid.New(7, 3);
                    d[1, 1] = "标题"; d[3, 1] = "备注"; d[5, 1] = "a"; d[5, 2] = "b"; d[6, 1] = "c";
                    var range = Grid.Build(1, d, app);
                    var p = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null, DeleteSingleOrphan = true, DeleteMultiOrphan = true, MaxOrphanBlockRows = 2 };
                    new Engine(app).Apply(p, range);
                    Assert(range.Sheet.Deleted.OrderBy(x => x).SequenceEqual(new[] { 1, 3, 5, 6 }), "delete plan changed");
                    range.Sheet.FailInsertAt = 3;
                    try { UndoManager.UndoLast(); throw new Exception("expected interrupted insertion"); } catch (InvalidOperationException) { }
                    Assert(UndoManager.CanUndo && range.Sheet.Inserted.SequenceEqual(new[] { 1 }), "undo lost track of the reinserted row");
                    range.Sheet.FailInsertAt = 0;
                    UndoManager.UndoLast();
                    Assert(range.Sheet.Inserted.OrderBy(x => x).SequenceEqual(new[] { 1, 3, 5, 6 }), "deleted rows not reinserted: " + string.Join(",", range.Sheet.Inserted));
                });
                Test("target selection and used range", delegate {
                    var a = new FakeApp(); var e = new Engine(a); Assert(e.Target(false) == a.Selection && e.Target(true) == a.Selection, "wrong scope"); Assert(e.Describe(a.Selection).Contains("测试.xlsx"), "target description");
                });
                Test("oversized dimension capture rejected", delegate {
                    var a = new FakeApp(); a.Selection.Rows = new FakeDimensions(2001);
                    try { new Engine(a).Capture(a.Selection, true); throw new Exception("oversized capture accepted"); } catch (InvalidOperationException) { }
                });
                Test("preset panel saves and applies edited controls", delegate {
                    string path = Path.Combine(root, "ui-" + Guid.NewGuid().ToString("N") + ".json"); var a = new FakeApp(); var store = new Store(path);
                    using (var panel = new PresetPanel(a, store))
                    {
                        panel.ShowInTaskbar = false; panel.Opacity = 0; panel.Show(); Application.DoEvents();
                        var controls = Descendants(panel).ToArray();
                        var combos = controls.OfType<ComboBox>().ToArray();
                        Assert(combos.Any(c => c.Text == "仅当前选区"), "scope control has no selection");
                        Assert(combos.Count(c => c.Text == "居中") == 2, "alignment controls have no selection");
                        controls.OfType<NumericUpDown>().Single(n => n.Minimum == 1 && n.Maximum == 409).Value = 14;
                        controls.OfType<NumericUpDown>().Single(n => n.Minimum == 0 && n.Maximum == 409).Value = 33;
                        controls.OfType<Button>().Single(b => b.Text == "保存预设").PerformClick();
                        Assert(store.Load().Default.FontSize == 14 && store.Load().Default.RowHeight == 33, "UI save mismatch");
                        controls.OfType<Button>().Single(b => b.Text == "一键应用此预设").PerformClick();
                        Assert(a.Selection.Font.Size == 14 && a.Selection.RowHeight == 33, "UI apply mismatch");
                        panel.Close();
                    }
                });
                Test("icon reads the newly saved default on every left click", delegate {
                    var store = new Store(Path.Combine(root, "icon-" + Guid.NewGuid().ToString("N") + ".json"));
                    var file = Store.NewFile(); var second = new Preset { Name = "另一个默认预设", FontSize = 18, RowHeight = 40 }; file.Presets.Add(second); store.Save(file);
                    var app = new FakeApp(); int settingsOpened = 0;
                    using (var actions = new PresetIconActions(delegate { return app; }, store, delegate { settingsOpened++; }))
                    {
                        Assert(actions.ApplyDefault().Id == file.DefaultId && app.Selection.Font.Size == 12, "initial default not applied");
                        file.DefaultId = second.Id; store.Save(file);
                        Assert(actions.ApplyDefault().Id == second.Id && app.Selection.Font.Size == 18 && app.Selection.RowHeight == 40, "changed default not reloaded");
                        Assert(settingsOpened == 0, "applying existing default opened settings");
                    }
                });
                Test("first icon use opens settings without applying sample formatting", delegate {
                    var store = new Store(Path.Combine(root, "no-presets-" + Guid.NewGuid().ToString("N") + ".json"));
                    var app = new FakeApp(); int opened = 0;
                    using (var actions = new PresetIconActions(delegate { return app; }, store, delegate { opened++; }))
                    {
                        Assert(actions.ApplyDefault() == null && opened == 1, "first use did not open settings");
                        Assert(app.Selection.Font.Size == 9 && app.Selection.ColumnWidth == 8, "first use changed formatting");
                    }
                });
                Test("right click shows Settings below the icon and does not apply", delegate {
                    var store = new Store(Path.Combine(root, "icon-clicks-" + Guid.NewGuid().ToString("N") + ".json")); store.Save(Store.NewFile());
                    var app = new FakeApp(); int settingsOpened = 0, applied = 0;
                    using (var actions = new PresetIconActions(delegate { return app; }, store, delegate { settingsOpened++; }))
                    using (var host = new Form { ShowInTaskbar = false, Opacity = 0, StartPosition = FormStartPosition.Manual, Location = new Point(160,160), ClientSize = new Size(200,160) })
                    using (var icon = new IconProbe(actions) { Location = new Point(16,16) })
                    {
                        host.Controls.Add(icon); host.Show(); Application.DoEvents();
                        icon.SettingsMenu.Opacity = 0;
                        icon.DefaultApplied += delegate { applied++; };
                        icon.ActionFailed += delegate(object sender, PresetIconErrorEventArgs e) { throw e.Error; };
                        icon.MouseRelease(MouseButtons.Right); Application.DoEvents();
                        Assert(icon.SettingsMenu.Visible && icon.SettingsMenu.Items[0].Text == "设置", "right-click menu missing");
                        Assert(icon.SettingsMenu.Top >= icon.PointToScreen(new Point(0,icon.Height)).Y, "menu is not below icon");
                        Assert(applied == 0 && settingsOpened == 0 && app.Selection.Font.Size == 9, "right click applied or opened settings immediately");
                        using (var preview = new Bitmap(200,142))
                        using (var graphics = Graphics.FromImage(preview))
                        using (var labelFont = new Font("Microsoft YaHei UI", 9F))
                        {
                            graphics.Clear(Color.FromArgb(245,247,251));
                            graphics.DrawString("交互组件预览", labelFont, Brushes.DimGray, 8, 5);
                            using (var iconBitmap = new Bitmap(icon.Width,icon.Height)) { icon.DrawToBitmap(iconBitmap,new Rectangle(Point.Empty,icon.Size)); graphics.DrawImageUnscaled(iconBitmap,16,30); }
                            using (var menuBitmap = new Bitmap(icon.SettingsMenu.Width,icon.SettingsMenu.Height)) { icon.SettingsMenu.DrawToBitmap(menuBitmap,new Rectangle(Point.Empty,menuBitmap.Size)); graphics.DrawImageUnscaled(menuBitmap,16,80); }
                            graphics.DrawString("非 WPS 挂载截图", labelFont, Brushes.DimGray, 8, 120);
                            preview.Save(Path.Combine(root,"icon-interaction.png"), System.Drawing.Imaging.ImageFormat.Png);
                        }
                        ((ToolStripMenuItem)icon.SettingsMenu.Items[0]).PerformClick();
                        Assert(settingsOpened == 1 && applied == 0, "Settings did not open editor exclusively");
                        icon.SettingsMenu.Close(); icon.MouseRelease(MouseButtons.Left);
                        Assert(applied == 1 && app.Selection.Font.Size == 12 && settingsOpened == 1, "left click did not apply exclusively");
                        host.Close();
                    }
                });
                Test("settings default selection persists across reopened stores", delegate {
                    var store = new Store(Path.Combine(root,"default-selection-" + Guid.NewGuid().ToString("N") + ".json")); var file = Store.NewFile();
                    var second = new Preset { Name = "选为默认的预设", FontSize = 16 }; file.Presets.Add(second); store.Save(file);
                    using (var panel = new PresetPanel(new FakeApp(),store))
                    {
                        panel.ShowInTaskbar = false; panel.Opacity = 0; panel.Show(); Application.DoEvents();
                        var controls = Descendants(panel).ToArray(); controls.OfType<ListBox>().Single().SelectedIndex = 1;
                        controls.OfType<Button>().Single(b => b.Text == "设为默认预设").PerformClick();
                        Assert(new Store(store.PathName).Load().DefaultId == second.Id, "default was not persisted"); panel.Close();
                    }
                    var app = new FakeApp(); using (var actions = new PresetIconActions(delegate { return app; }, new Store(store.PathName)))
                        Assert(actions.ApplyDefault().Id == second.Id && app.Selection.Font.Size == 16, "reopened default not applied");
                });
                Test("floating identity excludes Word Excel and unrelated et executables", delegate {
                    Assert(FloatingNative.IsWpsPath(@"C:\WPS\office6\et.exe", "Kingsoft Corporation", "WPS Office"), "WPS not recognized");
                    Assert(FloatingNative.IsWpsPath(@"C:\Users\Test\AppData\Local\Kingsoft\WPS Office\12.1\office6\et.exe", "", ""), "WPS path fallback not recognized");
                    Assert(!FloatingNative.IsWpsPath(@"C:\WPS\wps.exe", "Kingsoft", "WPS Office"), "Word accepted");
                    Assert(FloatingNative.IsWpsContainerPath(@"C:\WPS\office6\wps.exe", "Kingsoft", "WPS Office"), "unified WPS host not recognized");
                    Assert(!FloatingNative.IsWpsContainerPath(@"C:\other\wps.exe", "Another company", "Other tool"), "unrelated WPS-named host accepted");
                    Assert(!FloatingNative.IsWpsPath(@"C:\Office\EXCEL.EXE", "Microsoft", "Excel"), "Excel accepted");
                    Assert(!FloatingNative.IsWpsPath(@"C:\other\et.exe", "Another company", "Other tool"), "unrelated et accepted");
                    using (var host = new Form()) Assert(FloatingNative.ReadTarget(host.Handle) == null, "own application accepted as WPS");
                });
                Test("floating placement follows window and DPI and clamps inside client", delegate {
                    var p = new FloatingPreferences(); var first = FloatingLayout.Place(new Rectangle(100,100,1000,700),p,96);
                    Assert(first == new Rectangle(1040,182,48,48), "initial right ribbon position");
                    Assert(FloatingLayout.Place(new Rectangle(300,200,1200,800),p,96) == new Rectangle(1440,282,48,48), "window move/resize");
                    Assert(FloatingLayout.Place(new Rectangle(100,100,1000,700),p,144) == new Rectangle(1010,223,72,72), "DPI scaling");
                    p.Right = 5000; p.Top = 5000;
                    Assert(FloatingLayout.Place(new Rectangle(-1200,0,800,600),p,96) == new Rectangle(-1200,552,48,48), "multimonitor/clamping");
                });
                Test("floating only shows for available WPS windows without global topmost", delegate {
                    FloatingTarget current = null;
                    using (var context = new FloatingContext(new Store(Path.Combine(root,"float-ui.json")),new FloatingPreferencesStore(Path.Combine(root,"position-"+Guid.NewGuid()+".json")),delegate {return current;},delegate {return new FakeApp();}))
                    {
                        context.Surface.Opacity = 0; Assert(!context.Surface.Visible,"shown without WPS");
                        var foreground=FloatingNative.GetForegroundWindow();
                        current = new FloatingTarget { IsWps=true,ClientBounds=new Rectangle(100,100,1000,700) }; context.RefreshNow();
                        Assert(context.Surface.Visible && !context.Surface.TopMost && !context.Surface.ShowInTaskbar,"WPS visibility or global overlay");
                        Assert(FloatingNative.GetForegroundWindow()==foreground && !context.Surface.Icon.TabStop,"icon show stole foreground/focus");
                        var cp = (CreateParams)typeof(FloatingSurface).GetProperty("CreateParams",BindingFlags.NonPublic|BindingFlags.Instance).GetValue(context.Surface,null);
                        Assert((cp.ExStyle & 0x08000000)!=0,"activation-blocking style missing");
                        current.IsWps=false; context.RefreshNow(); Assert(!context.Surface.Visible,"visible over another app");
                        current.IsWps=true; current.Minimized=true; context.RefreshNow(); Assert(!context.Surface.Visible,"shown when minimized");
                        current.Minimized=false; current.Enabled=false; context.RefreshNow(); Assert(!context.Surface.Visible,"shown over disabled WPS/dialog");
                        current.Enabled=true; current.Visible=false; context.RefreshNow(); Assert(!context.Surface.Visible,"shown when WPS hidden");
                        current.Visible=true; context.RefreshNow(); Assert(context.Surface.Visible,"did not return to WPS");
                    }
                });
                Test("pin menu persists and drag does not apply formatting", delegate {
                    FloatingTarget current = null; var app = new FakeApp();
                    var store = new Store(Path.Combine(root,"drag-presets-"+Guid.NewGuid()+".json")); store.Save(Store.NewFile());
                    var position = new FloatingPreferencesStore(Path.Combine(root,"drag-position-"+Guid.NewGuid()+".json"));
                    using (var context = new FloatingContext(store,position,delegate {return current;},delegate {return app;}))
                    {
                        context.Surface.Opacity=0; current=new FloatingTarget {IsWps=true,ClientBounds=new Rectangle(100,100,1000,700)}; context.RefreshNow();
                        var icon=context.Surface.Icon; var pin=(ToolStripMenuItem)icon.SettingsMenu.Items[2];
                        Assert(context.Pinned && !icon.AllowDrag && pin.Text=="取消固定" && icon.SettingsMenu.Items[0].Text=="设置" && icon.SettingsMenu.Items[1].Text=="撤销上次应用","initial menu");
                        var original=context.Surface.Location;
                        Mouse(icon,"OnMouseDown",MouseButtons.Left,5,5); Mouse(icon,"OnMouseMove",MouseButtons.Left,20,20);
                        Assert(context.Surface.Location==original,"pinned moved"); icon.CancelDrag();
                        pin.PerformClick(); Assert(!context.Pinned && icon.AllowDrag && pin.Text=="固定" && !position.Load().Pinned,"unpin not persisted");
                        Mouse(icon,"OnMouseDown",MouseButtons.Left,5,5); Mouse(icon,"OnMouseMove",MouseButtons.Left,-45,35); Mouse(icon,"OnMouseUp",MouseButtons.Left,5,5);
                        Assert(context.Surface.Location==new Point(original.X-50,original.Y+30),"drag position mismatch");
                        Assert(app.Selection.Font.Size==9,"drag applied default");
                        var saved=position.Load(); Assert(saved.CustomPosition && saved.Right==62 && saved.Top==112,"position not saved");
                        pin.PerformClick(); Assert(context.Pinned && !icon.AllowDrag && position.Load().Pinned,"repin not persisted");
                        original=context.Surface.Location; context.RefreshNow(); Assert(context.Surface.Location==original,"saved placement changed");
                        Mouse(icon,"OnMouseUp",MouseButtons.Left,5,5); Assert(app.Selection.Font.Size==12,"left click after repin failed");
                    }
                    using(var reopened=new FloatingContext(store,position,delegate {return (FloatingTarget)null;},delegate {return app;})) Assert(reopened.Pinned,"pin lost on restart");
                });
                Test("invalid position falls back without touching saved presets", delegate {
                    var path=Path.Combine(root,"bad-position-"+Guid.NewGuid()+".json"); File.WriteAllText(path,"invalid");
                    var store=new Store(Path.Combine(root,"preserved-"+Guid.NewGuid()+".json")); store.Save(Store.NewFile()); var original=File.ReadAllBytes(store.PathName);
                    using(var context=new FloatingContext(store,new FloatingPreferencesStore(path),delegate{return (FloatingTarget)null;},delegate{return new FakeApp();})) Assert(context.Pinned,"invalid preferences fallback");
                    Assert(original.SequenceEqual(File.ReadAllBytes(store.PathName)),"preset data changed");
                });
                Test("launcher only starts worker for WPS and never duplicates it", delegate {
                    bool open=false,running=false; int starts=0;
                    using(var context=new WpsLauncherContext(delegate{return open;},delegate{return running;},delegate{starts++;running=true;},delegate{return false;}))
                    {
                        context.CheckNow(); Assert(starts==0,"worker started without WPS");
                        open=true; context.CheckNow(); Assert(starts==1,"worker did not follow WPS");
                        typeof(WpsLauncherContext).GetField("nextAttempt",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(context,DateTime.MinValue);
                        context.CheckNow(); Assert(starts==1,"duplicate worker");
                        open=false; running=false; context.CheckNow(); Assert(starts==1,"worker started after WPS closed");
                        open=true; context.CheckNow(); Assert(starts==2,"worker did not restart with WPS");
                    }
                });
                Test("floating lifecycle exits when last WPS window closes", delegate {
                    bool open=true; FloatingTarget current=null;
                    using(var context=new FloatingContext(new Store(Path.Combine(root,"life.json")),new FloatingPreferencesStore(Path.Combine(root,"life-position-"+Guid.NewGuid()+".json")),delegate{return current;},delegate{return new FakeApp();},delegate{return open;}))
                    {
                        context.Surface.Opacity=0; current=new FloatingTarget{IsWps=true,ClientBounds=new Rectangle(100,100,1000,700)};context.RefreshNow();
                        Assert(context.Surface.Visible,"no active icon"); open=false;
                        typeof(FloatingContext).GetField("nextLifeCheck",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(context,DateTime.MinValue);
                        context.RefreshNow(); Assert(context.Surface.IsDisposed,"icon retained after last WPS window closes");
                    }
                });
            }
            File.WriteAllLines(Path.Combine(root, "results.txt"), results.ToArray()); foreach (string r in results) Console.WriteLine(r); return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e.ToString()); return 1; }
    }
    static IEnumerable<Control> Descendants(Control c)
    {
        foreach (Control child in c.Controls) { yield return child; foreach (var descendant in Descendants(child)) yield return descendant; }
    }
    static void Mouse(Control control,string method,MouseButtons button,int x,int y)
    {
        typeof(PresetIconControl).GetMethod(method,BindingFlags.NonPublic|BindingFlags.Instance).Invoke(control,new object[]{new MouseEventArgs(button,1,x,y,0)});
    }
    static void Integration(string root, string id)
    {
        string processName = id == "Excel.Application" ? "EXCEL" : "et";
        if (Process.GetProcessesByName(processName).Length != 0) throw new Exception("Spreadsheet process already running; refusing to touch existing instances.");
        dynamic app = null, book = null;
        try
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID(id));
            app.Visible = false; app.DisplayAlerts = false; book = app.Workbooks.Add();
            dynamic sheet = book.Worksheets[1]; dynamic r = sheet.Range["A1:C3"];
            sheet.Range["A1"].Value2 = "测试文字"; sheet.Range["A2"].Value2 = 5; sheet.Range["B2"].Formula = "=A2*2";
            sheet.Range["A1"].Interior.Color = 65535;
            string origFont = Convert.ToString(r.Font.Name); double origSize = Convert.ToDouble(r.Font.Size);
            sheet.Range["A1"].Font.Size = 20;
            double origRowHeight = Convert.ToDouble(r.Rows[1].RowHeight);
            var engine = new Engine(app); engine.Apply(new Preset(), r);
            Assert(Convert.ToDouble(r.Font.Size) == 12 && Convert.ToString(r.Font.Name) == "宋体", "real font mismatch");
            Assert(Math.Abs(Convert.ToDouble(r.RowHeight) - 26) < 0.8 && Math.Abs(Convert.ToDouble(r.ColumnWidth) - 16) < 0.4, "real dimensions mismatch");
            Assert(Convert.ToInt32(r.HorizontalAlignment) == -4108 && Convert.ToInt32(r.VerticalAlignment) == -4108, "real alignment mismatch");
            Assert(Convert.ToString(sheet.Range["A1"].Value2) == "测试文字" && Convert.ToString(sheet.Range["B2"].Formula) == "=A2*2", "real data/formula changed");
            Assert(Convert.ToInt32(sheet.Range["A1"].Interior.Color) == 65535, "real fill changed");
            Assert(UndoManager.CanUndo, "real apply did not record undo");
            UndoManager.UndoLast();
            Assert(Convert.ToDouble(sheet.Range["A1"].Font.Size) == 20, "real mixed cell not restored");
            Assert(Convert.ToDouble(sheet.Range["A2"].Font.Size) == origSize, "real uniform cell not restored");
            Assert(Convert.ToString(r.Font.Name) == origFont, "real font name not restored");
            Assert(Math.Abs(Convert.ToDouble(r.Rows[1].RowHeight) - origRowHeight) < 0.8, "real row height not restored");
            Assert(Convert.ToString(sheet.Range["A1"].Value2) == "测试文字" && Convert.ToString(sheet.Range["B2"].Formula) == "=A2*2", "real undo changed data/formula");
            r.Select(); Assert(Host.Find().Count > 0, "standalone tool cannot find running host");
            Assert(engine.Describe(engine.Target(false)).Contains("A"), "real selected target mismatch");
            r.Rows[1].RowHeight = 30; r.Rows[2].RowHeight = 40; r.Columns[1].ColumnWidth = 10; r.Columns[2].ColumnWidth = 24;
            var p = engine.Capture(r, true); dynamic dest = sheet.Range["E5:G7"]; engine.Apply(p, dest);
            Assert(Math.Abs(Convert.ToDouble(dest.Rows[2].RowHeight) - 40) < 0.8 && Math.Abs(Convert.ToDouble(dest.Columns[2].ColumnWidth) - 24) < 0.4, "real pattern mismatch");
            dynamic orphan = sheet.Range["A20:C26"]; sheet.Range["A20"].Value2 = "孤立行"; sheet.Range["B20"].Font.Bold = true;
            var dp = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Horizontal = null, Vertical = null, Bold = null, Wrap = null, DeleteSingleOrphan = true };
            engine.Apply(dp, orphan);
            Assert(Convert.ToString(sheet.Range["A20"].Value2) != "孤立行", "real orphan row not deleted");
            UndoManager.UndoLast();
            Assert(Convert.ToString(sheet.Range["A20"].Value2) == "孤立行", "real deleted row content not restored");
            Assert(Convert.ToBoolean(sheet.Range["B20"].Font.Bold), "real deleted row formatting not restored");
            book.SaveAs(Path.Combine(root, "integration.xlsx"), 51);
            book.SaveAs(Path.Combine(root, "integration.xls"), 56);
            results.Add("PASS " + id + " " + Convert.ToString(app.Version) + ": font, dimensions, centering, data/formula/fill preservation, undo of mixed formatting and deleted rows, standalone host discovery, selection, capture/replay, XLSX/XLS save");
        }
        finally { if (book != null) { try { book.Close(false); } catch { } } if (app != null) { try { app.Quit(); } catch { } } }
    }
    static void WaitUntil(Func<bool> condition,string failure)
    {
        var clock=Stopwatch.StartNew();
        while(clock.ElapsedMilliseconds<15000) { if(condition()) return; Application.DoEvents(); System.Threading.Thread.Sleep(100); }
        throw new Exception(failure);
    }
    static void FloatingIntegration(string root,string id)
    {
        if(Process.GetProcessesByName("et").Length!=0) throw new Exception("WPS already running; refusing to touch existing instances.");
        if(FloatingLifetime.IsRunning(FloatingLifetime.WatchMutexName)||FloatingLifetime.IsRunning(FloatingLifetime.MutexName)) throw new Exception("Existing format tool running; refusing lifecycle test.");
        string exe=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"TableFormatPresets.exe");
        dynamic app=null,book=null; Process launcher=null;
        try
        {
            launcher=Process.Start(new ProcessStartInfo(exe,"--watch"){UseShellExecute=false,CreateNoWindow=true,WindowStyle=ProcessWindowStyle.Hidden});
            WaitUntil(delegate{return FloatingLifetime.IsRunning(FloatingLifetime.WatchMutexName);},"launcher did not start");
            Assert(!FloatingLifetime.IsRunning(FloatingLifetime.MutexName),"icon worker started without WPS");
            for(int cycle=0;cycle<2;cycle++)
            {
                app=Activator.CreateInstance(Type.GetTypeFromProgID(id));app.DisplayAlerts=false;book=app.Workbooks.Add();app.Visible=true;
                var window=new IntPtr(Convert.ToInt64(app.Hwnd));
                Console.WriteLine("Owned test WPS hwnd="+window+", pid="+FloatingNative.ProcessId(window));
                var initial=FloatingNative.ReadTarget(window);Console.WriteLine(initial==null?"Initial target: null":"Initial target: visible="+initial.Visible+", enabled="+initial.Enabled+", minimized="+initial.Minimized+", client="+initial.ClientBounds);
                FloatingTarget target=null;
                WaitUntil(delegate{target=FloatingNative.ReadTarget(window);return target!=null&&target.CanShow;},"real WPS identity/geometry not recognized: hwnd="+window+", pid="+FloatingNative.ProcessId(window));
                Assert(FloatingNative.HasWpsWindows(),"real WPS window not detected");
                dynamic bound=FloatingNative.ResolveApplication(window);Assert(Convert.ToInt64(bound.Hwnd)==window.ToInt64(),"wrong WPS application bound");
                WaitUntil(delegate{return FloatingLifetime.IsRunning(FloatingLifetime.MutexName);},"icon did not follow WPS startup");
                dynamic range=book.Worksheets[1].Range["A1:C3"];range.Value2="生命周期测试"; range.Select();
                var store=new Store(Path.Combine(root,"real-presets.json"));var file=Store.NewFile(); file.Default.FontSize=15;store.Save(file);
                using(var actions=new PresetIconActions(delegate{return (object)bound;},store)) actions.ApplyDefault();
                Assert(Convert.ToDouble(range.Font.Size)==15&&Convert.ToString(range.Cells[1,1].Value2)=="生命周期测试","real default application failed");
                book.SaveAs(Path.Combine(root,"lifecycle-"+cycle+".xlsx"),51);
                results.Add("PASS real WPS startup cycle "+(cycle+1)+": verified et.exe identity, matching window COM binding, automatic worker start, saved default application");
                book.Close(false);book=null;app.Quit();app=null;
                WaitUntil(delegate{return !FloatingLifetime.IsRunning(FloatingLifetime.MutexName);},"icon worker remained after last WPS window closed");
                results.Add("PASS real WPS close cycle "+(cycle+1)+": icon worker exited, no WPS process terminated by test");
                WaitUntil(delegate{return Process.GetProcessesByName("et").Length==0;},"owned WPS did not exit cleanly");
            }
            Assert(FloatingLifetime.Stop(),"tool stop timed out");
            WaitUntil(delegate{return launcher.HasExited;},"hidden launcher did not exit after stop");
            results.Add("PASS hidden launcher/worker graceful stop without terminating other programs");
        }
        finally
        {
            if(book!=null)try{book.Close(false);}catch{}
            if(app!=null)try{app.Quit();}catch{}
            FloatingLifetime.Stop();if(launcher!=null)launcher.Dispose();
        }
    }
    static void AddinIntegration(string root, string id, bool direct)
    {
        if (Process.GetProcessesByName("et").Length != 0 || Process.GetProcessesByName("EXCEL").Length != 0) throw new Exception("Spreadsheet process already running; refusing registration test.");
        const string prog = "TableFormatPresets.Ribbon", clsid = "{5FA72920-C46C-4924-AD50-35C0D24E378B}";
        var paths = new[] { "Software\\Classes\\" + prog, "Software\\Classes\\CLSID\\" + clsid, "Software\\Microsoft\\Office\\Excel\\Addins\\" + prog, "Software\\Kingsoft\\Office\\ET\\Addins\\" + prog };
        var views = Environment.Is64BitOperatingSystem ? new[] {RegistryView.Registry32, RegistryView.Registry64} : new[] {RegistryView.Registry32};
        foreach (var view in views) using (var key = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
        {
            foreach (string path in paths) using (var existing = key.OpenSubKey(path)) if (existing != null) throw new Exception("Existing addin registration found; refusing to overwrite.");
            using (var wl = key.OpenSubKey("Software\\Kingsoft\\Office\\ET\\AddinsWL")) if (wl != null && wl.GetValue(prog) != null) throw new Exception("Existing WPS addin registration found.");
        }
        dynamic app = null, book = null, addin = null;
        int ownedProcess = 0;
        string traceMarker = typeof(Connect).Assembly.Location + ".trace-enable";
        try
        {
            File.WriteAllText(traceMarker, "integration test only");
            Environment.SetEnvironmentVariable("TABLE_FORMAT_PRESETS_TRACE", Path.Combine(root, "addin-trace.txt"));
            string exe = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TableFormatPresets.exe");
            Type installer = Assembly.LoadFrom(exe).GetType("Program"); MethodInfo register = installer.GetMethod("SetRegistration", BindingFlags.Static | BindingFlags.NonPublic);
            foreach (var view in views) using (var key = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view)) register.Invoke(null, new object[] {key, typeof(Connect).Assembly.Location});
            dynamic standalone = Activator.CreateInstance(Type.GetTypeFromProgID(prog));
            Assert(Convert.ToString(standalone.GetStatus()) == "disconnected", "COM activation failed");
            Console.WriteLine("Managed COM activation succeeded");
            if (direct)
            {
                string testFile = Path.GetFullPath(Path.Combine(root, "..", "wps-integration", "integration.xlsx"));
                Process.Start(new ProcessStartInfo(@"D:\WPS Office\12.8.2.17149\office6\et.exe", "\"" + testFile + "\"") {WindowStyle = ProcessWindowStyle.Hidden});
                for (int i = 0; i < 100; i++)
                {
                    try { app = Marshal.GetActiveObject(id); if (Convert.ToInt32(app.Workbooks.Count) > 0) break; } catch { }
                    System.Threading.Thread.Sleep(100);
                }
                Assert(app != null, "Direct startup did not register COM host"); book = app.ActiveWorkbook;
                var spawned = Process.GetProcessesByName("et"); if (spawned.Length == 1) ownedProcess = spawned[0].Id;
            }
            else { app = Activator.CreateInstance(Type.GetTypeFromProgID(id)); app.Visible = false; app.DisplayAlerts = false; book = app.Workbooks.Add(); }
            Console.WriteLine("Application: " + app.Name + " / " + app.Version);
            foreach (var process in Process.GetProcessesByName("et")) Console.WriteLine("Test host: " + process.MainModule.FileName);
            if (!direct) { app.WindowState = -4140; app.Visible = true; }
            app.COMAddIns.Update(); Console.WriteLine("COMAddIns count=" + app.COMAddIns.Count);
            for (int i = 1; i <= Convert.ToInt32(app.COMAddIns.Count); i++) Console.WriteLine("Listed addin: " + app.COMAddIns.Item(i).ProgId);
            addin = app.COMAddIns.Item(prog); Console.WriteLine("COMAddIn found"); addin.Connect = true;
            Assert(Convert.ToBoolean(addin.Connect), "addin not connected");
            dynamic api = addin.Object; string status = api.GetStatus(); Assert(status.Contains("connected"), "no OnConnection callback");
            results.Add("PASS " + id + " native COM addin discovered, connected, callback GetStatus: " + status);
        }
        finally
        {
            if (addin != null) { try { addin.Connect = false; } catch { } }
            if (book != null) { try { book.Close(false); } catch { } }
            if (app != null)
            {
                try
                {
                    bool empty = Convert.ToInt32(app.Workbooks.Count) == 0; app.Quit();
                    if (empty && ownedProcess != 0)
                    {
                        var process = Process.GetProcessById(ownedProcess);
                        if (!process.WaitForExit(1500)) process.Kill();
                    }
                }
                catch { }
            }
            foreach (var view in views) using (var key = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                foreach (string path in paths) key.DeleteSubKeyTree(path, false);
                using (var wl = key.OpenSubKey("Software\\Kingsoft\\Office\\ET\\AddinsWL", true)) if (wl != null) wl.DeleteValue(prog, false);
            }
            if (File.Exists(traceMarker)) File.Delete(traceMarker);
        }
    }
}
