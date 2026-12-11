using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using FormatPresets;

internal static class PerformanceHostProbe
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [STAThread]
    static int Main(string[] args)
    {
        string scenario = args.Length == 0 ? "all" : args[0];
        if (scenario != "all" && scenario != "format" && scenario != "delete" && scenario != "wide-delete" && scenario != "limit")
        {
            Console.Error.WriteLine("Usage: PerformanceHostProbe.exe [format|delete|wide-delete|limit]");
            return 2;
        }

        var existingProcesses = new HashSet<uint>();
        foreach (string name in new[] { "wps", "et" })
            foreach (Process process in Process.GetProcessesByName(name))
                using (process) existingProcesses.Add((uint)process.Id);

        dynamic app = null, book = null;
        bool ownSession = false;
        try
        {
            using (var filter = new OfficeMessageFilter())
            {
                app = Activator.CreateInstance(Type.GetTypeFromProgID("ket.Application", true));
                var window = new IntPtr(Convert.ToInt64(app.Hwnd));
                uint processId;
                if (GetWindowThreadProcessId(window, out processId) == 0 || existingProcesses.Contains(processId)
                    || Convert.ToInt32(app.Workbooks.Count) != 0)
                    throw new InvalidOperationException("WPS did not create an isolated empty process.");
                ownSession = true;
                app.DisplayAlerts = false;
                book = app.Workbooks.Add();
                Console.WriteLine("Isolated WPS " + app.Version + ", PID " + processId + "; plugin " + typeof(Engine).Assembly.GetName().Version);
                if (scenario == "all" || scenario == "format") TestMixedFormat((object)app, (object)book.Worksheets[1]);
                if (scenario == "all" || scenario == "delete" || scenario == "wide-delete")
                    TestOrphanRows((object)app, (object)book.Worksheets.Add(), scenario == "wide-delete");
                if (scenario == "limit") TestOversizedGuards((object)app, (object)book.Worksheets[1]);
            }
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error);
            return 1;
        }
        finally
        {
            if (book != null) try { book.Close(false); } catch { }
            if (ownSession) try { if (Convert.ToInt32(app.Workbooks.Count) == 0) app.Quit(); } catch { }
            if (app != null && Marshal.IsComObject((object)app)) Marshal.ReleaseComObject((object)app);
        }
    }

    static void TestMixedFormat(object application, object worksheet)
    {
        dynamic app = application, sheet = worksheet;
        dynamic target = sheet.Range["A1:AF900"];
        target.Font.Name = "Arial";
        target.Font.Size = 11;
        target.Font.Bold = false;
        target.HorizontalAlignment = 1;
        target.VerticalAlignment = -4107;
        target.WrapText = false;
        target.RowHeight = 15;
        target.ColumnWidth = 9;
        sheet.Range["A1:F900"].HorizontalAlignment = -4131;
        sheet.Range["R1:V900"].HorizontalAlignment = -4152;
        sheet.Range["A1:P450"].VerticalAlignment = -4160;
        sheet.Range["Q201:AF450"].VerticalAlignment = -4108;
        sheet.Range["A1:A900"].Font.Size = 18;
        sheet.Range["Q1:Q900"].Font.Bold = true;
        sheet.Range["A301:AF450"].RowHeight = 27;
        sheet.Range["A1:G900"].ColumnWidth = 13;
        sheet.Range["A901:AF901"].RowHeight = 31;
        sheet.Range["AG1"].ColumnWidth = 17;
        sheet.Range["A1"].Value2 = "mixed-format fixture";
        sheet.Range["D450"].Formula = "=3*2";
        sheet.Range["J20:L20"].Merge();
        sheet.Range["J20:L20"].HorizontalAlignment = -4117;

        string[] sampleAddresses = { "A1", "B2", "C350", "D450", "I800", "J20", "L20", "O100", "Q500", "R50", "Y900", "A901", "AG1" };
        var before = new string[sampleAddresses.Length];
        for (int i = 0; i < sampleAddresses.Length; i++)
            before[i] = ReadCell((object)sheet.Range[sampleAddresses[i]]);
        bool originalScreen = Convert.ToBoolean(app.ScreenUpdating);
        var preset = new Preset();
        var engine = new Engine(application);
        var clock = Stopwatch.StartNew();
        Console.WriteLine("START format A1:AF900");
        engine.Apply(preset, (object)target);
        clock.Stop();
        double apply = clock.Elapsed.TotalMilliseconds;
        Console.WriteLine("APPLY format A1:AF900 " + FormatMs(apply));
        Require(Convert.ToInt32(sheet.Range["A1"].HorizontalAlignment) == -4108, "Formatting did not center the target.");
        Require(Convert.ToDouble(sheet.Range["A1"].Font.Size) == 12, "Formatting did not change the font size.");
        Require(Convert.ToBoolean(app.ScreenUpdating) == originalScreen, "ScreenUpdating changed after Apply.");
        clock.Restart();
        UndoManager.UndoLast();
        clock.Stop();
        double undo = clock.Elapsed.TotalMilliseconds;
        for (int i = 0; i < sampleAddresses.Length; i++)
            Require(ReadCell((object)sheet.Range[sampleAddresses[i]]) == before[i], "Undo changed the original state at " + sampleAddresses[i] + ".");
        Require(Convert.ToBoolean(app.ScreenUpdating) == originalScreen, "ScreenUpdating changed after undo.");
        Console.WriteLine("PASS format A1:AF900; apply " + FormatMs(apply) + "; undo " + FormatMs(undo));
    }

    static void TestOrphanRows(object application, object worksheet, bool wide)
    {
        dynamic sheet = worksheet;
        string distantColumn = wide ? "IV" : "BL";
        sheet.Range["C1:C2"].Value2 = "heading";
        for (int row = 5; row <= 60; row += 5)
            sheet.Range["C" + row].Value2 = "orphan " + row;
        sheet.Range["C70:C71"].Value2 = "surviving block";
        sheet.Range["A5"].Formula = "=1+2";
        sheet.Range["G5"].NumberFormat = "@";
        sheet.Range["G5"].Value2 = "001";
        sheet.Range["H10:I10"].Merge();
        sheet.Range["H10"].Value2 = "merged deleted row";
        sheet.Range[distantColumn + "5"].Value2 = "far orphan data";
        sheet.Range[distantColumn + "10"].Interior.Color = 65535;
        sheet.Range[distantColumn + "71"].Formula = "=6+7";
        sheet.Rows[5].RowHeight = 26;
        dynamic border = sheet.Range["C5"].Borders[9];
        border.Color = 255;
        border.LineStyle = 1;

        string[] sampleAddresses = { "A5", "C5", "C6", "G5", "H10", "H11", "C60", "C70", "C71", distantColumn + "5", distantColumn + "10", distantColumn + "71" };
        var before = new string[sampleAddresses.Length];
        for (int i = 0; i < sampleAddresses.Length; i++)
            before[i] = ReadCell((object)sheet.Range[sampleAddresses[i]]);
        var preset = new Preset {
            FontName = null, FontSize = null, Bold = null, Horizontal = null, Vertical = null,
            Wrap = null, RowHeight = null, ColumnWidth = null, DeleteSingleOrphan = true
        };
        var engine = new Engine(application);
        Console.WriteLine("START delete 12 rows across A:" + distantColumn);
        var clock = Stopwatch.StartNew();
        engine.Apply(preset, (object)sheet.Range["C1:F72"]);
        clock.Stop();
        double apply = clock.Elapsed.TotalMilliseconds;
        Console.WriteLine("APPLY delete 12 rows across A:" + distantColumn + " " + FormatMs(apply));
        Require(Convert.ToString(sheet.Range["C58"].Value2) == "surviving block", "Expected twelve orphan rows to be deleted.");
        Require(Convert.ToString(sheet.Range[distantColumn + "59"].Formula) == "=6+7", "The far surviving formula did not move with its row.");
        clock.Restart();
        UndoManager.UndoLast();
        clock.Stop();
        double undo = clock.Elapsed.TotalMilliseconds;
        for (int i = 0; i < sampleAddresses.Length; i++)
            Require(ReadCell((object)sheet.Range[sampleAddresses[i]]) == before[i], "Undo changed the original state at " + sampleAddresses[i] + ".");
        Console.WriteLine("PASS delete 12 rows across A:" + distantColumn + "; apply " + FormatMs(apply) + "; undo " + FormatMs(undo));
    }

    static string ReadCell(object reference)
    {
        dynamic cell = reference, font = cell.Font, edge = cell.Borders[9];
        int lineStyle = Convert.ToInt32(edge.LineStyle);
        string border = lineStyle == -4142 ? "none" : lineStyle + ":" + edge.Color + ":" + edge.Weight;
        bool merged = Convert.ToBoolean(cell.MergeCells);
        return String.Join("|", new object[] { cell.Value2, cell.Formula, cell.NumberFormat, cell.HorizontalAlignment,
            cell.VerticalAlignment, cell.WrapText, cell.RowHeight, cell.ColumnWidth, font.Name, font.Size, font.Bold,
            cell.Interior.Color, border, merged ? cell.MergeArea.Address : "none" });
    }

    static string FormatMs(double milliseconds) { return milliseconds.ToString("0.0", CultureInfo.InvariantCulture) + " ms"; }

    static void TestOversizedGuards(object application, object worksheet)
    {
        dynamic app = application, sheet = worksheet;
        sheet.Range["A1"].Value2 = "large-selection fixture";
        sheet.Range["A1"].HorizontalAlignment = -4131;
        sheet.Range["D2"].HorizontalAlignment = -4152;
        string before = ReadCell((object)sheet.Range["A1"]);
        bool initialScreen = Convert.ToBoolean(app.ScreenUpdating);
        var engine = new Engine(application);
        var preset = new Preset { FontName = null, FontSize = null, Bold = null, Vertical = null,
            Wrap = null, RowHeight = null, ColumnWidth = null };
        engine.Apply(preset, (object)sheet.Range["D2"]);
        Require(UndoManager.CanUndo, "The preparatory change did not create an undo record.");
        string previousUndo = UndoManager.LastDescription;

        CheckRejectedApply(engine, new Preset(), (object)sheet.Range["A1:AF40000"], "oversized formatting");
        preset.Horizontal = null;
        preset.DeleteSingleOrphan = true;
        CheckRejectedApply(engine, preset, (object)sheet.Range["A1:XFD5000"], "oversized orphan-row scan");

        Require(ReadCell((object)sheet.Range["A1"]) == before, "An oversized selection was partially modified before rejection.");
        Require(UndoManager.CanUndo && UndoManager.LastDescription == previousUndo, "A rejection replaced the existing undo record.");
        Require(Convert.ToBoolean(app.ScreenUpdating) == initialScreen, "ScreenUpdating was changed by rejection.");
        UndoManager.UndoLast();
        Require(Convert.ToInt32(sheet.Range["D2"].HorizontalAlignment) == -4152, "The earlier operation could not be undone after a rejection.");
        Console.WriteLine("PASS oversized rejections preserved formatting, contents, ScreenUpdating and the previous undo record.");
    }

    static void CheckRejectedApply(Engine engine, Preset preset, object selection, string description)
    {
        var clock = Stopwatch.StartNew();
        try
        {
            engine.Apply(preset, selection);
            throw new InvalidOperationException("An oversized selection was unexpectedly applied.");
        }
        catch (InvalidOperationException error)
        {
            Require(error.Message.Contains("尚未修改"), "Unexpected oversized-selection error: " + error.Message);
        }
        clock.Stop();
        Require(clock.Elapsed.TotalSeconds < 3, "Oversized selection rejection took more than three seconds.");
        Console.WriteLine("PASS " + description + " rejected before edits in " + FormatMs(clock.Elapsed.TotalMilliseconds));
    }

    static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
