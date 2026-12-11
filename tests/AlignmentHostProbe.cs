using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using FormatPresets;

internal static class AlignmentHostProbe
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [STAThread]
    static int Main()
    {
        var existing = new HashSet<uint>();
        foreach (string name in new[] { "wps", "et" })
            foreach (Process process in Process.GetProcessesByName(name))
                using (process) existing.Add((uint)process.Id);

        dynamic app = null, book = null;
        bool ownSession = false;
        try
        {
            using (var filter = new OfficeMessageFilter())
            {
                app = Activator.CreateInstance(Type.GetTypeFromProgID("ket.Application", true));
                var window = new IntPtr(Convert.ToInt64(app.Hwnd));
                uint processId;
                if (GetWindowThreadProcessId(window, out processId) == 0 || existing.Contains(processId)
                    || Convert.ToInt32(app.Workbooks.Count) != 0)
                    throw new InvalidOperationException("WPS did not create an isolated empty process.");
                ownSession = true;
                app.DisplayAlerts = false;
                book = app.Workbooks.Add();
                CheckMixedAlignment((object)app, (object)book.Worksheets[1]);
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
        }
    }

    static void CheckMixedAlignment(object application, object worksheet)
    {
        dynamic sheet = worksheet;
        dynamic range = sheet.Range["A1:L70"];
        range.HorizontalAlignment = 1;
        range.VerticalAlignment = -4107;
        sheet.Range["A2:L2"].HorizontalAlignment = -4131;
        sheet.Range["B1"].HorizontalAlignment = -4152;
        sheet.Range["D4:F4"].HorizontalAlignment = -4130;
        sheet.Range["I20:L68"].HorizontalAlignment = -4117;
        sheet.Range["A9:L9"].VerticalAlignment = -4160;
        sheet.Range["J4"].VerticalAlignment = -4117;
        sheet.Range["A8:C8"].Merge();
        sheet.Range["A8:C8"].HorizontalAlignment = -4152;
        sheet.Range["A1"].Value2 = "测试文字";
        sheet.Range["B1"].Formula = "=1+1";
        sheet.Range["M1"].HorizontalAlignment = -4131;

        var before = new int[70, 12, 2];
        for (int row = 1; row <= 70; row++)
        for (int column = 1; column <= 12; column++)
        {
            dynamic cell = range.Cells[row, column];
            before[row - 1, column - 1, 0] = Convert.ToInt32(cell.HorizontalAlignment);
            before[row - 1, column - 1, 1] = Convert.ToInt32(cell.VerticalAlignment);
        }
        object areaHorizontal = range.HorizontalAlignment;
        object areaVertical = range.VerticalAlignment;
        Console.WriteLine("Aggregate horizontal " + FormatVariant(areaHorizontal) + "; vertical " + FormatVariant(areaVertical));

        var preset = new Preset { FontName = null, FontSize = null, RowHeight = null, ColumnWidth = null, Bold = null, Wrap = null };
        new Engine(application).Apply(preset, (object)range);
        Require(Convert.ToInt32(sheet.Range["B1"].HorizontalAlignment) == -4108, "Preset did not center B1.");
        UndoManager.UndoLast();

        for (int row = 1; row <= 70; row++)
        for (int column = 1; column <= 12; column++)
        {
            dynamic cell = range.Cells[row, column];
            Require(Convert.ToInt32(cell.HorizontalAlignment) == before[row - 1, column - 1, 0], "Wrong horizontal alignment at " + cell.Address);
            Require(Convert.ToInt32(cell.VerticalAlignment) == before[row - 1, column - 1, 1], "Wrong vertical alignment at " + cell.Address);
        }
        Require(Convert.ToBoolean(sheet.Range["A8:C8"].MergeCells), "The merged range changed.");
        Require(Convert.ToString(sheet.Range["A1"].Value2) == "测试文字" && Convert.ToString(sheet.Range["B1"].Formula) == "=1+1", "Sheet content changed.");
        Require(Convert.ToInt32(sheet.Range["M1"].HorizontalAlignment) == -4131, "The adjacent column changed.");
        Console.WriteLine("PASS A1:L70 mixed horizontal and vertical alignment, merged cells, values, formulas and nearby cells.");
    }

    static string FormatVariant(object value)
    {
        return value == null ? "null" : value.GetType().Name + " " + value;
    }

    static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
