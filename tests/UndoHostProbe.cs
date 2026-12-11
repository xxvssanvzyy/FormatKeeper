using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using FormatPresets;

internal static class UndoHostProbe
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [STAThread]
    public static int Main(string[] args)
    {
        string progId = args.Length == 0 ? "ket.Application" : args[0];
        bool checkReferences = Array.IndexOf(args, "--check-references") >= 0;
        var existingProcessIds = new HashSet<uint>();
        foreach (string processName in new[] { "wps", "et", "excel" })
            foreach (Process process in Process.GetProcessesByName(processName))
                using (process) existingProcessIds.Add((uint)process.Id);

        dynamic app = null, book = null;
        bool ownsSession = false;
        try
        {
            using (var filter = new OfficeMessageFilter())
            {
                app = Activator.CreateInstance(Type.GetTypeFromProgID(progId, true));
                var window = new IntPtr(Convert.ToInt64(app.Hwnd));
                uint processId;
                if (GetWindowThreadProcessId(window, out processId) == 0 || existingProcessIds.Contains(processId)
                    || Convert.ToInt32(app.Workbooks.Count) != 0)
                {
                    Console.Error.WriteLine("The automation host did not create an isolated empty process.");
                    return 2;
                }
                Console.WriteLine("Isolated spreadsheet process " + processId + ".");
                ownsSession = true;
                app.DisplayAlerts = false;
                book = app.Workbooks.Add();
                CheckDeletedRows((object)app, (object)book.Worksheets[1], checkReferences);
                Console.WriteLine("PASS " + progId + " " + app.Version + ": deleted rows and surviving formats");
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
            if (book != null) { try { book.Close(false); } catch { } }
            if (ownsSession) { try { if (Convert.ToInt32(app.Workbooks.Count) == 0) app.Quit(); } catch { } }
            if (app != null && Marshal.IsComObject((object)app)) Marshal.ReleaseComObject((object)app);
        }
    }

    static void CheckDeletedRows(object app, object worksheet, bool checkReferences)
    {
        dynamic sheet = worksheet;
        sheet.Range["C5"].Value2 = "first orphan";
        sheet.Range["C7"].Value2 = "second orphan";
        sheet.Range["C9"].Value2 = 9;
        sheet.Range["C10"].Value2 = 10;
        sheet.Range["C11"].Value2 = 11;
        sheet.Range["A5"].NumberFormat = "@";
        sheet.Range["A5"].Value2 = "001";
        sheet.Range["B5"].Formula = "'=literal text";
        sheet.Range["A7"].Value2 = true;
        sheet.Range["F5"].Formula = "=C10+1";
        sheet.Range["F7"].Formula = "=C11+2";
        sheet.Range["F11"].Formula = "=C10+3";
        sheet.Range["G5"].Interior.Color = 65535;
        sheet.Range["G5"].Font.Bold = true;
        sheet.Range["H5"].Value2 = "merged text";
        sheet.Range["H5:I5"].Merge();
        sheet.Range["C10"].Font.Size = 19;
        sheet.Range["E11"].Font.Bold = true;
        SetBorder((object)sheet.Range["B5"], 10, 1, 4, 65535);
        SetBorder((object)sheet.Range["C5"], 8, -4115, 2, 16711680);
        SetBorder((object)sheet.Range["E7"], 5, 1, 2, 255);
        SetBorder((object)sheet.Range["G10"], 8, 1, 2, 255);
        sheet.Rows[5].RowHeight = 19;
        sheet.Rows[10].RowHeight = 33;
        if (checkReferences) sheet.Range["H2"].Formula = "=C5";

        var checks = new List<KeyValuePair<string, Func<object>>> {
            Check("A5 text value and type", () => sheet.Range["A5"].Value2),
            Check("A5 text number format", () => sheet.Range["A5"].NumberFormat),
            Check("B5 equals-prefixed text value and type", () => sheet.Range["B5"].Value2),
            Check("B5 remains a constant", () => sheet.Range["B5"].HasFormula),
            Check("A7 Boolean value and type", () => sheet.Range["A7"].Value2),
            Check("C5 first orphan", () => sheet.Range["C5"].Value2),
            Check("C6 original gap", () => sheet.Range["C6"].Value2),
            Check("C7 second orphan", () => sheet.Range["C7"].Value2),
            Check("C8 original gap", () => sheet.Range["C8"].Value2),
            Check("F5 deleted formula references original C10", () => sheet.Range["F5"].Formula),
            Check("F7 deleted formula references original C11", () => sheet.Range["F7"].Formula),
            Check("F11 surviving formula references original C10", () => sheet.Range["F11"].Formula),
            Check("G5 deleted fill color", () => sheet.Range["G5"].Interior.Color),
            Check("G5 deleted font bold", () => sheet.Range["G5"].Font.Bold),
            Check("H5 merged content", () => sheet.Range["H5"].Value2),
            Check("H5:I5 merge extent", () => sheet.Range["H5"].MergeArea.Address),
            Check("C10 surviving font size", () => sheet.Range["C10"].Font.Size),
            Check("E11 surviving font bold", () => sheet.Range["E11"].Font.Bold),
            Check("row 5 height", () => sheet.Rows[5].RowHeight),
            Check("row 10 height", () => sheet.Rows[10].RowHeight)
        };
        if (checkReferences) checks.Add(Check("H2 formula referenced deleted C5", () => sheet.Range["H2"].Formula));
        for (int row = 4; row <= 11; row++)
            for (int column = 1; column <= 9; column++)
            {
                string address = ((char)('A' + column - 1)).ToString() + row;
                checks.Add(Check(address + " borders after reinserting rows", () => ReadBorders((object)sheet.Range[address])));
            }

        var original = new object[checks.Count];
        for (int i = 0; i < checks.Count; i++) original[i] = checks[i].Value();

        var preset = new Preset {
            FontName = null, FontSize = 14, RowHeight = 28, ColumnWidth = null,
            Horizontal = null, Vertical = null, Bold = false, Wrap = null, DeleteSingleOrphan = true
        };
        new Engine(app).Apply(preset, (object)sheet.Range["C4:E12"]);
        if (Object.Equals((object)sheet.Range["C5"].Value2, "first orphan") ||
            Convert.ToDouble(sheet.Range["C8"].Value2) != 10 || !UndoManager.CanUndo)
            throw new InvalidOperationException("The preset did not delete both orphan rows and record undo.");

        UndoManager.UndoLast();
        var failures = new List<string>();
        for (int i = 0; i < checks.Count; i++)
        {
            object actual = checks[i].Value();
            if (!Object.Equals(original[i], actual))
                failures.Add(checks[i].Key + " expected [" + original[i] + "] but received [" + actual + "]");
        }
        if (failures.Count != 0) throw new InvalidOperationException(String.Join(Environment.NewLine, failures));
    }

    static KeyValuePair<string, Func<object>> Check(string name, Func<object> read)
    {
        return new KeyValuePair<string, Func<object>>(name, read);
    }

    static void SetBorder(object range, int edge, int style, int weight, int color)
    {
        dynamic border = ((dynamic)range).Borders[edge];
        border.Weight = weight;
        border.Color = color;
        border.LineStyle = style;
    }

    static string ReadBorders(object range)
    {
        var values = new List<string>();
        foreach (int edge in new[] { 5, 6, 7, 8, 9, 10 })
        {
            dynamic border = ((dynamic)range).Borders[edge];
            int style = Convert.ToInt32(border.LineStyle);
            values.Add(style == -4142 ? "none" : style + "/" + border.Weight + "/" + border.Color);
        }
        return String.Join(", ", values);
    }
}
