using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;

internal static class RibbonHostProbe
{
    const string ProgId = "TableFormatPresets.Ribbon";
    const string ClassId = "{5FA72920-C46C-4924-AD50-35C0D24E378B}";

    [STAThread]
    public static int Main(string[] args)
    {
        var existing = new HashSet<uint>();
        foreach (string name in new[] { "wps", "et" })
            foreach (Process process in Process.GetProcessesByName(name))
                using (process) existing.Add((uint)process.Id);

        dynamic app = null, book = null;
        bool ownBlankSession = false;
        try
        {
            string expectedVersion = new Version(args.Length == 0 ? "1.0.0" : args[0]).ToString(3);
            if (Environment.Is64BitOperatingSystem) CheckRegistration(RegistryView.Registry64, expectedVersion);
            CheckRegistration(RegistryView.Registry32, expectedVersion);

            string presetStore = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "TableFormatPresets", "presets.json");
            Console.WriteLine("Preset store present: " + File.Exists(presetStore));

            var ribbonType = Type.GetTypeFromProgID(ProgId, true);
            dynamic standalone = Activator.CreateInstance(ribbonType);
            Require(Convert.ToString(standalone.GetStatus()) == "disconnected", "Standalone ribbon activation failed.");

            app = Activator.CreateInstance(Type.GetTypeFromProgID("ket.Application", true));
            uint testProcess;
            var window = new IntPtr(Convert.ToInt64(app.Hwnd));
            Require(GetWindowThreadProcessId(window, out testProcess) != 0 && !existing.Contains(testProcess)
                && Convert.ToInt32(app.Workbooks.Count) == 0, "WPS did not create a new empty process.");
            ownBlankSession = true;
            app.DisplayAlerts = false;
            book = app.Workbooks.Add();
            app.WindowState = -4140;
            app.Visible = true;

            dynamic ribbon = WaitForRibbon((object)app);
            string status = ribbon.GetStatus();
            Require(status == "TableFormatPresets " + expectedVersion + " connected", "Different ribbon version connected: " + status);
            Console.WriteLine("PASS WPS " + app.Version + " loaded the installed add-in: " + status);
            if (File.Exists(presetStore))
            {
                CheckApplyUndo((object)book, (object)ribbon, delegate(object sheet) { ribbon.UndoLast((dynamic)sheet); });
                if (args.Length > 1 && args[1] == "--native")
                {
                    CheckApplyUndo((object)book, (object)ribbon, delegate { app.CommandBars.ExecuteMso("Undo"); });
                    CheckNativeEditUndo((object)app, (object)book, (object)ribbon);
                    if (Array.IndexOf(args, "--large") >= 0) CheckLargeNativeUndo((object)app, (object)book, (object)ribbon);
                    if (Array.IndexOf(args, "--keys") >= 0)
                        CheckApplyUndo((object)book, (object)ribbon, delegate { SendWpsKeys((object)app, "^z"); });
                }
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
            if (ownBlankSession) { try { if (Convert.ToInt32(app.Workbooks.Count) == 0) app.Quit(); } catch { } }
        }
    }

    static void CheckRegistration(RegistryView view, string expectedVersion)
    {
        using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
        using (var registration = machine.OpenSubKey(@"Software\Kingsoft\Office\ET\Addins\" + ProgId))
        using (var server = machine.OpenSubKey(@"Software\Classes\CLSID\" + ClassId + @"\InprocServer32"))
        {
            Require(registration != null, "Missing WPS add-in registration in " + view + ".");
            Require(server != null, "Missing COM class registration in " + view + ".");
            Require(Convert.ToInt32(registration.GetValue("LoadBehavior")) == 3,
                "WPS startup load behavior is not 3 in " + view + ".");
            string codeBase = Convert.ToString(server.GetValue("CodeBase"));
            var assemblyPath = new Uri(codeBase);
            Require(assemblyPath.IsFile && File.Exists(assemblyPath.LocalPath), "Registered assembly file is missing in " + view + ".");
            var assembly = AssemblyName.GetAssemblyName(assemblyPath.LocalPath);
            Require(String.Equals(Convert.ToString(server.GetValue("Assembly")), assembly.FullName, StringComparison.Ordinal),
                "Registered assembly identity does not match the installed DLL in " + view + ".");
            string displayVersion = FileVersionInfo.GetVersionInfo(assemblyPath.LocalPath).ProductVersion;
            Require(displayVersion == expectedVersion, "Registered product version in " + view + " is " + displayVersion + ".");
            Console.WriteLine("PASS " + view + " registrations, startup load behavior and product version " + displayVersion);
        }
    }

    static object WaitForRibbon(object application)
    {
        dynamic app = application;
        var elapsed = Stopwatch.StartNew();
        string problem = "WPS has not exposed the registered add-in.";
        while (elapsed.ElapsedMilliseconds < 8000)
        {
            try
            {
                dynamic addin = app.COMAddIns.Item(ProgId);
                if (Convert.ToBoolean(addin.Connect))
                {
                    dynamic api = addin.Object;
                    if (api != null)
                    {
                        string status = Convert.ToString(api.GetStatus());
                        if (status.EndsWith(" connected", StringComparison.Ordinal)) return api;
                        problem = "WPS add-in status: " + status;
                    }
                    else problem = "WPS reports the add-in as connected, but its callback object is unavailable.";
                }
                else problem = "WPS discovered the add-in without connecting it on startup.";
            }
            catch (Exception error) { problem = error.Message; }
            Thread.Sleep(150);
        }
        throw new InvalidOperationException(problem);
    }

    static void CheckApplyUndo(object workbook, object callbacks, Action<object> undo)
    {
        dynamic book = workbook, ribbon = callbacks;
        dynamic sheet = book.Worksheets[1];
        // A continuous block longer than the largest deletable block prevents a preset
        // with orphan-row deletion enabled from removing this test selection.
        dynamic range = sheet.Range["A1:C101"];
        sheet.Range["A1:A101"].Value2 = 1;
        sheet.Range["B1"].Formula = "=A1+1";
        range.Font.Name = "Arial";
        sheet.Range["A1"].Font.Size = 22;
        sheet.Range["B1"].Font.Size = 17;
        sheet.Range["A1"].HorizontalAlignment = -4131;
        sheet.Range["B1"].HorizontalAlignment = -4152;
        sheet.Range["A1"].VerticalAlignment = -4160;
        sheet.Range["B1"].VerticalAlignment = -4107;
        range.Rows[1].RowHeight = 51;
        range.Columns[1].ColumnWidth = 23;
        range.Select();
        string before = ReadOriginalFormat((object)sheet);
        ribbon.ApplyDefault(sheet);
        Require(before != ReadOriginalFormat((object)sheet), "Apply preset callback did not change the test selection.");
        sheet.Range["G9"].Select();
        undo((object)sheet);
        Require(before == ReadOriginalFormat((object)sheet), "Undo callback did not restore the original selection.");
        Require(Convert.ToDouble(sheet.Range["A1"].Value2) == 1 && Convert.ToString(sheet.Range["B1"].Formula) == "=A1+1",
            "Undo callback changed cell contents.");
        Console.WriteLine("PASS undo restored the original selection after the installed ribbon applied a preset.");
    }

    [DllImport("user32.dll")]
    static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);

    [DllImport("user32.dll")]
    static extern bool SetForegroundWindow(IntPtr window);

    [DllImport("user32.dll")]
    static extern bool ShowWindowAsync(IntPtr window, int command);

    [DllImport("user32.dll")]
    static extern bool IsWindowVisible(IntPtr window);

    static void SendWpsKeys(object application, string keys)
    {
        dynamic app = application;
        app.WindowState = -4143;
        app.ActiveWindow.Activate();
        var window = new IntPtr(Convert.ToInt64(app.Hwnd));
        ShowWindowAsync(window, 9);
        SetForegroundWindow(window);
        uint expected;
        GetWindowThreadProcessId(window, out expected);
        var wait = Stopwatch.StartNew();
        uint actual = 0;
        while (wait.ElapsedMilliseconds < 2500)
        {
            GetWindowThreadProcessId(GetForegroundWindow(), out actual);
            if (expected != 0 && expected == actual)
            {
                app.SendKeys(keys, true);
                Thread.Sleep(250);
                return;
            }
            Thread.Sleep(50);
        }
        throw new InvalidOperationException("The isolated WPS window did not get keyboard focus. Window visible: " +
            IsWindowVisible(window) + ", expected process: " + expected + ", foreground process: " + actual + ".");
    }

    static void CheckNativeEditUndo(object application, object workbook, object callbacks)
    {
        dynamic app = application, ribbon = callbacks;
        dynamic sheet = ((dynamic)workbook).Worksheets[1];
        dynamic cell = sheet.Range["H20"];
        cell.Value2 = 4;
        sheet.Range["A1:C101"].Select();
        ribbon.ApplyDefault(sheet);
        string applied = ReadOriginalFormat((object)sheet);
        cell.Select();
        app.CommandBars.ExecuteMso("ClearContents");
        Require(cell.Value2 == null, "WPS did not clear the test cell.");
        app.CommandBars.ExecuteMso("Undo");
        Require(Convert.ToInt32(cell.Value2) == 4 && ReadOriginalFormat((object)sheet) == applied,
            "WPS undo did not restore the newer edit while retaining preset formatting.");
        Console.WriteLine("PASS WPS native Undo gave the newer ordinary edit priority over the preset.");
    }

    static void CheckLargeNativeUndo(object application, object workbook, object callbacks)
    {
        dynamic app = application, book = workbook, ribbon = callbacks;
        dynamic sheet = book.Worksheets.Add();
        dynamic area = sheet.Range["A1:AF900"];
        area.Font.Size = 11;
        area.Font.Name = "Arial";
        area.HorizontalAlignment = 1;
        area.VerticalAlignment = -4107;
        sheet.Range["A1:A900"].Value2 = 1;
        sheet.Range["A1:J900"].HorizontalAlignment = -4131;
        sheet.Range["K1:AF900"].HorizontalAlignment = -4152;
        sheet.Range["A1:AF450"].VerticalAlignment = -4160;
        sheet.Range["B1:B900"].Font.Size = 17;
        sheet.Range["A401:AF900"].RowHeight = 29;
        sheet.Range["AA900"].Formula = "=A900+1";
        area.Select();

        string before = ReadOriginalFormat((object)sheet);
        var clock = Stopwatch.StartNew();
        ribbon.ApplyDefault(sheet);
        long apply = clock.ElapsedMilliseconds;
        Require(before != ReadOriginalFormat((object)sheet), "The installed preset did not change the large selection.");
        clock.Restart();
        app.CommandBars.ExecuteMso("Undo");
        long undo = clock.ElapsedMilliseconds;
        Require(before == ReadOriginalFormat((object)sheet), "The native Undo changed original formats at the start of the large selection.");
        Require(Convert.ToInt32(sheet.Range["AA900"].HorizontalAlignment) == -4152 && Convert.ToInt32(sheet.Range["AA900"].VerticalAlignment) == -4107
            && Convert.ToString(sheet.Range["AA900"].Formula) == "=A900+1", "Native Undo changed the tail of the large selection.");
        Console.WriteLine("PASS installed WPS native undo on 900×32: apply " + apply + " ms, undo " + undo + " ms.");
    }

    static string ReadOriginalFormat(object worksheet)
    {
        dynamic sheet = worksheet;
        dynamic first = sheet.Range["A1"], second = sheet.Range["B1"];
        return String.Join("|", new object[] { first.Font.Name, first.Font.Size, second.Font.Size, first.Font.Bold,
            first.RowHeight, first.ColumnWidth, first.HorizontalAlignment, second.HorizontalAlignment,
            first.VerticalAlignment, second.VerticalAlignment, first.WrapText });
    }

    static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
