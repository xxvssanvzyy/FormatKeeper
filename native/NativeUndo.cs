using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace FormatPresets
{
    // Maps WPS's native undo entry to the same managed undo operation as the ribbon.
    internal static class NativeUndo
    {
        const string CommandName = "TableFormatPresets_Undo_4F53";
        const string CommandExport = "PresetUndoCommand";
        const int RegisterFunction = 149;
        const short TypeString = 0x0002;
        const short TypeNumber = 0x0001;
        const short TypeInteger = 0x0800;

        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        delegate int Excel4v(int operation, IntPtr result, int count, IntPtr[] operands);

        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        delegate int Callback();

        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        delegate void SetCallbacks(IntPtr register, IntPtr undo);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr LoadLibrary(string path);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, ExactSpelling = true)]
        static extern IntPtr GetProcAddress(IntPtr module, string symbol);

        [DllImport("user32.dll")]
        static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        static readonly Callback registerCallback = RegisterCommand;
        static readonly Callback undoCallback = UndoCommand;
        static string bridgePath;
        static bool registrationAttempted;
        static bool registered;
        static Action undoAction;

        internal static bool TryArm(object application, Action undo)
        {
            undoAction = null;
            if (application == null || undo == null) return false;
            try
            {
                dynamic app = application;
                if (!IsInProcess(application)) return false;
                if (!registered)
                {
                    if (registrationAttempted) return false;
                    registrationAttempted = true;
                    var assembly = typeof(NativeUndo).Assembly;
                    string directory = Path.GetDirectoryName(assembly.Location);
                    string version = assembly.GetName().Version.ToString(3);
                    string arch = IntPtr.Size == 4 ? "x86" : "x64";
                    bridgePath = Path.Combine(directory, "PresetUndoBridge." + version + "." + arch + ".xll");
                    IntPtr module = LoadLibrary(bridgePath);
                    if (module == IntPtr.Zero) return false;
                    IntPtr bind = GetProcAddress(module, "SetCallbacks");
                    if (bind == IntPtr.Zero) return false;
                    var set = (SetCallbacks)Marshal.GetDelegateForFunctionPointer(bind, typeof(SetCallbacks));
                    set(Marshal.GetFunctionPointerForDelegate(registerCallback), Marshal.GetFunctionPointerForDelegate(undoCallback));
                    app.RegisterXLL(bridgePath);
                    if (!registered) return false;
                }
                app.OnUndo("撤销上次应用表格预设", CommandName);
                undoAction = undo;
                return true;
            }
            catch (Exception error)
            {
                Trace.TraceWarning("Unable to register WPS preset undo: {0}", error.Message);
                return false;
            }
        }

        internal static void Drop()
        {
            undoAction = null;
        }

        internal static bool IsInProcess(object application)
        {
            if (application == null || !Marshal.IsComObject(application)) return false;
            try
            {
                var window = new IntPtr(Convert.ToInt64(((dynamic)application).Hwnd));
                uint owner;
                if (GetWindowThreadProcessId(window, out owner) == 0) return false;
                using (var process = Process.GetCurrentProcess()) return owner == (uint)process.Id;
            }
            catch { return false; }
        }

        static int RegisterCommand()
        {
            try
            {
                if (registered) return 1;
                string directory = Path.GetDirectoryName(Process.GetCurrentProcess().MainModule.FileName);
                IntPtr xllCall = LoadLibrary(Path.Combine(directory, "xlcall32.dll"));
                if (xllCall == IntPtr.Zero) return 0;
                IntPtr excel4v = GetProcAddress(xllCall, "Excel4v");
                if (excel4v == IntPtr.Zero) return 0;
                var excel = (Excel4v)Marshal.GetDelegateForFunctionPointer(excel4v, typeof(Excel4v));
                registered = RegisterCommand(excel);
                return registered ? 1 : 0;
            }
            catch (Exception error)
            {
                Trace.TraceWarning("Unable to register WPS XLL command: {0}", error.Message);
                return 0;
            }
        }

        static bool RegisterCommand(Excel4v excel)
        {
            // Excel4 XLOPER has a union followed by a 16-bit type tag.
            int typeOffset = IntPtr.Size * 2;
            string[] parameters = { bridgePath, CommandExport, "J", CommandName, "" };
            var operands = new IntPtr[parameters.Length + 1];
            var strings = new IntPtr[parameters.Length];
            IntPtr result = Marshal.AllocHGlobal(typeOffset + 8);
            try
            {
                for (int i = 0; i < operands.Length; i++) operands[i] = Marshal.AllocHGlobal(typeOffset + 8);
                for (int i = 0; i < parameters.Length; i++)
                {
                    byte[] text = Encoding.Default.GetBytes(parameters[i]);
                    if (text.Length > 255) return false;
                    strings[i] = Marshal.AllocHGlobal(text.Length + 2);
                    Marshal.WriteByte(strings[i], (byte)text.Length);
                    Marshal.Copy(text, 0, IntPtr.Add(strings[i], 1), text.Length);
                    Marshal.WriteByte(strings[i], text.Length + 1, 0);
                    Marshal.WriteIntPtr(operands[i], strings[i]);
                    Marshal.WriteInt16(operands[i], typeOffset, TypeString);
                }
                Marshal.WriteInt16(operands[parameters.Length], 2);
                Marshal.WriteInt16(operands[parameters.Length], typeOffset, TypeInteger);
                Marshal.WriteInt16(result, typeOffset, 0);
                return excel(RegisterFunction, result, operands.Length, operands) == 0
                    && Marshal.ReadInt16(result, typeOffset) == TypeNumber;
            }
            finally
            {
                foreach (IntPtr value in operands) Marshal.FreeHGlobal(value);
                foreach (IntPtr value in strings) Marshal.FreeHGlobal(value);
                Marshal.FreeHGlobal(result);
            }
        }

        static int UndoCommand()
        {
            Action undo = undoAction;
            if (undo == null) return 0;
            undoAction = null;
            try { undo(); return 1; }
            catch (Exception error)
            {
                Trace.TraceWarning("Unable to undo WPS preset: {0}", error.Message);
                return 0;
            }
        }
    }
}
