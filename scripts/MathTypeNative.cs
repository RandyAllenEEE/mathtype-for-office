using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

// Uses the desktop MathType API and standard COM marshaling. No clipboard or editor verbs.
public sealed class MathTypeNativeApi : IDisposable
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryEx(string path, IntPtr file, uint flags);
    [DllImport("kernel32.dll", CharSet = CharSet.Ansi, ExactSpelling = true)]
    private static extern IntPtr GetProcAddress(IntPtr module, string name);
    [DllImport("kernel32.dll")] private static extern bool FreeLibrary(IntPtr module);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Connect(short start, short timeout);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Disconnect();
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int SetEquation(IntPtr dispatch, int language, IntPtr text, int length);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int CloseEquation(int save, IntPtr dispatch);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int ResetTransform();
    [UnmanagedFunctionPointer(CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    private delegate int SetTranslator(ushort options, string name);
    [UnmanagedFunctionPointer(CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    private delegate int TransformEquation(short source, short sourceFormat, byte[] input, int inputSize,
        short target, short targetFormat, [Out] byte[] output, int outputSize, string path, ref TransformDimensions dimensions);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TransformStatus(short item);

    [StructLayout(LayoutKind.Sequential)]
    private struct TransformDimensions { public int Baseline, Left, Top, Right, Bottom; }
    private IntPtr module;
    private bool connected;
    private Disconnect disconnect;
    private SetEquation setEquation;
    private CloseEquation closeEquation;
    private SetEquation setEquationBytes;
    public string LibraryPath { get; private set; }

    public MathTypeNativeApi(string path)
    {
        LibraryPath = Path.GetFullPath(path);
        module = LoadLibraryEx(LibraryPath, IntPtr.Zero, 0x1100);
        if (module == IntPtr.Zero) throw new InvalidOperationException("Cannot load MathType DLL: " + Marshal.GetLastWin32Error());
        try
        {
            disconnect = Export<Disconnect>("MTAPIDisconnect");
            setEquation = Export<SetEquation>("MTSetEqnFromLangStr");
            setEquationBytes = Export<SetEquation>("MTSetEqnFromLangBytes");
            closeEquation = Export<CloseEquation>("MTCloseOleObject");
            int result = Export<Connect>("MTAPIConnect")(0, 15);
            if (result != 0) throw new InvalidOperationException("MTAPIConnect returned " + result);
            connected = true;
        }
        catch { Dispose(); throw; }
    }

    private T Export<T>(string name) where T : Delegate
    {
        IntPtr address = GetProcAddress(module, name);
        if (address == IntPtr.Zero) throw new InvalidOperationException("MathType DLL has no " + name);
        return Marshal.GetDelegateForFunctionPointer<T>(address);
    }

    public int Write(object equation, string tex)
    {
        IntPtr dispatch = Marshal.GetIDispatchForObject(equation);
        IntPtr text = Marshal.StringToHGlobalUni(tex);
        try { return setEquation(dispatch, 1, text, tex.Length); }
        finally { Marshal.FreeHGlobal(text); Marshal.Release(dispatch); }
    }

    public int WriteMtef(object equation, byte[] data)
    {
        if (data == null || data.Length < 6 || data[0] != 5) throw new ArgumentException("Expected MTEF 5 bytes.");
        IntPtr dispatch = Marshal.GetIDispatchForObject(equation);
        IntPtr buffer = Marshal.AllocHGlobal(data.Length);
        try { Marshal.Copy(data, 0, buffer, data.Length); return setEquationBytes(dispatch, 3, buffer, data.Length); }
        finally { Marshal.FreeHGlobal(buffer); Marshal.Release(dispatch); }
    }

    public int Save(object equation)
    {
        IntPtr dispatch = Marshal.GetIDispatchForObject(equation);
        try { return closeEquation(1, dispatch); }
        finally { Marshal.Release(dispatch); }
    }

    public string ExportMathML(byte[] mtef)
    {
        if (mtef == null || mtef.Length < 6 || mtef[0] != 5) throw new ArgumentException("Expected MTEF 5 bytes.");
        var reset = Export<ResetTransform>("MTXFormReset");
        var translator = Export<SetTranslator>("MTXFormSetTranslator");
        var transform = Export<TransformEquation>("MTXFormEqn");
        var status = Export<TransformStatus>("MTXFormGetStatus");
        int result = reset();
        if (result != 0) throw new InvalidOperationException("MTXFormReset returned " + result);
        result = translator(0, "MathML3 (namespace attr).tdl");
        if (result != 0) throw new InvalidOperationException("MathML 3 translator unavailable (" + result + ").");
        byte[] output = new byte[16384];
        var dimensions = new TransformDimensions();
        result = transform(-3, 4, mtef, mtef.Length, -3, 7, output, output.Length, "", ref dimensions);
        if (result == -9)
        {
            int required = status(-1);
            if (required <= output.Length || required > 8 * 1024 * 1024)
                throw new InvalidOperationException("Invalid MathML buffer size: " + required);
            output = new byte[required + 1];
            result = transform(-3, 4, mtef, mtef.Length, -3, 7, output, output.Length, "", ref dimensions);
        }
        if (result != 0) throw new InvalidOperationException("MTXFormEqn returned " + result);
        int end = Array.IndexOf(output, (byte)0);
        if (end <= 0) throw new InvalidOperationException("The MathML translation is empty or unterminated.");
        return new UTF8Encoding(false, true).GetString(output, 0, end).Trim();
    }

    public static double[] NaturalSize(object equation)
    {
        OleSize size;
        int code = ((INativeOleObject)equation).GetExtent(1, out size);
        if (code != 0) Marshal.ThrowExceptionForHR(code);
        if (size.Width <= 0 || size.Height <= 0) throw new InvalidOperationException("MathType returned an invalid natural extent.");
        return new double[] { size.Width * 72.0 / 2540.0, size.Height * 72.0 / 2540.0 };
    }

    public void Dispose()
    {
        if (connected) { connected = false; disconnect(); }
        if (module != IntPtr.Zero) { FreeLibrary(module); module = IntPtr.Zero; }
    }
}

[StructLayout(LayoutKind.Sequential)]
public struct OleSize { public int Width; public int Height; }

[ComImport, Guid("00000112-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface INativeOleObject
{
    [PreserveSig] int SetClientSite(IntPtr site);
    [PreserveSig] int GetClientSite(out IntPtr site);
    [PreserveSig] int SetHostNames(IntPtr app, IntPtr obj);
    [PreserveSig] int Close(uint option);
    [PreserveSig] int SetMoniker(uint which, IntPtr moniker);
    [PreserveSig] int GetMoniker(uint assign, uint which, out IntPtr moniker);
    [PreserveSig] int InitFromData(IntPtr data, bool creation, uint reserved);
    [PreserveSig] int GetClipboardData(uint reserved, out IntPtr data);
    [PreserveSig] int DoVerb(int verb, IntPtr message, IntPtr site, int index, IntPtr parent, IntPtr rect);
    [PreserveSig] int EnumVerbs(out IntPtr verbs);
    [PreserveSig] int Update();
    [PreserveSig] int IsUpToDate();
    [PreserveSig] int GetUserClassID(out Guid id);
    [PreserveSig] int GetUserType(uint form, out IntPtr name);
    [PreserveSig] int SetExtent(uint aspect, ref OleSize size);
    [PreserveSig] int GetExtent(uint aspect, out OleSize size);
}

public static class MathTypeNativeWindows
{
    private delegate bool Visitor(IntPtr window, IntPtr parameter);
    [DllImport("user32.dll")] private static extern bool EnumWindows(Visitor callback, IntPtr parameter);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    public static long[] VisibleWindows()
    {
        HashSet<uint> processes = new HashSet<uint>();
        foreach (Process p in Process.GetProcessesByName("MathType")) { processes.Add((uint)p.Id); p.Dispose(); }
        List<long> windows = new List<long>();
        EnumWindows(delegate(IntPtr window, IntPtr unused) {
            uint pid;
            GetWindowThreadProcessId(window, out pid);
            if (processes.Contains(pid) && IsWindowVisible(window)) windows.Add(window.ToInt64());
            return true;
        }, IntPtr.Zero);
        return windows.ToArray();
    }
}
