using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

public static class Desktop
{
    private const uint Root = 2;
    private const int Hide = 0, ShowNoActivate = 8, Restore = 9;
    private const int DesktopName = 2;

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect { public int Left, Top, Right, Bottom; }

    private delegate bool WindowCallback(IntPtr window, IntPtr data);

    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] private static extern bool EnumWindows(WindowCallback callback, IntPtr data);
    [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint flags);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern bool BringWindowToTop(IntPtr window);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr window, int command);
    [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint source, uint target, bool attach);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr position,
        int x, int y, int width, int height, uint flags);
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr window, out Rect rect);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr window, StringBuilder title, int capacity);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr window, StringBuilder title, int capacity);
    [DllImport("user32.dll")] private static extern IntPtr OpenInputDesktop(uint flags, bool inherit, uint access);
    [DllImport("user32.dll")] private static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool GetUserObjectInformation(IntPtr handle, int index, StringBuilder value, int size, out int needed);

    [DllImport("ole32.dll")]
    private static extern int CoCreateInstance(ref Guid clsid, IntPtr outer, uint context, ref Guid iid, out IntPtr instance);

    public static object CreatePresentationApplication(Guid clsid, bool use64BitServer)
    {
        // PowerPoint and WPS register the same class ID. Require the engine's registry architecture
        // and use IDispatch so another product's registered type library cannot bind a typed RCW.
        const uint LocalServer = 4, Activate32BitServer = 0x40000, Activate64BitServer = 0x80000;
        var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
        IntPtr instance;
        int result = CoCreateInstance(ref clsid, IntPtr.Zero,
            LocalServer | (use64BitServer ? Activate64BitServer : Activate32BitServer), ref dispatch, out instance);
        if (result < 0) Marshal.ThrowExceptionForHR(result);
        try { return Marshal.GetUniqueObjectForIUnknown(instance); }
        finally { Marshal.Release(instance); }
    }

    public static void Initialize() { SetProcessDPIAware(); }

    public static string InputDesktop()
    {
        IntPtr desktop = OpenInputDesktop(0, false, 1);
        if (desktop == IntPtr.Zero) return "";
        try
        {
            var name = new StringBuilder(256);
            int needed;
            return GetUserObjectInformation(desktop, DesktopName, name, name.Capacity * 2, out needed) ? name.ToString() : "";
        }
        finally { CloseDesktop(desktop); }
    }

    public static IntPtr[] Windows()
    {
        var windows = new List<IntPtr>();
        EnumWindows((window, _) => { if (IsWindowVisible(window)) windows.Add(window); return true; }, IntPtr.Zero);
        return windows.ToArray();
    }

    public static int ProcessId(IntPtr window)
    {
        uint processId;
        GetWindowThreadProcessId(window, out processId);
        return (int)processId;
    }

    public static string Title(IntPtr window)
    {
        var text = new StringBuilder(512);
        GetWindowText(window, text, text.Capacity);
        return text.ToString();
    }

    public static string ClassName(IntPtr window)
    {
        var text = new StringBuilder(256);
        GetClassName(window, text, text.Capacity);
        return text.ToString();
    }

    public static IntPtr RootWindow(IntPtr window) { return GetAncestor(window, Root); }
    public static bool Visible(IntPtr window) { return IsWindowVisible(window); }
    public static void HideWindow(IntPtr window) { ShowWindow(window, Hide); }
    public static void RestoreWindow(IntPtr window) { ShowWindow(window, ShowNoActivate); }

    public static bool IsTopmost(IntPtr window) { return (GetWindowLong(window, -20) & 8) != 0; }

    public static bool SetTopmost(IntPtr window, bool topmost)
    {
        // Change only the z-order. The fullscreen show can occupy a different monitor from the editor.
        const uint NoSize = 1, NoMove = 2, NoActivate = 16;
        return SetWindowPos(window, new IntPtr(topmost ? -1 : -2), 0, 0, 0, 0, NoSize | NoMove | NoActivate);
    }

    public static bool Focus(IntPtr window)
    {
        if (IsIconic(window)) ShowWindow(window, Restore);
        IntPtr foreground = GetForegroundWindow();
        if (foreground == window) return true;
        uint ignored;
        uint owner = GetWindowThreadProcessId(foreground, out ignored);
        uint current = GetCurrentThreadId();
        bool attached = owner != 0 && owner != current && AttachThreadInput(current, owner, true);
        try
        {
            BringWindowToTop(window);
            SetForegroundWindow(window);
            return GetForegroundWindow() == window;
        }
        finally { if (attached) AttachThreadInput(current, owner, false); }
    }

    public static Rectangle Bounds(IntPtr window)
    {
        Rect rect;
        if (!GetWindowRect(window, out rect)) throw new InvalidOperationException("Cannot read window bounds.");
        return Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
    }
}
