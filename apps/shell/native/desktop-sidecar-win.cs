/**
 * Windows desktop-control helper for the experimental voice control: the UIA counterpart of
 * desktop-sidecar.swift, speaking the exact same protocol (one subcommand per
 * invocation, JSON on stdout, {"error": "..."} + exit 1 on failure). All
 * coordinates are physical screen pixels, origin top-left (the process opts
 * into per-monitor DPI awareness so UIA, GetWindowRect and SendInput agree).
 *
 *   perms                                  always granted on Windows (no TCC)
 *   windows                                visible top-level windows, foreground first
 *   focus --pid N | --app NAME             bring an application forward
 *   open-app NAME                          launch (or activate) an application, by file name or by the name the Start menu shows
 *   screenshot --out PATH [--window front|screen|ID] [--max-width N]
 *   ax-tree [--pid N] [--max N] [--find TEXT]
 *                                          numbered UI Automation elements of the foreground window: what is in
 *                                          view, or with --find what contains TEXT anywhere in the window
 *   ax-text [--pid N] [--offset N] [--limit N]
 *                                          the text of the window from top to bottom, scrolled-out parts included
 *   window-at --x X --y Y                  the application whose window a click there lands in
 *   click --x X --y Y [--button left|right] [--double]
 *   move --x X --y Y                       hover
 *   drag --from-x X --from-y Y --to-x X --to-y Y
 *   type --text STRING
 *   key --combo "ctrl+shift+s"
 *   scroll --dx DX --dy DY [--x X --y Y]
 *   watch-input [--seconds N]              one JSON line per burst of the user's own mouse or keyboard input
 *                                          (injected events are left out); runs until stdin closes, or N seconds
 *   spell                                  the Windows spell checker, one tab-separated request per stdin line
 *                                          (ID langs TAG,TAG | ID check TAG,TAG WORD | ID suggest TAG,TAG WORD),
 *                                          one reply line each (ID then the tags Windows checks | 1 when every
 *                                          language calls the word wrong, else 0 | the suggestions); until stdin closes
 *
 * Build: see build-win.mjs (in-box .NET Framework csc, no SDK needed).
 * NOTE: authored on macOS and not compiled here; the Windows build in CI is
 * the first compiler run. Keep the code plain C# 5 for csc 4.x.
 */
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Threading;
using System.Windows.Automation;

static class Native
{
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr ctx);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc cb, IntPtr lParam);
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int GetWindowTextLength(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int max);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int cmd);
    [DllImport("user32.dll")] public static extern IntPtr GetShellWindow();
    [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr hWnd, int index);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT p);
    [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
    [DllImport("user32.dll")] public static extern uint SendInput(uint n, INPUT[] inputs, int size);
    [DllImport("user32.dll")] public static extern int GetSystemMetrics(int index);

    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)] public struct MOUSEINPUT { public int dx, dy; public uint mouseData, dwFlags, time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Sequential)] public struct KEYBDINPUT { public ushort wVk, wScan; public uint dwFlags, time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Explicit)] public struct INPUTUNION { [FieldOffset(0)] public MOUSEINPUT mi; [FieldOffset(0)] public KEYBDINPUT ki; }
    [StructLayout(LayoutKind.Sequential)] public struct INPUT { public uint type; public INPUTUNION u; }

    public const uint INPUT_MOUSE = 0, INPUT_KEYBOARD = 1;
    public const uint MOUSEEVENTF_ABSOLUTE = 0x8000, MOUSEEVENTF_VIRTUALDESK = 0x4000, MOUSEEVENTF_MOVE = 0x01, MOUSEEVENTF_LEFTDOWN = 0x02, MOUSEEVENTF_LEFTUP = 0x04, MOUSEEVENTF_RIGHTDOWN = 0x08, MOUSEEVENTF_RIGHTUP = 0x10;
    public const uint MOUSEEVENTF_WHEEL = 0x0800, MOUSEEVENTF_HWHEEL = 0x1000;
    public const uint KEYEVENTF_KEYUP = 0x02, KEYEVENTF_UNICODE = 0x04;
    public const int GWL_EXSTYLE = -20, WS_EX_TOOLWINDOW = 0x80;
    public delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll", SetLastError = true)] public static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
    [DllImport("user32.dll")] public static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern int GetMessage(out MSG msg, IntPtr hWnd, uint min, uint max);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr GetModuleHandle(string name);
    [StructLayout(LayoutKind.Sequential)] public struct MSG { public IntPtr hwnd; public uint message; public IntPtr wParam, lParam; public uint time; public POINT pt; }
    [StructLayout(LayoutKind.Sequential)] public struct KBDLLHOOKSTRUCT { public uint vkCode, scanCode, flags, time; public IntPtr dwExtraInfo; }
    [StructLayout(LayoutKind.Sequential)] public struct MSLLHOOKSTRUCT { public POINT pt; public uint mouseData, flags, time; public IntPtr dwExtraInfo; }
    public const int WH_KEYBOARD_LL = 13, WH_MOUSE_LL = 14;
    public const uint LLKHF_INJECTED = 0x10, LLMHF_INJECTED = 0x01;
    public const int WM_KEYDOWN = 0x100, WM_SYSKEYDOWN = 0x104, WM_MOUSEMOVE = 0x200, WM_LBUTTONDOWN = 0x201, WM_RBUTTONDOWN = 0x204, WM_MBUTTONDOWN = 0x207, WM_MOUSEWHEEL = 0x20A, WM_MOUSEHWHEEL = 0x20E;
    public const int SM_XVIRTUALSCREEN = 76, SM_YVIRTUALSCREEN = 77, SM_CXVIRTUALSCREEN = 78, SM_CYVIRTUALSCREEN = 79;
}

class Fail : Exception { public Fail(string m) : base(m) { } }

[ComImport, Guid("B7C82D61-FBE8-4B47-9B27-6C0D2E0DE0A3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISpellingError { }

[ComImport, Guid("803E3BD4-2828-4410-8290-418D1D73C762"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IEnumSpellingError
{
    [PreserveSig] int Next([MarshalAs(UnmanagedType.Interface)] out ISpellingError value);
}

// only the leading vtable slots are declared: the rest are not called
[ComImport, Guid("B6FD0B71-E2BC-4653-8D05-F197E412770B"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISpellChecker
{
    string LanguageTag { [return: MarshalAs(UnmanagedType.LPWStr)] get; }
    IEnumSpellingError Check([MarshalAs(UnmanagedType.LPWStr)] string text);
    IEnumString Suggest([MarshalAs(UnmanagedType.LPWStr)] string word);
}

[ComImport, Guid("8E018A9D-2415-4677-BF08-794EA61F94BB"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISpellCheckerFactory
{
    IEnumString SupportedLanguages { get; }
    [return: MarshalAs(UnmanagedType.Bool)] bool IsSupported([MarshalAs(UnmanagedType.LPWStr)] string languageTag);
    ISpellChecker CreateSpellChecker([MarshalAs(UnmanagedType.LPWStr)] string languageTag);
}

static class Json
{
    public static string Str(string s)
    {
        var sb = new StringBuilder("\"");
        foreach (var c in s)
        {
            switch (c)
            {
                case '"': sb.Append("\\\""); break;
                case '\\': sb.Append("\\\\"); break;
                case '\n': sb.Append("\\n"); break;
                case '\r': sb.Append("\\r"); break;
                case '\t': sb.Append("\\t"); break;
                default:
                    if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4"));
                    else sb.Append(c);
                    break;
            }
        }
        return sb.Append('"').ToString();
    }

    public static string Val(object v)
    {
        if (v == null) return "null";
        if (v is string) return Str((string)v);
        if (v is bool) return (bool)v ? "true" : "false";
        if (v is int || v is long) return Convert.ToString(v, CultureInfo.InvariantCulture);
        if (v is double) return ((double)v).ToString("R", CultureInfo.InvariantCulture);
        if (v is Dictionary<string, object>) return Obj((Dictionary<string, object>)v);
        if (v is List<object>)
        {
            var parts = new List<string>();
            foreach (var item in (List<object>)v) parts.Add(Val(item));
            return "[" + string.Join(",", parts) + "]";
        }
        return Str(v.ToString());
    }

    public static string Obj(Dictionary<string, object> d)
    {
        var keys = new List<string>(d.Keys);
        keys.Sort(StringComparer.Ordinal);
        var parts = new List<string>();
        foreach (var k in keys) parts.Add(Str(k) + ":" + Val(d[k]));
        return "{" + string.Join(",", parts) + "}";
    }
}

class Args
{
    public string Command = "";
    public List<string> Positionals = new List<string>();
    public Dictionary<string, string> Flags = new Dictionary<string, string>();

    public Args(string[] argv)
    {
        if (argv.Length > 0) Command = argv[0];
        for (int i = 1; i < argv.Length; )
        {
            var a = argv[i];
            if (a.StartsWith("--"))
            {
                var key = a.Substring(2);
                if (i + 1 < argv.Length && (key == "text" || !argv[i + 1].StartsWith("--"))) { Flags[key] = argv[i + 1]; i += 2; }
                else { Flags[key] = "true"; i += 1; }
            }
            else { Positionals.Add(a); i += 1; }
        }
    }

    public string Str(string key) { string v; return Flags.TryGetValue(key, out v) ? v : null; }
    public int? Int(string key) { var v = Str(key); int n; return v != null && int.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, out n) ? (int?)n : null; }
    public double? Dbl(string key) { var v = Str(key); double n; return v != null && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out n) ? (double?)n : null; }
    public bool Bool(string key) { return Str(key) == "true"; }
}

class WindowInfo { public IntPtr Handle; public int Pid; public string App; public string Title; public Native.RECT Rect; }

static class Program
{
    static Dictionary<string, object> RectDict(int x, int y, int w, int h)
    {
        return new Dictionary<string, object> { { "x", x }, { "y", y }, { "w", w }, { "h", h } };
    }
    static Dictionary<string, object> RectDict(Native.RECT r) { return RectDict(r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top); }

    static string ProcessName(int pid)
    {
        try { return Process.GetProcessById(pid).ProcessName; } catch { return ""; }
    }

    /// A store application's window belongs to a frame host that all of them share: the process inside it is the application.
    static int HostedPid(IntPtr frame, int framePid)
    {
        int hosted = 0;
        Native.EnumChildWindows(frame, (c, l) =>
        {
            uint p;
            Native.GetWindowThreadProcessId(c, out p);
            if (p == 0 || (int)p == framePid) return true;
            hosted = (int)p;
            return false;
        }, IntPtr.Zero);
        return hosted;
    }

    /// The process a window is the window of, the same wherever a window is named: listed, read, pointed at or in front.
    static void OwnerOf(IntPtr h, out int pid, out string app)
    {
        uint p;
        Native.GetWindowThreadProcessId(h, out p);
        pid = (int)p;
        app = ProcessName(pid);
        if (!string.Equals(app, "ApplicationFrameHost", StringComparison.OrdinalIgnoreCase)) return;
        int hosted = HostedPid(h, pid);
        var inside = hosted != 0 ? ProcessName(hosted) : "";
        if (inside.Length > 0) { pid = hosted; app = inside; }
    }

    static List<WindowInfo> Windows()
    {
        var list = new List<WindowInfo>();
        var shell = Native.GetShellWindow();
        Native.EnumWindows((h, l) =>
        {
            if (h == shell || !Native.IsWindowVisible(h) || Native.IsIconic(h)) return true;
            if ((Native.GetWindowLong(h, Native.GWL_EXSTYLE) & Native.WS_EX_TOOLWINDOW) != 0) return true;
            int len = Native.GetWindowTextLength(h);
            var sb = new StringBuilder(len + 1);
            Native.GetWindowText(h, sb, sb.Capacity);
            Native.RECT r;
            if (!Native.GetWindowRect(h, out r) || r.Right - r.Left < 40 || r.Bottom - r.Top < 40) return true;
            int owner; string app;
            OwnerOf(h, out owner, out app);
            list.Add(new WindowInfo { Handle = h, Pid = owner, App = app, Title = sb.ToString(), Rect = r });
            return true;
        }, IntPtr.Zero);
        // EnumWindows is z-order top-down already; put the foreground window first regardless
        var fg = Native.GetForegroundWindow();
        list.Sort((a, b) => (a.Handle == fg ? 0 : 1) - (b.Handle == fg ? 0 : 1));
        return list;
    }

    static Dictionary<string, object> WindowsCommand()
    {
        var fg = Native.GetForegroundWindow();
        int fgPid; string fgApp;
        OwnerOf(fg, out fgPid, out fgApp);
        var rows = new List<object>();
        foreach (var w in Windows())
        {
            rows.Add(new Dictionary<string, object> {
                { "id", (long)w.Handle }, { "pid", w.Pid }, { "app", w.App }, { "title", w.Title },
                { "bounds", RectDict(w.Rect) }, { "front", w.Handle == fg } });
        }
        return new Dictionary<string, object> { { "windows", rows }, { "frontApp", fgApp }, { "frontPid", fgPid } };
    }

    static WindowInfo FindWindow(Args a)
    {
        var pid = a.Int("pid");
        var name = a.Str("app") ?? (a.Positionals.Count > 0 ? a.Positionals[0] : null);
        foreach (var w in Windows())
        {
            if (pid.HasValue && w.Pid == pid.Value) return w;
            if (name != null && (string.Equals(w.App, name, StringComparison.OrdinalIgnoreCase) || w.Title.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0 || w.App.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0)) return w;
        }
        return null;
    }

    static Dictionary<string, object> FocusCommand(Args a)
    {
        var w = FindWindow(a);
        if (w == null) throw new Fail("no running application matches; use `windows` to list them or `open-app` to launch one");
        // restoring a window that is not minimized would unmaximize it and move every control
        if (Native.IsIconic(w.Handle)) Native.ShowWindow(w.Handle, 9 /* SW_RESTORE */);
        Native.SetForegroundWindow(w.Handle);
        Thread.Sleep(300);
        return new Dictionary<string, object> { { "ok", true }, { "app", w.App }, { "pid", w.Pid } };
    }

    // logoff, shutdown, a script: the shell would run these by their bare name as readily as it opens Notepad
    static bool IsConsoleTool(string name)
    {
        // where the shell itself looks a bare name up
        var dirs = new List<string> { Environment.CurrentDirectory, Environment.SystemDirectory };
        dirs.AddRange((Environment.GetEnvironmentVariable("PATH") ?? "").Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries));
        foreach (var dir in dirs)
        {
            foreach (var ext in new[] { "", ".com", ".exe", ".bat", ".cmd" })
            {
                string path;
                try { path = Path.Combine(dir.Trim(), name + ext); }
                catch (ArgumentException) { continue; }
                if (!File.Exists(path)) continue;
                var kind = Path.GetExtension(path).ToLowerInvariant();
                // a console or a control panel opens a window of its own; any other file is a script or a document
                if (kind == ".msc" || kind == ".cpl") return false;
                if (kind != ".exe" && kind != ".com") return true;
                try
                {
                    using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var reader = new BinaryReader(file))
                    {
                        file.Seek(0x3c, SeekOrigin.Begin);
                        file.Seek(reader.ReadInt32() + 0x5c, SeekOrigin.Begin);
                        return reader.ReadUInt16() == 3 /* IMAGE_SUBSYSTEM_WINDOWS_CUI */;
                    }
                }
                // a store application's alias on the PATH cannot be read as a file, and is no command-line tool
                catch (Exception) { return false; }
            }
        }
        return false;
    }

    static Dictionary<string, object> OpenAppCommand(Args a)
    {
        var name = a.Str("app") ?? (a.Positionals.Count > 0 ? a.Positionals[0] : null);
        if (string.IsNullOrEmpty(name)) throw new Fail("application name required");
        Process proc = null;
        var existing = new List<IntPtr>();
        foreach (var w in Windows()) existing.Add(w.Handle);
        string shown = null;
        try
        {
            // not run by its bare name; an application the Start menu lists under that name still opens below
            if (IsConsoleTool(name)) throw new Fail("a command-line tool is not an application");
            proc = Process.Start(new ProcessStartInfo(name) { UseShellExecute = true });
        }
        catch (Exception e)
        {
            // not a file name the shell knows: the name the Start menu shows, in the display language
            string why;
            var id = StartMenuApp(name, out shown, out why);
            if (id == null) throw new Fail("start failed: " + e.Message + "; " + why);
            try { Process.Start(new ProcessStartInfo("explorer.exe", "\"shell:AppsFolder\\" + id + "\"") { UseShellExecute = true }); }
            catch (Exception inner) { throw new Fail("start failed: " + inner.Message); }
        }
        WindowInfo found = null;
        for (int i = 0; i < 20 && found == null; i++)
        {
            Thread.Sleep(250);
            var all = Windows();
            foreach (var w in all)
            {
                if ((proc != null && w.Pid == proc.Id) || string.Equals(w.App, Path.GetFileNameWithoutExtension(name), StringComparison.OrdinalIgnoreCase)) { found = w; break; }
            }
            // started through the shell, its process is not ours to know: a window that was not there before, under the name it was started by
            if (found != null || shown == null) continue;
            foreach (var w in all)
            {
                // an app that keeps one window brings the one it has forward: taken once no new one has come
                bool old = existing.Contains(w.Handle);
                if (old && i < 8) continue;
                bool byProcess = w.App.Length > 0 && shown.IndexOf(w.App, StringComparison.OrdinalIgnoreCase) >= 0;
                // a window that was already there is the app's own only when the name is its title or closes it, as in "Untitled - Notepad"
                bool byTitle = old
                    ? w.Title.EndsWith(shown, StringComparison.OrdinalIgnoreCase)
                    : w.Title.IndexOf(shown, StringComparison.OrdinalIgnoreCase) >= 0;
                if (byProcess || byTitle) { found = w; break; }
            }
        }
        if (found != null) Native.SetForegroundWindow(found.Handle);
        return new Dictionary<string, object> { { "ok", true }, { "app", found != null ? found.App : name }, { "pid", found != null ? found.Pid : (proc != null ? proc.Id : 0) } };
    }

    /// The Start menu entry with this display name, as what `shell:AppsFolder\` opens; null when none or several match.
    static string StartMenuApp(string name, out string shown, out string why)
    {
        shown = null;
        int seen = 0;
        string failure = null;
        var names = new List<string>();
        string exact = null, partial = null, exactName = null, partialName = null;
        int partials = 0;
        var worker = new Thread(() =>
        {
            try
            {
                var type = Type.GetTypeFromProgID("Shell.Application");
                if (type == null) return;
                object shell = Activator.CreateInstance(type);
                object folder = type.InvokeMember("NameSpace", BindingFlags.InvokeMethod, null, shell, new object[] { "shell:AppsFolder" });
                if (folder == null) return;
                object items = folder.GetType().InvokeMember("Items", BindingFlags.InvokeMethod, null, folder, null);
                int count = Convert.ToInt32(items.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, items, null));
                for (int i = 0; i < count; i++)
                {
                    object item = items.GetType().InvokeMember("Item", BindingFlags.InvokeMethod, null, items, new object[] { i });
                    if (item == null) continue;
                    var display = item.GetType().InvokeMember("Name", BindingFlags.GetProperty, null, item, null) as string ?? "";
                    var path = item.GetType().InvokeMember("Path", BindingFlags.GetProperty, null, item, null) as string ?? "";
                    if (path.Length == 0) continue;
                    seen++;
                    // a store application is also known by its package name, which no display language changes
                    bool byPackage = path.StartsWith(name + "_", StringComparison.OrdinalIgnoreCase);
                    if (byPackage || string.Equals(display, name, StringComparison.OrdinalIgnoreCase)) { exact = path; exactName = display; return; }
                    if (display.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0) { partial = path; partialName = display; partials++; if (names.Count < 6) names.Add(display); }
                }
            }
            catch (Exception e) { failure = e.Message; }
        });
        // the shell's automation objects want a single-threaded apartment
        worker.SetApartmentState(ApartmentState.STA);
        // a scan that hangs must not keep the helper alive past its answer
        worker.IsBackground = true;
        worker.Start();
        bool done = worker.Join(8000);
        why = !done ? "the Start menu did not answer"
            : exact == null && partials > 1 ? "the Start menu has several by that name: " + string.Join(", ", names.ToArray())
            : failure != null ? "the Start menu could not be read: " + failure
            : "the Start menu has no entry by that name among its " + seen;
        if (!done) return null;
        // a scan that broke off may have missed the exact entry or a second one by the name
        if (exact == null && failure != null) return null;
        shown = exact != null ? exactName : (partials == 1 ? partialName : null);
        return exact ?? (partials == 1 ? partial : null);
    }

    static Bitmap Downscale(Bitmap src, int maxWidth)
    {
        if (maxWidth <= 0 || src.Width <= maxWidth) return src;
        int w = maxWidth, h = Math.Max(1, (int)Math.Round(src.Height * (double)maxWidth / src.Width));
        var dst = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(dst))
        {
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.DrawImage(src, 0, 0, w, h);
        }
        src.Dispose();
        return dst;
    }

    static Dictionary<string, object> ScreenshotCommand(Args a)
    {
        var out_ = a.Str("out");
        if (string.IsNullOrEmpty(out_)) throw new Fail("--out PATH required");
        var which = a.Str("window") ?? "front";
        int maxWidth = a.Int("max-width") ?? 1280;
        int x, y, w, h;
        WindowInfo win = null;
        if (which == "screen")
        {
            x = Native.GetSystemMetrics(Native.SM_XVIRTUALSCREEN); y = Native.GetSystemMetrics(Native.SM_YVIRTUALSCREEN);
            w = Native.GetSystemMetrics(Native.SM_CXVIRTUALSCREEN); h = Native.GetSystemMetrics(Native.SM_CYVIRTUALSCREEN);
        }
        else
        {
            long id;
            var all = Windows();
            if (which == "front") win = all.Count > 0 ? all[0] : null;
            else if (long.TryParse(which, out id)) win = all.Find(v => (long)v.Handle == id);
            if (win == null) throw new Fail("no window matches " + which + "; run `windows` first");
            x = win.Rect.Left; y = win.Rect.Top; w = win.Rect.Right - win.Rect.Left; h = win.Rect.Bottom - win.Rect.Top;
        }
        if (w < 2 || h < 2) throw new Fail("capture area is empty");
        var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp)) g.CopyFromScreen(x, y, 0, 0, new Size(w, h), CopyPixelOperation.SourceCopy);
        var final = Downscale(bmp, maxWidth);
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(out_)));
        final.Save(out_, ImageFormat.Png);
        var result = new Dictionary<string, object> {
            { "path", out_ }, { "pixelWidth", final.Width }, { "pixelHeight", final.Height },
            { "pointsPerPixel", w / (double)final.Width }, { "bounds", RectDict(x, y, w, h) } };
        if (win != null) result["window"] = new Dictionary<string, object> { { "id", (long)win.Handle }, { "pid", win.Pid }, { "app", win.App }, { "title", win.Title } };
        return result;
    }

    static readonly HashSet<string> Interactive = new HashSet<string> {
        "button", "checkbox", "combobox", "edit", "hyperlink", "listitem", "menuitem",
        "radiobutton", "slider", "spinner", "tabitem", "treeitem", "dataitem", "splitbutton", "thumb", "headeritem" };
    static readonly HashSet<string> Readable = new HashSet<string> { "text", "image", "header" };

    static IntPtr TargetWindow(Args a)
    {
        IntPtr hwnd;
        var pid = a.Int("pid");
        if (pid.HasValue)
        {
            var w = Windows().Find(v => v.Pid == pid.Value);
            if (w == null) throw new Fail("no visible window for pid " + pid.Value);
            hwnd = w.Handle;
        }
        else hwnd = Native.GetForegroundWindow();
        if (hwnd == IntPtr.Zero) throw new Fail("no foreground window");
        return hwnd;
    }

    const int WalkMs = 4000;

    static Dictionary<string, object> AxTreeCommand(Args a)
    {
        int maxCount = a.Int("max") ?? 300;
        var find = a.Str("find");
        var needle = string.IsNullOrEmpty(find) ? null : find;
        var hwnd = TargetWindow(a);
        var root = AutomationElement.FromHandle(hwnd);
        if (root == null) throw new Fail("window exposes no UI Automation tree; fall back to screenshot coordinates");
        int rootPid; string rootApp;
        OwnerOf(hwnd, out rootPid, out rootApp);
        Native.RECT wr; Native.GetWindowRect(hwnd, out wr);

        var elements = new List<object>();
        var walker = TreeWalker.ControlViewWalker;
        var queue = new Queue<KeyValuePair<AutomationElement, int>>();
        queue.Enqueue(new KeyValuePair<AutomationElement, int>(root, 0));
        int visited = 0;
        bool cutShort = false;
        var watch = Stopwatch.StartNew();
        while (queue.Count > 0)
        {
            if (elements.Count >= maxCount || visited >= 6000 || watch.ElapsedMilliseconds > WalkMs) { cutShort = true; break; }
            var pair = queue.Dequeue();
            var el = pair.Key; int depth = pair.Value;
            visited++;
            string role, name, value = "", help, automationId;
            System.Windows.Rect rect;
            bool enabled, offscreen, focused, password;
            try
            {
                // the programmatic name ("ControlType.Button") is the same in every display language
                role = (el.Current.ControlType.ProgrammaticName ?? "").Replace("ControlType.", "");
                name = el.Current.Name ?? "";
                help = el.Current.HelpText ?? "";
                automationId = el.Current.AutomationId ?? "";
                rect = el.Current.BoundingRectangle;
                enabled = el.Current.IsEnabled;
                offscreen = el.Current.IsOffscreen;
                focused = el.Current.HasKeyboardFocus;
                password = el.Current.IsPassword;
                object vp;
                if (!password && el.TryGetCurrentPattern(ValuePattern.Pattern, out vp)) value = ((ValuePattern)vp).Current.Value ?? "";
            }
            catch { continue; }
            var roleKey = role.ToLowerInvariant();
            bool interactive = Interactive.Contains(roleKey);
            bool readable = Readable.Contains(roleKey);
            var label = name.Length > 0 ? name : (help.Length > 0 ? help : value);
            // a plain read lists what is in view; a search goes through the whole window
            bool wanted = needle == null
                ? !offscreen
                : (name + "\n" + help + "\n" + value).IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
            if (el != root && wanted && !rect.IsEmpty && rect.Width >= 1 && rect.Height >= 1 && (interactive || (readable && label.Length > 0)))
            {
                var row = new Dictionary<string, object> {
                    { "id", elements.Count + 1 }, { "role", "AX" + PascalRole(role) },
                    { "bounds", RectDict((int)Math.Round(rect.X), (int)Math.Round(rect.Y), (int)Math.Round(rect.Width), (int)Math.Round(rect.Height)) },
                    { "interactive", interactive } };
                if (name.Length > 0) row["title"] = name;
                if (help.Length > 0) row["description"] = help;
                // set by the application's author: the same in every display language
                if (automationId.Length > 0) row["automationId"] = automationId;
                if (value.Length > 0) row["value"] = value.Length > 200 ? value.Substring(0, 200) : value;
                if (!enabled) row["disabled"] = true;
                if (offscreen) row["offscreen"] = true;
                if (focused) row["focused"] = true;
                if (password) row["secure"] = true;
                elements.Add(row);
            }
            // what is scrolled out of view holds nothing in view: a long page is not walked to its end for a plain read
            // a search that stops above something is not a search of the whole window
            if (needle != null && depth >= 60) { try { if (walker.GetFirstChild(el) != null) cutShort = true; } catch { } }
            if (depth < (needle != null ? 60 : 14) && (needle != null || !offscreen || el == root))
            {
                try
                {
                    for (var child = walker.GetFirstChild(el); child != null; child = walker.GetNextSibling(child))
                        queue.Enqueue(new KeyValuePair<AutomationElement, int>(child, depth + 1));
                }
                catch { }
            }
        }
        string title = "";
        try { title = root.Current.Name ?? ""; } catch { }
        var result = new Dictionary<string, object> {
            { "app", rootApp }, { "pid", rootPid },
            { "window", new Dictionary<string, object> { { "title", title }, { "bounds", RectDict(wr) } } },
            { "elements", elements }, { "truncated", cutShort } };
        if (needle != null) result["find"] = needle;
        return result;
    }

    const int TextMax = 400000;
    static readonly HashSet<string> TextRoles = new HashSet<string> {
        "text", "edit", "hyperlink", "listitem", "dataitem", "treeitem", "headeritem", "button", "checkbox", "radiobutton", "tabitem", "menuitem" };

    static List<AutomationElement> Children(AutomationElement el)
    {
        var list = new List<AutomationElement>();
        try
        {
            var walker = TreeWalker.ControlViewWalker;
            for (var child = walker.GetFirstChild(el); child != null; child = walker.GetNextSibling(child)) list.Add(child);
        }
        catch { }
        return list;
    }

    /// The text of a window from top to bottom. A document (a web page, an editor) hands its text over whole;
    /// any other window is read control by control, in the order the tree has them.
    static Dictionary<string, object> AxTextCommand(Args a)
    {
        var hwnd = TargetWindow(a);
        var root = AutomationElement.FromHandle(hwnd);
        if (root == null) throw new Fail("window exposes no UI Automation tree");
        int rootPid; string rootApp;
        OwnerOf(hwnd, out rootPid, out rootApp);
        var watch = Stopwatch.StartNew();
        bool cut = false;

        // the largest document in the window that gives its text as text
        AutomationElement doc = null;
        double docArea = 0;
        var queue = new Queue<KeyValuePair<AutomationElement, int>>();
        queue.Enqueue(new KeyValuePair<AutomationElement, int>(root, 0));
        int visited = 0;
        while (queue.Count > 0 && visited < 1500 && watch.ElapsedMilliseconds < 1500)
        {
            var pair = queue.Dequeue();
            visited++;
            bool isDoc = false;
            try
            {
                if (pair.Key.Current.ControlType == ControlType.Document)
                {
                    isDoc = true;
                    object tp;
                    var r = pair.Key.Current.BoundingRectangle;
                    double area = r.IsEmpty ? 0 : r.Width * r.Height;
                    if (area > docArea && pair.Key.TryGetCurrentPattern(TextPattern.Pattern, out tp)) { doc = pair.Key; docArea = area; }
                }
            }
            catch { continue; }
            // a document's own content is not searched for more documents
            if (!isDoc && pair.Value < 10) foreach (var child in Children(pair.Key)) queue.Enqueue(new KeyValuePair<AutomationElement, int>(child, pair.Value + 1));
        }

        // stopped with parts of the window unvisited: a larger document may be among them
        bool searchedAll = queue.Count == 0;
        string whole = "";
        if (doc != null)
        {
            try
            {
                object tp;
                if (doc.TryGetCurrentPattern(TextPattern.Pattern, out tp))
                {
                    whole = ((TextPattern)tp).DocumentRange.GetText(TextMax) ?? "";
                    cut = whole.Length >= TextMax || !searchedAll;
                }
            }
            catch { whole = ""; }
        }
        if (whole.Trim().Length == 0)
        {
            var sb = new StringBuilder();
            string lastLine = "";
            var stack = new Stack<KeyValuePair<AutomationElement, int>>();
            stack.Push(new KeyValuePair<AutomationElement, int>(root, 0));
            visited = 0;
            while (stack.Count > 0)
            {
                if (sb.Length >= TextMax || visited >= 20000 || watch.ElapsedMilliseconds > WalkMs + 1500) { cut = true; break; }
                var pair = stack.Pop();
                visited++;
                string role = "", name = "", value = "";
                try
                {
                    role = (pair.Key.Current.ControlType.ProgrammaticName ?? "").Replace("ControlType.", "").ToLowerInvariant();
                    name = pair.Key.Current.Name ?? "";
                    object vp;
                    if (role == "edit" && !pair.Key.Current.IsPassword && pair.Key.TryGetCurrentPattern(ValuePattern.Pattern, out vp)) value = ((ValuePattern)vp).Current.Value ?? "";
                }
                catch { continue; }
                if (pair.Key != root && TextRoles.Contains(role))
                {
                    var line = (value.Length > 0 ? value : name).Trim();
                    // a link and the text inside it carry the same words
                    if (line.Length > 0 && line != lastLine) { sb.Append(line).Append('\n'); lastLine = line; }
                }
                if (pair.Value >= 40 && Children(pair.Key).Count > 0) cut = true;
                if (pair.Value < 40)
                {
                    var children = Children(pair.Key);
                    for (int i = children.Count - 1; i >= 0; i--) stack.Push(new KeyValuePair<AutomationElement, int>(children[i], pair.Value + 1));
                }
            }
            whole = sb.ToString();
        }

        int offset = Math.Max(0, a.Int("offset") ?? 0), limit = Math.Max(1, a.Int("limit") ?? 6000);
        int from = Math.Min(offset, whole.Length), to = Math.Min(whole.Length, offset + limit);
        // a pair split by a page end stays with the earlier page
        if (to < whole.Length && to > from && char.IsLowSurrogate(whole[to])) to += 1;
        if (from > 0 && from < whole.Length && char.IsLowSurrogate(whole[from])) from += 1;
        string title = "";
        try { title = root.Current.Name ?? ""; } catch { }
        return new Dictionary<string, object> {
            { "app", rootApp }, { "pid", rootPid },
            { "window", new Dictionary<string, object> { { "title", title } } },
            { "text", whole.Substring(from, Math.Max(0, to - from)) }, { "offset", offset }, { "total", whole.Length }, { "cut", cut } };
    }

    static string PascalRole(string role)
    {
        var sb = new StringBuilder();
        foreach (var part in role.Split(' ', '-')) if (part.Length > 0) sb.Append(char.ToUpperInvariant(part[0])).Append(part.Substring(1));
        return sb.Length > 0 ? sb.ToString() : "Element";
    }

    static void Mouse(uint flags, int data = 0)
    {
        var inp = new Native.INPUT { type = Native.INPUT_MOUSE };
        inp.u.mi.dwFlags = flags; inp.u.mi.mouseData = (uint)data;
        Native.SendInput(1, new[] { inp }, Marshal.SizeOf(typeof(Native.INPUT)));
    }

    // the window a click at this point lands in: hit testing as the system does it, click-through windows skipped
    static Dictionary<string, object> WindowAtCommand(Args a)
    {
        var x = a.Dbl("x"); var y = a.Dbl("y");
        if (!x.HasValue || !y.HasValue) throw new Fail("--x and --y required (screen pixels)");
        var p = new Native.POINT(); p.X = (int)Math.Round(x.Value); p.Y = (int)Math.Round(y.Value);
        var h = Native.WindowFromPoint(p);
        if (h == IntPtr.Zero || h == Native.GetShellWindow()) return new Dictionary<string, object> { { "window", false } };
        var root = Native.GetAncestor(h, 2 /* GA_ROOT */);
        int pid; string app;
        var top = root == IntPtr.Zero ? h : root;
        OwnerOf(top, out pid, out app);
        return new Dictionary<string, object> { { "window", true }, { "pid", pid }, { "app", app }, { "handle", top.ToInt64().ToString(CultureInfo.InvariantCulture) } };
    }

    static Dictionary<string, object> ClickCommand(Args a)
    {
        var x = a.Dbl("x"); var y = a.Dbl("y");
        if (!x.HasValue || !y.HasValue) throw new Fail("--x and --y required (screen pixels)");
        bool right = a.Str("button") == "right";
        Native.SetCursorPos((int)Math.Round(x.Value), (int)Math.Round(y.Value));
        Thread.Sleep(40);
        int clicks = a.Bool("double") ? 2 : 1;
        for (int n = 0; n < clicks; n++)
        {
            Mouse(right ? Native.MOUSEEVENTF_RIGHTDOWN : Native.MOUSEEVENTF_LEFTDOWN); Thread.Sleep(30);
            Mouse(right ? Native.MOUSEEVENTF_RIGHTUP : Native.MOUSEEVENTF_LEFTUP);
            if (n + 1 < clicks) Thread.Sleep(60);
        }
        Thread.Sleep(120);
        return new Dictionary<string, object> { { "ok", true }, { "x", (int)Math.Round(x.Value) }, { "y", (int)Math.Round(y.Value) }, { "button", right ? "right" : "left" }, { "clicks", clicks } };
    }

    // SetCursorPos alone tells no window the pointer moved: the move is sent as input, to the exact
    // point of the whole desktop, which pointer speed and acceleration leave alone
    static void MoveTo(double x, double y)
    {
        int left = Native.GetSystemMetrics(76), top = Native.GetSystemMetrics(77);
        int width = Native.GetSystemMetrics(78), height = Native.GetSystemMetrics(79);
        int px = (int)Math.Round(x), py = (int)Math.Round(y);
        if (width > 1 && height > 1)
        {
            var inp = new Native.INPUT { type = Native.INPUT_MOUSE };
            inp.u.mi.dx = (int)Math.Round((px - left) * 65535.0 / (width - 1));
            inp.u.mi.dy = (int)Math.Round((py - top) * 65535.0 / (height - 1));
            inp.u.mi.dwFlags = Native.MOUSEEVENTF_MOVE | Native.MOUSEEVENTF_ABSOLUTE | Native.MOUSEEVENTF_VIRTUALDESK;
            Native.SendInput(1, new[] { inp }, Marshal.SizeOf(typeof(Native.INPUT)));
            Thread.Sleep(5);
        }
        // the rounding of that scale can leave it a pixel off
        Native.SetCursorPos(px, py);
    }

    static Dictionary<string, object> MoveCommand(Args a)
    {
        var x = a.Dbl("x"); var y = a.Dbl("y");
        if (!x.HasValue || !y.HasValue) throw new Fail("--x and --y required (screen pixels)");
        MoveTo(x.Value, y.Value);
        Thread.Sleep(200);
        return new Dictionary<string, object> { { "ok", true }, { "x", (int)Math.Round(x.Value) }, { "y", (int)Math.Round(y.Value) } };
    }

    // press, glide in steps (a window starts a drag only on moves it sees while the button is down), release
    static Dictionary<string, object> DragCommand(Args a)
    {
        var fx = a.Dbl("from-x"); var fy = a.Dbl("from-y"); var tx = a.Dbl("to-x"); var ty = a.Dbl("to-y");
        if (!fx.HasValue || !fy.HasValue || !tx.HasValue || !ty.HasValue) throw new Fail("--from-x --from-y --to-x --to-y required (screen pixels)");
        const int steps = 20;
        MoveTo(fx.Value, fy.Value);
        Thread.Sleep(60);
        Mouse(Native.MOUSEEVENTF_LEFTDOWN);
        Thread.Sleep(120);
        for (int n = 1; n <= steps; n++)
        {
            MoveTo(fx.Value + (tx.Value - fx.Value) * n / steps, fy.Value + (ty.Value - fy.Value) * n / steps);
            Thread.Sleep(15);
        }
        Thread.Sleep(120);
        Mouse(Native.MOUSEEVENTF_LEFTUP);
        Thread.Sleep(120);
        return new Dictionary<string, object> { { "ok", true } };
    }

    static void Key(ushort vk, ushort scan, uint flags)
    {
        var inp = new Native.INPUT { type = Native.INPUT_KEYBOARD };
        inp.u.ki.wVk = vk; inp.u.ki.wScan = scan; inp.u.ki.dwFlags = flags;
        Native.SendInput(1, new[] { inp }, Marshal.SizeOf(typeof(Native.INPUT)));
    }

    static Dictionary<string, object> TypeCommand(Args a)
    {
        var text = a.Str("text");
        if (text == null) throw new Fail("--text required");
        foreach (var c in text)
        {
            Key(0, c, Native.KEYEVENTF_UNICODE);
            Key(0, c, Native.KEYEVENTF_UNICODE | Native.KEYEVENTF_KEYUP);
            Thread.Sleep(4);
        }
        return new Dictionary<string, object> { { "ok", true }, { "characters", text.Length } };
    }

    static readonly Dictionary<string, ushort> VKeys = new Dictionary<string, ushort> {
        { "return", 0x0D }, { "enter", 0x0D }, { "tab", 0x09 }, { "space", 0x20 }, { "backspace", 0x08 }, { "delete", 0x08 },
        { "forwarddelete", 0x2E }, { "escape", 0x1B }, { "esc", 0x1B }, { "home", 0x24 }, { "end", 0x23 },
        { "pageup", 0x21 }, { "pagedown", 0x22 }, { "left", 0x25 }, { "up", 0x26 }, { "right", 0x27 }, { "down", 0x28 },
        { "f1", 0x70 }, { "f2", 0x71 }, { "f3", 0x72 }, { "f4", 0x73 }, { "f5", 0x74 }, { "f6", 0x75 }, { "f7", 0x76 },
        { "f8", 0x77 }, { "f9", 0x78 }, { "f10", 0x79 }, { "f11", 0x7A }, { "f12", 0x7B },
        { "-", 0xBD }, { "=", 0xBB }, { "[", 0xDB }, { "]", 0xDD }, { "\\", 0xDC }, { ";", 0xBA }, { "'", 0xDE },
        { ",", 0xBC }, { ".", 0xBE }, { "/", 0xBF }, { "`", 0xC0 } };

    static Dictionary<string, object> KeyCommand(Args a)
    {
        var combo = a.Str("combo") ?? (a.Positionals.Count > 0 ? a.Positionals[0] : null);
        if (string.IsNullOrEmpty(combo)) throw new Fail("--combo required, e.g. ctrl+shift+s");
        var mods = new List<ushort>();
        ushort? key = null;
        foreach (var raw in combo.ToLowerInvariant().Split('+'))
        {
            var part = raw.Trim();
            switch (part)
            {
                case "ctrl": case "control": mods.Add(0x11); break;
                case "shift": mods.Add(0x10); break;
                case "alt": case "option": case "opt": mods.Add(0x12); break;
                case "cmd": case "command": case "meta": case "win": mods.Add(0x5B); break;
                default:
                    ushort vk;
                    if (VKeys.TryGetValue(part, out vk)) key = vk;
                    else if (part.Length == 1 && ((part[0] >= 'a' && part[0] <= 'z') || (part[0] >= '0' && part[0] <= '9'))) key = (ushort)char.ToUpperInvariant(part[0]);
                    else throw new Fail("unknown key \"" + part + "\"");
                    break;
            }
        }
        if (!key.HasValue) throw new Fail("combo needs a non-modifier key");
        foreach (var m in mods) Key(m, 0, 0);
        Key(key.Value, 0, 0); Thread.Sleep(30); Key(key.Value, 0, Native.KEYEVENTF_KEYUP);
        for (int i = mods.Count - 1; i >= 0; i--) Key(mods[i], 0, Native.KEYEVENTF_KEYUP);
        Thread.Sleep(80);
        return new Dictionary<string, object> { { "ok", true }, { "combo", combo } };
    }

    static Dictionary<string, object> ScrollCommand(Args a)
    {
        int dx = (int)(a.Dbl("dx") ?? 0), dy = (int)(a.Dbl("dy") ?? 0);
        var x = a.Dbl("x"); var y = a.Dbl("y");
        if (x.HasValue && y.HasValue) { Native.SetCursorPos((int)Math.Round(x.Value), (int)Math.Round(y.Value)); Thread.Sleep(40); }
        // WHEEL_DELTA (120) ≈ 3 lines ≈ 100 px of content; positive dy scrolls content down
        if (dy != 0) Mouse(Native.MOUSEEVENTF_WHEEL, -(int)Math.Round(dy * 120.0 / 100.0));
        if (dx != 0) Mouse(Native.MOUSEEVENTF_HWHEEL, (int)Math.Round(dx * 120.0 / 100.0));
        Thread.Sleep(150);
        return new Dictionary<string, object> { { "ok", true }, { "dx", dx }, { "dy", dy } };
    }

    // kept in fields: a hook whose delegate is collected crashes the process
    static Native.HookProc keyHook, mouseHook;
    static StreamWriter watchOut;
    static int lastLine, moveSince, moveX, moveY;
    static bool moving;
    // a bumped mouse is not the user taking over: the pointer has to travel this far within the window
    const int MoveTravel = 12, MoveWindowMs = 250;

    static void UserInput(string kind)
    {
        int now = Environment.TickCount;
        if (unchecked(now - lastLine) < 100) return;
        lastLine = now;
        watchOut.WriteLine(Json.Obj(new Dictionary<string, object> { { "input", kind } }));
        watchOut.Flush();
    }

    static IntPtr OnKey(int code, IntPtr wParam, IntPtr lParam)
    {
        int message = wParam.ToInt32();
        if (code >= 0 && (message == Native.WM_KEYDOWN || message == Native.WM_SYSKEYDOWN))
        {
            var key = (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
            if ((key.flags & Native.LLKHF_INJECTED) == 0) UserInput("key");
        }
        return Native.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
    }

    static IntPtr OnMouse(int code, IntPtr wParam, IntPtr lParam)
    {
        if (code >= 0)
        {
            int message = wParam.ToInt32();
            var mouse = (Native.MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.MSLLHOOKSTRUCT));
            if ((mouse.flags & Native.LLMHF_INJECTED) == 0)
            {
                if (message == Native.WM_MOUSEMOVE)
                {
                    int now = Environment.TickCount;
                    if (moving && unchecked(now - moveSince) <= MoveWindowMs)
                    {
                        double dx = mouse.pt.X - moveX, dy = mouse.pt.Y - moveY;
                        if (Math.Sqrt(dx * dx + dy * dy) >= MoveTravel) UserInput("mouse");
                    }
                    else { moving = true; moveSince = now; moveX = mouse.pt.X; moveY = mouse.pt.Y; }
                }
                else if (message == Native.WM_LBUTTONDOWN || message == Native.WM_RBUTTONDOWN || message == Native.WM_MBUTTONDOWN
                    || message == Native.WM_MOUSEWHEEL || message == Native.WM_MOUSEHWHEEL) UserInput("mouse");
            }
        }
        return Native.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
    }

    static int WatchInputCommand(Args a, StreamWriter stdout)
    {
        watchOut = stdout;
        keyHook = OnKey; mouseHook = OnMouse;
        IntPtr module = Native.GetModuleHandle(null);
        if (Native.SetWindowsHookEx(Native.WH_KEYBOARD_LL, keyHook, module, 0) == IntPtr.Zero
            || Native.SetWindowsHookEx(Native.WH_MOUSE_LL, mouseHook, module, 0) == IntPtr.Zero)
            throw new Fail("the user's input cannot be watched: hook error " + Marshal.GetLastWin32Error());
        stdout.WriteLine(Json.Obj(new Dictionary<string, object> { { "watching", true } }));
        stdout.Flush();
        double? seconds = a.Dbl("seconds");
        var end = new Thread(() =>
        {
            if (seconds.HasValue) Thread.Sleep((int)(seconds.Value * 1000));
            else
            {
                // the parent closing stdin, or dying, ends the watch: no orphan is left behind
                var stdin = Console.OpenStandardInput();
                var buffer = new byte[256];
                try { while (stdin.Read(buffer, 0, buffer.Length) > 0) { } } catch { }
            }
            Environment.Exit(0);
        });
        end.IsBackground = true;
        end.Start();
        Native.MSG msg;
        while (Native.GetMessage(out msg, IntPtr.Zero, 0, 0) > 0) { }
        return 0;
    }

    const int MostSuggestions = 5;

    static int SpellCommand(StreamWriter stdout)
    {
        var factory = (ISpellCheckerFactory)Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("7AB36653-1796-484B-BDFA-E74F1DB7C1DC")));
        var checkers = new Dictionary<string, ISpellChecker>();
        Func<string, ISpellChecker> checker = tag =>
        {
            ISpellChecker made;
            if (!checkers.TryGetValue(tag, out made))
            {
                try { made = factory.IsSupported(tag) ? factory.CreateSpellChecker(tag) : null; } catch { made = null; }
                checkers[tag] = made;
            }
            return made;
        };
        var stdin = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false));
        string line;
        while ((line = stdin.ReadLine()) != null)
        {
            var part = line.Split('\t');
            if (part.Length < 3) continue;
            var reply = new List<string> { part[0] };
            try
            {
                var tags = part[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                string word = part.Length > 3 ? part[3] : "";
                if (part[1] == "langs")
                {
                    var checkedByWindows = new List<string>();
                    foreach (var tag in tags) if (checker(tag) != null) checkedByWindows.Add(tag);
                    reply.Add(string.Join(",", checkedByWindows));
                }
                else if (part[1] == "check")
                {
                    bool wrong = false;
                    foreach (var tag in tags)
                    {
                        var c = checker(tag);
                        if (c == null) continue;
                        ISpellingError error;
                        wrong = c.Check(word).Next(out error) == 0;
                        if (!wrong) break;
                    }
                    reply.Add(wrong ? "1" : "0");
                }
                else if (part[1] == "suggest")
                {
                    foreach (var tag in tags)
                    {
                        var c = checker(tag);
                        if (c == null) continue;
                        var each = c.Suggest(word);
                        var one = new string[1];
                        while (reply.Count <= MostSuggestions && each.Next(1, one, IntPtr.Zero) == 0)
                            if (!string.IsNullOrEmpty(one[0]) && !reply.Contains(one[0])) reply.Add(one[0].Replace('\t', ' '));
                    }
                }
            }
            catch { }
            stdout.WriteLine(string.Join("\t", reply));
            stdout.Flush();
        }
        return 0;
    }

    static int Main(string[] argv)
    {
        try { Native.SetThreadDpiAwarenessContext(new IntPtr(-4)); } catch { try { Native.SetProcessDPIAware(); } catch { } }
        var stdout = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false));
        var a = new Args(argv);
        try
        {
            Dictionary<string, object> result;
            switch (a.Command)
            {
                case "perms": result = new Dictionary<string, object> { { "accessibility", true }, { "screenRecording", true } }; break;
                case "windows": result = WindowsCommand(); break;
                case "focus": result = FocusCommand(a); break;
                case "open-app": result = OpenAppCommand(a); break;
                case "screenshot": result = ScreenshotCommand(a); break;
                case "ax-tree": result = AxTreeCommand(a); break;
                case "ax-text": result = AxTextCommand(a); break;
                case "window-at": result = WindowAtCommand(a); break;
                case "click": result = ClickCommand(a); break;
                case "move": result = MoveCommand(a); break;
                case "drag": result = DragCommand(a); break;
                case "type": result = TypeCommand(a); break;
                case "key": result = KeyCommand(a); break;
                case "scroll": result = ScrollCommand(a); break;
                case "watch-input": return WatchInputCommand(a, stdout);
                case "spell": return SpellCommand(stdout);
                default:
                    stdout.WriteLine(Json.Obj(new Dictionary<string, object> { { "error", "unknown command \"" + a.Command + "\"" } }));
                    stdout.Flush();
                    return 2;
            }
            stdout.WriteLine(Json.Obj(result));
            stdout.Flush();
            return 0;
        }
        catch (Exception e)
        {
            stdout.WriteLine(Json.Obj(new Dictionary<string, object> { { "error", e is Fail ? e.Message : e.ToString() } }));
            stdout.Flush();
            return 1;
        }
    }
}
