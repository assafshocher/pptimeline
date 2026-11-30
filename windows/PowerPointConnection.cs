using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace PPTimeline
{
    // PowerPoint's type library declares Run(BSTR, SAFEARRAY(VARIANT)*).
    // Preserve the by-ref array across 32/64-bit Office without requiring the PIA.
    [ComImport, Guid("91493442-5A91-11CF-8700-00AA0060263B"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    internal interface IPowerPointMacros
    {
        [DispId(2022)]
        [return: MarshalAs(UnmanagedType.Struct)]
        object Run([MarshalAs(UnmanagedType.BStr)] string macro,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref object[] arguments);
    }

    internal sealed class PowerPointConnection : IDisposable
    {
        internal readonly object ApplicationObject;
        readonly IPowerPointMacros macros;
        internal readonly uint ProcessId;
        readonly Process process;
        internal bool Exited { get { return process.HasExited; } }
        internal readonly string Folder;
        internal dynamic App { get { return ApplicationObject; } }

        internal PowerPointConnection()
        {
            IntPtr foreground = NativeWindowInfo.Foreground;
            object office = NativeWindowInfo.GetPowerPointForWindow(foreground);
            if (office == null) {
                try { office = Marshal.GetActiveObject("PowerPoint.Application"); }
                catch (COMException e) { throw new InvalidOperationException("Open a presentation in desktop PowerPoint, then open PPTimeline from its ribbon.", e); }
            }
            ApplicationObject = office;
            try {
                macros = (IPowerPointMacros)office;
                var appHwnd = new IntPtr((int)App.HWND);
                ProcessId = NativeWindowInfo.Pid(appHwnd);
                if (ProcessId == 0) throw new InvalidOperationException("PowerPoint has no active desktop window.");
                VerifyInstalledAddin();
                string temp = Environment.GetEnvironmentVariable("TEMP");
                if (string.IsNullOrWhiteSpace(temp) || !Path.IsPathRooted(temp))
                    throw new IOException("The Windows TEMP directory is unavailable.");
                Folder = Path.Combine(temp, "SlideFlowTimeline-" + Guid.NewGuid().ToString("D"));
                Directory.CreateDirectory(Folder);
                process = Process.GetProcessById((int)ProcessId);
                // Pin the OS handle now; a subsequent launch may reuse the numeric PID.
                _ = process.Handle;
            } catch { Release(office); throw; }
        }

        void VerifyInstalledAddin()
        {
            string expected = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "PPTimeline.ppam"));
            object collection = null;
            try {
                collection = App.AddIns;
                dynamic addins = collection;
                int count = addins.Count;
                for (int i = 1; i <= count; i++) {
                    object obj = null;
                    try {
                        obj = addins.Item(i);
                        dynamic addin = obj;
                        if (string.Equals((string)addin.FullName, expected, StringComparison.OrdinalIgnoreCase) &&
                            Convert.ToInt32(addin.Loaded) != 0) return;
                    } finally { Release(obj); }
                }
            } finally { Release(collection); }
            throw new InvalidOperationException("Install PPTimeline and enable PPTimeline.ppam in PowerPoint Add-ins, then reopen the timeline.");
        }

        internal int Call(string name, params string[] more)
        {
            object[] arguments = new object[more.Length + 1];
            arguments[0] = Folder;
            Array.Copy(more, 0, arguments, 1, more.Length);
            object result = macros.Run("PPTimeline.ppam!SlideFlowTimelineBridge." + name, ref arguments);
            if (result == null) throw new InvalidOperationException("PowerPoint returned no result from " + name + ".");
            return Convert.ToInt32(result);
        }

        internal IntPtr EditorWindow()
        {
            object editor = null;
            try {
                editor = App.ActiveWindow;
                return NativeWindowInfo.Root(new IntPtr((int)((dynamic)editor).HWND));
            } finally { Release(editor); }
        }

        internal bool ZoomToFit()
        {
            object editor = null, view = null;
            try {
                editor = App.ActiveWindow;
                view = ((dynamic)editor).View;
                return Convert.ToInt32(((dynamic)view).ZoomToFit) == -1;
            } catch (COMException) { return false; }
            finally { Release(view); Release(editor); }
        }

        internal int EffectCount()
        {
            object editor = null, view = null, slide = null, timeline = null, sequence = null;
            try {
                editor = App.ActiveWindow;
                view = ((dynamic)editor).View;
                slide = ((dynamic)view).Slide;
                timeline = ((dynamic)slide).TimeLine;
                sequence = ((dynamic)timeline).MainSequence;
                return (int)((dynamic)sequence).Count;
            } finally { Release(sequence); Release(timeline); Release(slide); Release(view); Release(editor); }
        }

        internal static void Release(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj)) Marshal.ReleaseComObject(obj);
        }

        public void Dispose() { process.Dispose(); Release(ApplicationObject); }
    }

    internal static class NativeWindowInfo
    {
        [StructLayout(LayoutKind.Sequential)]
        struct Rect { public int Left, Top, Right, Bottom; }

        delegate bool EnumWindow(IntPtr child, IntPtr arg);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumWindow callback, IntPtr arg);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hwnd, StringBuilder name, int length);
        [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr window, uint kind);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr hwnd, out Rect r);
        [DllImport("user32.dll")] internal static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern short GetAsyncKeyState(int virtualKey);
        [DllImport("oleacc.dll")]
        static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint objectId, ref Guid iid,
            [MarshalAs(UnmanagedType.IDispatch)] out object accessible);

        static readonly int ourPid = Process.GetCurrentProcess().Id;
        internal static IntPtr Foreground { get { return GetForegroundWindow(); } }
        internal static uint Pid(IntPtr hwnd) { uint pid; GetWindowThreadProcessId(hwnd, out pid); return pid; }
        internal static IntPtr Root(IntPtr hwnd) { return GetAncestor(hwnd, 2); }
        internal static bool SameForegroundProcess(uint pid)
        {
            uint active = Pid(Foreground);
            return active == pid || active == ourPid;
        }
        internal static bool CanShow(IntPtr editor)
        {
            if (editor == IntPtr.Zero || !IsWindowVisible(editor) || !IsWindowEnabled(editor) || IsIconic(editor)) return false;
            IntPtr front = Foreground;
            return Pid(front) == ourPid || Root(front) == editor;
        }
        internal static Rectangle Bounds(IntPtr hwnd)
        {
            Rect r;
            return GetWindowRect(hwnd, out r) ? Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom) : Rectangle.Empty;
        }

        static bool IsDocumentPane(IntPtr hwnd)
        {
            var name = new StringBuilder(128);
            GetClassName(hwnd, name, name.Capacity);
            return string.Equals(name.ToString(), "paneClassDC", StringComparison.OrdinalIgnoreCase);
        }

        internal static object GetPowerPointForWindow(IntPtr foreground)
        {
            uint pid = Pid(foreground);
            if (pid == 0) return null;
            try {
                using (var p = Process.GetProcessById((int)pid))
                    if (!string.Equals(p.ProcessName, "POWERPNT", StringComparison.OrdinalIgnoreCase)) return null;
            } catch (ArgumentException) { return null; }
            object application = null;
            EnumChildWindows(Root(foreground), (hwnd, arg) => {
                if (!IsDocumentPane(hwnd)) return true;
                object document = null;
                try {
                    Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
                    if (AccessibleObjectFromWindow(hwnd, 0xfffffff0, ref iid, out document) >= 0 && document != null)
                        application = ((dynamic)document).Application;
                } catch (COMException) { }
                finally { PowerPointConnection.Release(document); }
                return application == null;
            }, IntPtr.Zero);
            return application;
        }

        internal static Rectangle SlideViewport(IntPtr editor, Rectangle paper)
        {
            // Office identifies its native document surface with paneClassDC. Clipping
            // to that child preserves slide coordinates for zoomed/panned editing.
            Rectangle best = Rectangle.Empty;
            var center = new Point(paper.Left + paper.Width / 2, paper.Top + paper.Height / 2);
            EnumChildWindows(editor, (child, arg) => {
                if (!IsWindowVisible(child) || !IsDocumentPane(child)) return true;
                Rectangle bounds = Bounds(child);
                if (!bounds.Contains(center)) return true;
                var overlap = Rectangle.Intersect(bounds, paper);
                if (!overlap.IsEmpty && (best.IsEmpty || (long)overlap.Width * overlap.Height < (long)best.Width * best.Height))
                    best = overlap;
                return true;
            }, IntPtr.Zero);
            return best;
        }
    }
}
