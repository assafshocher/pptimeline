using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace PPTimelineVerification
{
    // The driver addresses a verified window handle. It never injects
    // desktop-wide keystrokes, moves the user's mouse or reads the clipboard.
    public static class DesktopProbe
    {
        private delegate bool EnumWindowsProc(IntPtr window, IntPtr data);
        [StructLayout(LayoutKind.Sequential)]
        private struct Rect { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)]
        private struct Pt { public int X, Y; }
        [DllImport("user32")] private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr data);
        [DllImport("user32")] private static extern bool EnumChildWindows(IntPtr window, EnumWindowsProc callback, IntPtr data);
        [DllImport("user32", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr window, StringBuilder text, int max);
        [DllImport("user32", EntryPoint = "SendMessageTimeoutW", CharSet = CharSet.Unicode)]
        private static extern IntPtr ReadText(IntPtr hwnd, uint msg, UIntPtr wp, StringBuilder text, uint flags, uint timeout, out UIntPtr result);
        [DllImport("user32")] private static extern IntPtr GetWindow(IntPtr window, uint cmd);
        [DllImport("user32")] private static extern IntPtr GetAncestor(IntPtr window, uint kind);
        [DllImport("user32")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32")] private static extern bool IsWindowEnabled(IntPtr window);
        [DllImport("user32")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32")] private static extern bool GetClientRect(IntPtr window, out Rect rect);
        [DllImport("user32")] private static extern IntPtr WindowFromPoint(Pt screen);
        [DllImport("user32")] private static extern bool ScreenToClient(IntPtr window, ref Pt point);
        [DllImport("user32")] private static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
        [DllImport("user32", SetLastError = true)] private static extern IntPtr SendMessageTimeout(IntPtr hwnd, uint msg, UIntPtr wp, IntPtr lp, uint flags, uint timeout, out UIntPtr result);
        [DllImport("user32", SetLastError = true)] private static extern bool PostMessage(IntPtr hwnd, uint msg, UIntPtr wp, IntPtr lp);
        [DllImport("user32")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        public static IntPtr SetPixelCoordinates() { return SetThreadDpiAwarenessContext(new IntPtr(-4)); }
        public static void RestoreDpi(IntPtr previous) { if (previous != IntPtr.Zero) SetThreadDpiAwarenessContext(previous); }
        public static int Pid(IntPtr hwnd) { uint pid; GetWindowThreadProcessId(hwnd, out pid); return (int)pid; }
        public static bool InFront(IntPtr editor) { return GetAncestor(GetForegroundWindow(), 2) == GetAncestor(editor, 2); }

        private static string Name(IntPtr window)
        {
            var label = new StringBuilder(256);
            GetWindowText(window, label, label.Capacity);
            if (label.Length == 0) {
                UIntPtr count;
                ReadText(window, 0x000d, (UIntPtr)label.Capacity, label, 2, 250, out count);
            }
            return label.ToString();
        }

        public static IntPtr Palette(int pid, IntPtr editor)
        {
            var found = IntPtr.Zero;
            EnumWindows(delegate(IntPtr w, IntPtr data) {
                if (Pid(w) != pid || !IsWindowVisible(w) || Name(w) != "PPTimeline" || GetWindow(w, 4) != editor) return true;
                found = w; return false;
            }, IntPtr.Zero);
            return found;
        }

        public static bool Button(IntPtr bar, int pid, string label)
        {
            if (bar == IntPtr.Zero || Pid(bar) != pid || !IsWindowVisible(bar)) return false;
            IntPtr button = IntPtr.Zero;
            EnumChildWindows(bar, delegate(IntPtr w, IntPtr data) {
                if (IsWindowVisible(w) && IsWindowEnabled(w) && Pid(w) == pid && Name(w) == label) { button = w; return false; }
                return true;
            }, IntPtr.Zero);
            // Use the standard WinForms button command. Enqueue so the
            // PowerShell client is free while PowerPoint services automation.
            return button != IntPtr.Zero && PostMessage(button, 0x00F5, UIntPtr.Zero, IntPtr.Zero);
        }

        public static IntPtr Canvas(int pid, IntPtr bar, IntPtr editor, int x, int y)
        {
            var hit = WindowFromPoint(new Pt { X = x, Y = y });
            var root = GetAncestor(hit, 2);
            if (root == IntPtr.Zero || root == bar || Pid(root) != pid || GetWindow(root, 4) != editor) return IntPtr.Zero;
            return root;
        }

        private static IntPtr Coordinate(int x, int y)
        {
            if (x < 0 || y < 0 || x > short.MaxValue || y > short.MaxValue) throw new ArgumentException("Point is outside the test canvas.");
            return new IntPtr((y << 16) | x);
        }

        public static void Pointer(IntPtr canvas, int pid, int x, int y, int message)
        {
            if (Pid(canvas) != pid || !IsWindowVisible(canvas) || (message != 0x0201 && message != 0x0200 && message != 0x0202))
                throw new InvalidOperationException("Test canvas changed before a pointer message.");
            var point = new Pt { X = x, Y = y }; Rect r;
            if (!ScreenToClient(canvas, ref point) || !GetClientRect(canvas, out r) ||
                point.X < 0 || point.Y < 0 || point.X >= r.Right || point.Y >= r.Bottom)
                throw new InvalidOperationException("Pointer destination is outside the test canvas.");
            var wp = message == 0x0202 ? UIntPtr.Zero : (UIntPtr)1;
            if (message == 0x0202)
            {
                // Native VBA can render for seconds after release.
                if (!PostMessage(canvas, (uint)message, wp, Coordinate(point.X, point.Y))) throw new InvalidOperationException("Mouse-up failed.");
                return;
            }
            UIntPtr unused;
            if (SendMessageTimeout(canvas, (uint)message, wp, Coordinate(point.X, point.Y), 2, 5000, out unused) == IntPtr.Zero)
                throw new InvalidOperationException("Mouse message timed out.");
        }

        public static Rectangle Capture(IntPtr hwnd, int pid, string file)
        {
            Rect r;
            if (hwnd == IntPtr.Zero || Pid(hwnd) != pid || !IsWindowVisible(hwnd) || !GetClientRect(hwnd, out r) ||
                r.Right < 10 || r.Bottom < 10 || r.Right > 10000 || r.Bottom > 10000)
                throw new InvalidOperationException("Test window is not visible or has invalid dimensions.");
            using (var bmp = new Bitmap(r.Right, r.Bottom, PixelFormat.Format24bppRgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    IntPtr dc = g.GetHdc();
                    try { if (!PrintWindow(hwnd, dc, 3)) throw new InvalidOperationException("PowerPoint could not capture the test window."); }
                    finally { g.ReleaseHdc(dc); }
                }
                bmp.Save(file, ImageFormat.Png);
                return MarkerBounds(bmp);
            }
        }

        // Bound the solid magenta test rectangle in the window's own image.
        public static Rectangle MarkerBounds(Bitmap bitmap)
        {
            var rect = new Rectangle(0, 0, bitmap.Width, bitmap.Height);
            var data = bitmap.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            try {
                int minX = rect.Width, minY = rect.Height, maxX = -1, maxY = -1;
                var row = new byte[rect.Width * 3];
                for (int y = 0; y < rect.Height; y++) {
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, row.Length);
                    for (int x = 0; x < rect.Width; x++) {
                        int i = x * 3;
                        if (row[i] < 155 || row[i+1] > 55 || row[i+2] < 195) continue;
                        minX = Math.Min(x, minX); maxX = Math.Max(x, maxX); minY = Math.Min(y, minY); maxY = Math.Max(y, maxY);
                    }
                }
                if (maxX - minX < 5 || maxY - minY < 5)
                    throw new InvalidOperationException("Magenta test artwork was not visible in " + rect.Size + ".");
                return Rectangle.FromLTRB(minX, minY, maxX + 1, maxY + 1);
            } finally { bitmap.UnlockBits(data); }
        }

        public static void TestPixelDriver()
        {
            using (var window = new Form()) {
                window.StartPosition = FormStartPosition.Manual; window.Location = new Point(40, 40);
                window.ClientSize = new Size(200, 160); window.BackColor = Color.White;
                var block = new Rectangle(25, 32, 40, 20);
                bool down = false; int moves = 0, ups = 0;
                window.Paint += delegate(object s, PaintEventArgs e) { e.Graphics.FillRectangle(Brushes.Magenta, block); };
                window.MouseDown += delegate { down = true; };
                window.MouseMove += delegate(object s, MouseEventArgs e) { if (down) { block.Location = e.Location; moves++; window.Refresh(); } };
                window.MouseUp += delegate { down = false; ups++; };
                var sampleButton = new Button { Text = "QA action", Top = 120, Width = 75 };
                int buttonClicks = 0; sampleButton.Click += delegate { buttonClicks++; }; window.Controls.Add(sampleButton);
                window.Show(); Application.DoEvents();
                int pid = Pid(window.Handle);
                if (!Button(window.Handle, pid, "QA action")) throw new InvalidOperationException("Test button was not found.");
                Application.DoEvents();
                if (buttonClicks != 1) throw new InvalidOperationException("The test button command did not fire.");
                string temp = System.IO.Path.GetTempFileName();
                try {
                    var point = window.PointToScreen(new Point(30, 36));
                    var dest = window.PointToScreen(new Point(80, 84));
                    Pointer(window.Handle, pid, point.X, point.Y, 0x0201);
                    Pointer(window.Handle, pid, dest.X, dest.Y, 0x0200);
                    if (!down || moves == 0 || Capture(window.Handle, pid, temp) != new Rectangle(80, 84, 40, 20))
                        throw new InvalidOperationException("Held drag/window-image check failed.");
                    Pointer(window.Handle, pid, dest.X, dest.Y, 0x0202);
                    Application.DoEvents();
                    if (down || ups != 1) throw new InvalidOperationException("Release check failed.");
                } finally { System.IO.File.Delete(temp); }
            }
        }
    }
}
