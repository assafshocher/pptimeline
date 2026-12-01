using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTimeline
{
    // The host supplies a disposable picture. The form, HWNDs, Win32 capture,
    // message dispatch and painting are the same as the shipped Windows UI.
    internal static class NativeInput
    {
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, uint message, IntPtr flags, IntPtr xy);
        [DllImport("user32.dll")] private static extern IntPtr GetCapture();
        [DllImport("user32.dll")] private static extern IntPtr GetFocus();
        [DllImport("user32.dll")] private static extern bool ReleaseCapture();
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(Point point);
        private const uint Down = 0x201, Move = 0x200, Up = 0x202;
        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        private static void Send(Control window, uint kind, int x, int y)
        {
            var xy = new IntPtr((y << 16) | (x & 0xffff));
            // Dispatch synchronously. Pumping the desktop queue during this
            // synthetic drag can insert a WM_MOUSEMOVE at the real cursor's
            // position after capture changes, replacing the tested endpoint.
            SendMessage(window.Handle, kind, kind == Up ? IntPtr.Zero : new IntPtr(1), xy);
        }

        private static void CaptureFrame(Form window, string folder, string name, int expectedX, int expectedY, int emptyX, int emptyY)
        {
            using (var b = new Bitmap(window.ClientSize.Width, window.ClientSize.Height))
            {
                window.DrawToBitmap(b, window.ClientRectangle);
                b.Save(Path.Combine(folder, name + ".png"), ImageFormat.Png);
                Color p = b.GetPixel(expectedX, expectedY), empty = b.GetPixel(emptyX, emptyY);
                Check(p.R > 230 && p.B > 230 && p.G < 24, "Missing moving artwork in " + name);
                Check(empty.G > 230, "An extra copy of the shape is visible in " + name);
            }
        }

        [STAThread]
        private static int Main(string[] args)
        {
            string fixture = Path.Combine(Path.GetTempPath(), "PPTimeline-input-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(fixture);
            try
            {
                string evidence = args.Length == 1 ? Path.GetFullPath(args[0]) : Path.Combine(fixture, "evidence");
                Directory.CreateDirectory(evidence);
                Application.EnableVisualStyles();
                using (var editor = new Form { Text = "PPTimeline disposable editor", StartPosition = FormStartPosition.Manual, Bounds = new Rectangle(24, 30, 760, 580) })
                {
                    int basePresses = 0;
                    editor.MouseDown += (s, e) => basePresses++;
                    var editorText = new TextBox { Bounds = new Rectangle(2, 2, 32, 20) };
                    editor.Controls.Add(editorText);
                    editor.Show(); editor.Activate(); editorText.Focus(); Application.DoEvents();
                    var host = new TimelineHost(editor, fixture);
                    using (var timeline = new TimelineWindow(host))
                    {
                        host.Publish(); Application.DoEvents();
                        var surface = Application.OpenForms.OfType<StateSurface>().Single();
                        var bar = Application.OpenForms.Cast<Form>().Single(f => f.Text == "PPTimeline");
                        var add = bar.Controls.OfType<Button>().Single(b => b.AccessibleName == "Add a click after the last state");
                        int buttonClicks = 0; add.Click += (s, e) => buttonClicks++;
                        Check(GetFocus() == editorText.Handle, "The fixture editor must retain initial keyboard focus.");
                        Send(add, Down, add.Width / 2, add.Height / 2);
                        Check(GetFocus() == editorText.Handle, "Pressing a palette button stole the editor's keyboard focus.");
                        Send(add, Up, add.Width / 2, add.Height / 2);
                        Check(buttonClicks == 1 && GetFocus() == editorText.Handle,
                              "A palette click must run once and leave typing and paste in the editor.");
                        var start = new Point(60, 72);
                        var hit = WindowFromPoint(surface.PointToScreen(start));
                        Check(hit == surface.Handle, "Windows hit-testing did not choose the state canvas.");
                        CaptureFrame(surface, evidence, "1-before", 60, 72, 164, 106);
                        Send(surface, Down, 60, 72);
                        Check(GetCapture() == surface.Handle, "The state canvas did not capture the mouse.");
                        Send(surface, Move, 164, 106);
                        Check(host.Writes == 0, "PowerPoint would receive a move before mouse-up.");
                        CaptureFrame(surface, evidence, "2-button-held", 164, 106, 60, 72);
                        Send(surface, Up, 164, 106);
                        Check(host.Writes == 1 && host.Last == new PointF(144, 94) && GetCapture() != surface.Handle,
                              "The drop should commit one endpoint and release capture.");
                        CaptureFrame(surface, evidence, "3-released", 164, 106, 60, 72);
                        Send(surface, Down, 164, 106);
                        Send(surface, Move, 217, 184);
                        Check(ReleaseCapture(), "The cancellation case must begin with mouse capture.");
                        Application.DoEvents();
                        Send(surface, Up, 217, 184);
                        Check(host.Writes == 1, "Losing capture wrote a second motion.");
                        CaptureFrame(surface, evidence, "4-cancelled", 164, 106, 217, 184);
                        Send(surface, Down, 164, 106);
                        Send(surface, Move, 202, 150);
                        // A different window receives this release. Exercise the
                        // watchdog with sampled hardware state, without injecting
                        // desktop-wide input or delivering WM_LBUTTONUP to the canvas.
                        surface.ObservePrimaryButton(true);
                        surface.ObservePrimaryButton(false);
                        Check(!surface.Dragging && GetCapture() != surface.Handle && host.Writes == 1,
                              "Missing mouse-up left capture stuck or committed a move.");
                        CaptureFrame(surface, evidence, "4b-release-outside", 164, 106, 202, 150);
                        host.ShowState(0);
                        CaptureFrame(surface, evidence, "5-returned-to-Start", 60, 72, 164, 106);
                        Check(basePresses == 0, "A numbered-state gesture reached the underlying editor.");
                        host.ShowState(-1);
                        Check(!surface.Visible && WindowFromPoint(editor.PointToScreen(new Point(110, 110))) == editor.Handle,
                              "Master did not give the underlying editor its canvas back.");
                    }
                }
                Console.WriteLine("PASS Windows hit testing, OS mouse messages, held-frame pixels, one drop, lost-capture and missing-release cancellation, preserved editor keyboard focus, earlier pose and Master handoff.");
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
            finally { Directory.Delete(fixture, true); }
        }
    }
}
