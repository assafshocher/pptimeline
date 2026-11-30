using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace PPTimeline
{
    // This executable links the production UI + scene parser against a fixture
    // instead of COM. It creates real, owned Windows forms on the runner desktop.
    internal sealed class TimelineHost
    {
        internal event Action Changed;
        internal int State { get; private set; }
        internal int LastClick { get { return Scene.LastClick; } }
        internal bool Visible { get { return true; } }
        internal bool NativeEditing { get; set; }
        internal bool Busy { get; set; }
        internal bool Ended { get; set; }
        internal bool Teleport { get; private set; }
        internal int Entrance { get; private set; }
        internal int Exit { get; private set; }
        internal string Notice { get { return ""; } }
        internal TimelineScene Scene { get; private set; }
        internal IntPtr Owner { get; private set; }
        internal Rectangle Paper { get; private set; }
        internal Rectangle Viewport { get { return Paper; } }
        internal Rectangle WindowBounds { get; set; }
        internal bool CanDraw { get { return State >= 0 && !NativeEditing; } }
        internal int Writes, Clicks, Appends;
        internal PointF Last;
        internal int LastId;
        private readonly string folder;
        internal TimelineHost(Form owner, string folder)
        {
            this.folder = folder; Owner = owner.Handle; WindowBounds = owner.Bounds;
            Paper = new Rectangle(owner.Left + 42, owner.Top + 42, 400, 240);
            Entrance = Exit = 1; State = 1;
            MakeScene(folder, new PointF(40, 60)); Scene = TimelineScene.Load(folder);
        }
        internal void Poll() { }
        internal void ShowState(int index) { State = index; Publish(); }
        internal void Append() { Appends++; }
        internal void SetDefaults(bool jump, int entrance, int exit) { Teleport = jump; Entrance = entrance; Exit = exit; Publish(); }
        internal bool CloseTimeline() { Ended = true; return true; }
        internal bool Move(TimelineItem item, PointF target)
        {
            Last = target; LastId = item.Id; Writes++;
            MakeScene(folder, target); Scene = TimelineScene.Load(folder); Publish(); return true;
        }
        internal void Select(TimelineItem item) { Clicks++; LastId = item == null ? 0 : item.Id; Publish(); }
        internal void Author(TimelineItem item, string kind, int preset) { }
        internal void Publish() { if (Changed != null) Changed(); }
        private static void ImageFile(string folder, string name, int w, int h, Action<Graphics> draw)
        {
            using (var image = new Bitmap(w, h))
            {
                using (var graphics = Graphics.FromImage(image)) draw(graphics);
                image.Save(Path.Combine(folder, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
            }
        }
        private static void MakeScene(string folder, PointF target)
        {
            File.WriteAllText(Path.Combine(folder, "scene.tsv"), "SCENE\ttest\t400\t240\t1\tUI fixture\t#FFFFFF\n" +
                "SHAPE\t0\t8\t40\t60\t40\t24\t1\tFixture\t1\n" +
                "SHAPE\t1\t8\t" + ((int)target.X) + "\t" + ((int)target.Y) + "\t40\t24\t1\tFixture\t1\n" +
                "SHAPE\t1\t17\t240\t60\t20\t20\t2\tView only\t0\n");
            ImageFile(folder, "background", 400, 240, g => g.Clear(Color.White));
            ImageFile(folder, "shape-8", 40, 24, g => g.Clear(Color.Magenta));
            ImageFile(folder, "shape-17", 20, 20, g => g.Clear(Color.Gray));
            ImageFile(folder, "master", 400, 240, g => { g.Clear(Color.White); g.FillRectangle(Brushes.Magenta, 40, 60, 40, 24); });
            File.Copy(Path.Combine(folder, "master.png"), Path.Combine(folder, "state-0.png"), true);
            ImageFile(folder, "state-1", 400, 240, g => {
                g.Clear(Color.White); g.FillRectangle(Brushes.Magenta, target.X, target.Y, 40, 24); g.FillRectangle(Brushes.Gray, 240, 60, 20, 20);
            });
        }
    }

    internal static class UiSmoke
    {
        [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);
        [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr window, int msg, IntPtr wParam, IntPtr lParam);
        private static void Require(bool value, string name) { if (!value) throw new InvalidOperationException(name); }
        private static void Mouse(StateSurface surface, string eventName, int x, int y)
        {
            // Dispatch directly to the real WinForms input path without moving a person's mouse.
            var method = typeof(StateSurface).GetMethod("OnMouse" + eventName, BindingFlags.NonPublic | BindingFlags.Instance);
            method.Invoke(surface, new object[] { new MouseEventArgs(MouseButtons.Left, 1, x, y, 0) });
            Application.DoEvents();
        }
        private static Color Sample(Form canvas, int x, int y)
        {
            using (var image = new Bitmap(canvas.Width, canvas.Height))
            {
                canvas.DrawToBitmap(image, canvas.ClientRectangle);
                return image.GetPixel(x, y);
            }
        }
        private static bool Purple(Color p) { return p.R > 230 && p.G < 24 && p.B > 230; }
        private static Button Button(Form bar, string help)
        {
            return bar.Controls.OfType<Button>().Single(b => b.AccessibleName == help && b.Visible);
        }
        private static void Mode(TimelineWindow ui, Form bar, string name)
        {
            Button(bar, "Choose timeline size").PerformClick(); Application.DoEvents();
            var menu = (ContextMenuStrip)typeof(TimelineWindow).GetField("activeMenu", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(ui);
            var item = menu.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == name); item.PerformClick();
            menu.Close(); Application.DoEvents();
        }
        private static void CheckAppend(TimelineHost host, Form bar)
        {
            var add = Button(bar, "Add a click after the last state");
            Require(bar.ClientRectangle.Contains(add.Bounds) && bar.Controls.Cast<Control>().Where(c => c != add && c.Visible)
                    .All(c => !c.Bounds.IntersectsWith(add.Bounds)), "Add State clipped or covered");
            int count = host.Appends;
            add.PerformClick();
            Require(host.Appends == count + 1, "Add State did not append once");
            host.Busy = true; host.Publish();
            Require(!add.Enabled, "Small Add State enabled during a write");
            host.Busy = false; host.Publish();
            Require(add.Enabled, "Small Add State failed to re-enable");
        }
        [STAThread]
        internal static int Main()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PPTimelineUiSmoke-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                Application.EnableVisualStyles();
                using (var owner = new Form { Text = "PPTimeline UI fixture", StartPosition = FormStartPosition.Manual, Bounds = new Rectangle(20, 30, 760, 580) })
                {
                    owner.Show(); Application.DoEvents();
                    var host = new TimelineHost(owner, dir);
                    using (var ui = new TimelineWindow(host))
                    {
                        host.Publish(); Application.DoEvents();
                        var surface = Application.OpenForms.OfType<StateSurface>().Single();
                        var bar = Application.OpenForms.Cast<Form>().Single(f => f.Text == "PPTimeline");
                        foreach (Form window in new Form[] { surface, bar })
                        {
                            Require(window.Visible && GetWindow(window.Handle, 4) == owner.Handle, "Window must stay with its document");
                            Require((GetWindowLong(window.Handle, -20) & 0x08000000) != 0, "Missing WS_EX_NOACTIVATE");
                            Require(SendMessage(window.Handle, 0x21, owner.Handle, IntPtr.Zero) == (IntPtr)3, "Mouse would activate timeline");
                        }
                        Require(Purple(Sample(surface, 60, 72)), "Missing starting shape");
                        Mouse(surface, "Down", 60, 72); Mouse(surface, "Move", 160, 102);
                        Require(host.Writes == 0 && surface.Dragging, "Native write before release");
                        Require(Purple(Sample(surface, 160, 102)) && !Purple(Sample(surface, 60, 72)), "Artwork did not track mouse while held");
                        Mouse(surface, "Up", 160, 102);
                        Require(host.Writes == 1 && host.LastId == 8 && host.Last == new PointF(140, 90), "Release did not write one correct endpoint");
                        Require(Purple(Sample(surface, 160, 102)) && host.Scene.States[0][0].Bounds.Location == new PointF(40, 60), "Drop or earlier state moved");
                        Mouse(surface, "Down", 60, 72); Mouse(surface, "Up", 60, 72);
                        Require(host.LastId == 0, "Clicking the old position selected a base object");
                        Mouse(surface, "Down", 249, 69); Mouse(surface, "Move", 300, 80); Mouse(surface, "Up", 300, 80);
                        Require(host.Writes == 1, "View-only object accepted drag");

                        var strip = bar.Controls.OfType<Filmstrip>().Single();
                        Require(strip.AccessibilityObject.GetChildCount() == 3, "Accessibility state list");
                        strip.AccessibilityObject.GetChild(0).DoDefaultAction();
                        Require(host.State == -1 && !surface.Visible, "Master must release the canvas");
                        Mode(ui, bar, "Scrubber");
                        Require(bar.Controls.OfType<TrackBar>().Single().Visible, "No compact scrubber");
                        CheckAppend(host, bar);
                        Mode(ui, bar, "Corner counter");
                        CheckAppend(host, bar);
                        var fullWindow = host.WindowBounds;
                        host.WindowBounds = new Rectangle(fullWindow.Location, new Size((int)Math.Ceiling(215 * WindowInput.Scale(host.Owner)), fullWindow.Height));
                        host.Publish(); CheckAppend(host, bar);
                        host.WindowBounds = fullWindow; host.Publish();
                        Button(bar, "Next state").PerformClick(); Application.DoEvents();
                        Require(host.State == 0 && surface.Visible, "Corner counter failed to navigate");
                        Button(bar, "Choose timeline size").PerformClick(); Application.DoEvents();
                        var active = (ContextMenuStrip)typeof(TimelineWindow).GetField("activeMenu", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(ui);
                        active.Close(); Application.DoEvents();
                        Mode(ui, bar, "Filmstrip");
                        Button(bar, "Place one object with a PowerPoint drawing tool").PerformClick(); Application.DoEvents();
                        Require(!surface.Visible, "Native placement kept the shield");
                        Button(bar, "Place one object with a PowerPoint drawing tool").PerformClick(); Application.DoEvents();
                        Require(surface.Visible, "Cancelling placement did not restore the shield");
                        host.Busy = true; host.Publish();
                        Mouse(surface, "Down", 60, 72); Mouse(surface, "Move", 160, 102); Mouse(surface, "Up", 160, 102);
                        Require(host.Writes == 1, "Busy canvas leaked a drag");
                    }
                }
                Console.WriteLine("PASS owned nonactivating windows, live drag pixels, one drop, click targeting, Master, filmstrip, scrubber, corner, placement and busy shield.");
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally { if (Directory.Exists(dir)) Directory.Delete(dir, true); }
        }
    }
}
