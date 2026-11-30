using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PPTimeline
{
    // Owned tool windows stay with the document. PowerPoint retains keyboard focus.
    internal class ToolWindow : Form
    {
        internal event Action<IntPtr> RawInput;
        internal ToolWindow()
        {
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            DoubleBuffered = true;
            BackColor = Color.White;
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x08000000 | 0x00000080; // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW
                return cp;
            }
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0021) { m.Result = (IntPtr)3; return; } // MA_NOACTIVATE
            if (m.Msg == 0x00ff && RawInput != null) RawInput(m.LParam);
            base.WndProc(ref m);
        }
    }

    internal sealed class PaletteButton : Button
    {
        protected override void WndProc(ref Message m)
        {
            // Flat WinForms buttons call Focus() on mouse-down even when their
            // parent returned MA_NOACTIVATE. Keep keyboard focus in PowerPoint,
            // while preserving normal button clicks and accessibility invocation.
            if (m.Msg == 0x0201 || m.Msg == 0x0203) // WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
            {
                SetStyle(ControlStyles.Selectable, false);
                try { base.WndProc(ref m); }
                finally { SetStyle(ControlStyles.Selectable, true); }
                return;
            }
            base.WndProc(ref m);
        }
    }

    internal static class WindowInput
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Device { public ushort Page, Usage; public uint Flags; public IntPtr Target; }
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool RegisterRawInputDevices([In] Device[] devices, uint count, uint size);
        [DllImport("user32.dll")]
        private static extern uint GetRawInputData(IntPtr input, uint command, IntPtr data, ref uint size, uint header);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] private static extern uint GetMessagePos();
        internal static Point MessagePoint
        {
            get { uint xy = GetMessagePos(); return new Point(unchecked((short)xy), unchecked((short)(xy >> 16))); }
        }
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr handle);
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr handle, IntPtr after, int x, int y, int w, int h, uint flags);

        internal static bool PrimaryButtonDown { get { return GetAsyncKeyState(SystemInformation.MouseButtonsSwapped ? 0x02 : 0x01) < 0; } }
        internal static bool EscapeDown { get { return GetAsyncKeyState(0x1b) < 0; } }
        internal static float Scale(IntPtr owner)
        {
            try { uint dpi = GetDpiForWindow(owner); return dpi == 0 ? 1f : dpi / 96f; }
            catch (EntryPointNotFoundException) { return 1f; }
        }
        internal static void Front(Form window)
        {
            if (window.Visible) SetWindowPos(window.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010);
        }
        // Track a single native placement and its Escape cancellation. Raw input is
        // observe-only, so the original drawing and key events still reach PowerPoint.
        internal static bool WatchPlacement(IntPtr window, bool watch)
        {
            uint flags = watch ? 0x100u : 1u;  // RIDEV_INPUTSINK or RIDEV_REMOVE
            IntPtr target = watch ? window : IntPtr.Zero;
            var devices = new[] {
                new Device { Page = 1, Usage = 2, Flags = flags, Target = target },
                new Device { Page = 1, Usage = 6, Flags = flags, Target = target }
            };
            return RegisterRawInputDevices(devices, (uint)devices.Length, (uint)Marshal.SizeOf(typeof(Device)));
        }
        internal const int CancelPlacement = 1 << 16;
        internal static int PlacementSignal(IntPtr input)
        {
            uint header = IntPtr.Size == 8 ? 24u : 16u, size = 0;
            if (GetRawInputData(input, 0x10000003, IntPtr.Zero, ref size, header) != 0 || size < header + 8 || size > 2048) return 0;
            var data = Marshal.AllocHGlobal((int)size);
            try
            {
                if (GetRawInputData(input, 0x10000003, data, ref size, header) != size) return 0;
                int type = Marshal.ReadInt32(data);
                if (type == 0) return (ushort)Marshal.ReadInt16(data, (int)header + 4);
                if (type == 1 && Marshal.ReadInt16(data, (int)header + 6) == 0x1b) return CancelPlacement;
                return 0;
            }
            finally { Marshal.FreeHGlobal(data); }
        }
    }

    // PowerPoint rewrites the PNG files on each render. Decode detached copies and
    // drop them on the next scene; never leave a lock on the native export files.
    internal sealed class Artwork : IDisposable
    {
        private sealed class Entry { internal Bitmap Image; internal long Bytes; internal int Last; }
        private readonly Dictionary<string, Entry> entries = new Dictionary<string, Entry>();
        private long bytes;
        private int clock;
        private TimelineScene scene;
        internal void Use(TimelineScene next)
        {
            if (ReferenceEquals(next, scene)) return;
            Dispose(); scene = next;
        }
        internal Bitmap Get(string file, bool thumbnail = false)
        {
            if (scene == null || string.IsNullOrEmpty(scene.Folder)) return null;
            string key = (thumbnail ? "thumb:" : "") + file;
            Entry entry;
            if (entries.TryGetValue(key, out entry)) { entry.Last = ++clock; return entry.Image; }
            Bitmap copy = null;
            try
            {
                using (var stream = new FileStream(Path.Combine(scene.Folder, file), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var source = Image.FromStream(stream))
                {
                    float ratio = thumbnail ? Math.Min(1f, Math.Min(180f / source.Width, 100f / source.Height)) : 1f;
                    copy = new Bitmap(Math.Max(1, (int)Math.Round(source.Width * ratio)), Math.Max(1, (int)Math.Round(source.Height * ratio)), PixelFormat.Format32bppPArgb);
                    using (var g = Graphics.FromImage(copy))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                        g.DrawImage(source, new Rectangle(Point.Empty, copy.Size), 0, 0, source.Width, source.Height, GraphicsUnit.Pixel);
                    }
                }
            }
            catch (IOException) { if (copy != null) copy.Dispose(); copy = null; }
            catch (ArgumentException) { if (copy != null) copy.Dispose(); copy = null; }
            catch (ExternalException) { if (copy != null) copy.Dispose(); copy = null; }
            catch (UnauthorizedAccessException) { if (copy != null) copy.Dispose(); copy = null; }
            // Negative entries are invalidated with the scene as well.
            entry = new Entry { Image = copy, Bytes = copy == null ? 0 : (long)copy.Width * copy.Height * 4, Last = ++clock };
            entries[key] = entry; bytes += entry.Bytes;
            while (bytes > 64L * 1024 * 1024 && entries.Count > 1)
            {
                var old = entries.Where(pair => pair.Key != key).OrderBy(pair => pair.Value.Last).First();
                entries.Remove(old.Key); bytes -= old.Value.Bytes;
                if (old.Value.Image != null) old.Value.Image.Dispose();
            }
            return copy;
        }
        public void Dispose()
        {
            foreach (var entry in entries.Values) if (entry.Image != null) entry.Image.Dispose();
            entries.Clear(); bytes = 0; scene = null;
        }
    }

    internal sealed class StateSurface : ToolWindow
    {
        private readonly TimelineHost host;
        private readonly Artwork art;
        private int? selectedId;
        private TimelineItem pressed;
        private TimelineScene gestureScene;
        private int gestureState;
        private Point start;
        private PointF? proposed;
        private bool blockClick;
        private bool observedButtonDown;
        private Rectangle paper;
        internal Action SelectionChanged;
        internal Action<Point> ObjectMenu;
        internal bool Dragging { get { return Capture && pressed != null; } }
        internal bool Committing { get; private set; }
        private List<TimelineItem> Items
        {
            get
            {
                List<TimelineItem> items;
                return host.Scene != null && host.Scene.States.TryGetValue(host.State, out items) ? items : null;
            }
        }
        internal TimelineItem Selected { get { return Items == null ? null : Items.FirstOrDefault(i => i.Id == selectedId); } }
        internal StateSurface(TimelineHost host, Artwork art)
        {
            this.host = host; this.art = art;
            AccessibleRole = AccessibleRole.Pane; AccessibleName = "Timeline state canvas";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
        }
        internal void SetPaper(Rectangle full, Rectangle clip)
        {
            if (paper != full || Bounds != clip)
            {
                if (Dragging) Cancel();
                paper = full; Bounds = clip; Invalidate();
            }
        }
        private RectangleF ConvertRect(RectangleF rect)
        {
            var s = host.Scene;
            return new RectangleF(paper.Left - Left + rect.X * paper.Width / s.Width, paper.Top - Top + rect.Y * paper.Height / s.Height,
                                  rect.Width * paper.Width / s.Width, rect.Height * paper.Height / s.Height);
        }
        private RectangleF Whole { get { return new RectangleF(paper.Left - Left, paper.Top - Top, paper.Width, paper.Height); } }
        internal static TimelineItem Pick(IList<TimelineItem> items, PointF p)
        {
            TimelineItem best = null;
            if (items != null) foreach (var item in items)
                if (item.Bounds.Contains(p) && (best == null || item.Z >= best.Z)) best = item;
            return best;
        }
        private TimelineItem Hit(Point p)
        {
            var s = host.Scene;
            if (s == null || paper.Width <= 0 || paper.Height <= 0) return null;
            return Pick(Items, new PointF((p.X - Whole.X) * s.Width / paper.Width, (p.Y - Whole.Y) * s.Height / paper.Height));
        }
        internal void SelectItem(TimelineItem item)
        {
            selectedId = item == null ? (int?)null : item.Id;
            Invalidate(); if (SelectionChanged != null) SelectionChanged();
        }
        internal void ClearSelection() { Cancel(); selectedId = null; Invalidate(); }
        internal void Cancel()
        {
            pressed = null; proposed = null; gestureScene = null; blockClick = false; observedButtonDown = false;
            if (Capture) Capture = false;
            Invalidate();
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!host.CanDraw || host.Busy || Committing) return;
            if (e.Button != MouseButtons.Left && e.Button != MouseButtons.Right) return;
            var item = Hit(e.Location); SelectItem(item);
            if (e.Button == MouseButtons.Right)
            {
                if (item != null && ObjectMenu != null) ObjectMenu(PointToScreen(e.Location));
                return;
            }
            if (item == null) { host.Select(null); return; }
            pressed = item; gestureScene = host.Scene; gestureState = host.State;
            start = PointToScreen(e.Location); Capture = true;
            observedButtonDown = WindowInput.PrimaryButtonDown;
        }
        internal void ObservePrimaryButton(bool down)
        {
            if (!Dragging) return;
            // A nonactivating window can miss mouse-up when the pointer leaves
            // its visible area. An unfinished gesture must never become a late drop.
            if (down) observedButtonDown = true;
            else if (observedButtonDown) Cancel();
        }
        protected override void OnMouseCaptureChanged(EventArgs e)
        {
            base.OnMouseCaptureChanged(e);
            if (!Capture && pressed != null) Cancel();
        }
        private void Track(Point point)
        {
            if (pressed == null || !Capture || paper.Width <= 0 || paper.Height <= 0) return;
            if (WindowInput.EscapeDown || host.State != gestureState || !ReferenceEquals(gestureScene, host.Scene)) { Cancel(); return; }
            int dx = point.X - start.X, dy = point.Y - start.Y;
            if (!blockClick && Math.Abs(dx) < Math.Max(2, SystemInformation.DragSize.Width / 2) && Math.Abs(dy) < Math.Max(2, SystemInformation.DragSize.Height / 2)) return;
            blockClick = true;
            if (!pressed.Movable) return;
            var target = new PointF(pressed.Bounds.X + dx * gestureScene.Width / paper.Width, pressed.Bounds.Y + dy * gestureScene.Height / paper.Height);
            if (proposed == target) return;
            proposed = target; Invalidate(); Update();
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (Dragging) Track(PointToScreen(e.Location));
            else { var target = Hit(e.Location); Cursor = target != null && target.Movable && !host.Busy ? Cursors.SizeAll : Cursors.Default; }
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Left || pressed == null) return;
            Track(PointToScreen(e.Location));
            var item = pressed; if (item == null) return;
            bool click = !blockClick;
            pressed = null; Capture = false;
            Committing = true;
            try
            {
                if (proposed.HasValue && proposed.Value != item.Bounds.Location) host.Move(item, proposed.Value);
                else if (click) host.Select(item);
            }
            finally { Committing = false; Cancel(); if (SelectionChanged != null) SelectionChanged(); }
        }
        private void PaintDrag(Graphics g, TimelineItem selected, RectangleF target)
        {
            var source = ConvertRect(selected.Bounds);
            var items = Items;
            if (items == null) return;
            // Reconstruct only the original footprint and the stacking at the new
            // footprint. An unrelated missing sprite elsewhere needs no recovery.
            var oldNeighbors = items.Where(i => i.Id != selected.Id && ConvertRect(i.Bounds).IntersectsWith(source)).OrderBy(i => i.Z).ToList();
            var front = items.Where(i => i.Z > selected.Z && ConvertRect(i.Bounds).IntersectsWith(target)).OrderBy(i => i.Z).ToList();
            bool canSeparate = art.Get(Sprite(selected)) != null && art.Get("background.png") != null &&
                oldNeighbors.All(i => art.Get(Sprite(i)) != null) && front.All(i => art.Get(Sprite(i)) != null);
            if (canSeparate)
            {
                var clip = g.Save();
                try
                {
                    g.SetClip(source, CombineMode.Intersect);
                    g.DrawImage(art.Get("background.png"), Whole);
                    foreach (var item in oldNeighbors) g.DrawImage(art.Get(Sprite(item)), ConvertRect(item.Bounds));
                }
                finally { g.Restore(clip); }
                g.DrawImage(art.Get(Sprite(selected)), target);
                foreach (var item in front) g.DrawImage(art.Get(Sprite(item)), ConvertRect(item.Bounds));
                return;
            }
            var moved = art.Get(Sprite(selected));
            if (moved != null) g.DrawImage(moved, target);
            else
            {
                var frame = art.Get("state-" + host.State + ".png");
                if (frame == null) return;
                var b = selected.Bounds; var s = host.Scene;
                var crop = new RectangleF(b.X / s.Width * frame.Width, b.Y / s.Height * frame.Height, b.Width / s.Width * frame.Width, b.Height / s.Height * frame.Height);
                g.DrawImage(frame, target, crop, GraphicsUnit.Pixel);
            }
            using (var guide = new Pen(TimelineWindow.Accent, 1f))
            {
                guide.DashStyle = DashStyle.Dot;
                g.DrawLine(guide, source.Left + source.Width / 2, source.Top + source.Height / 2,
                    target.Left + target.Width / 2, target.Top + target.Height / 2);
            }
        }
        private static string Sprite(TimelineItem item) { return "shape-" + item.Id + ".png"; }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics; var s = host.Scene;
            if (s == null || host.State < 0 || paper.IsEmpty) return;
            var selected = Selected; var frame = art.Get("state-" + host.State + ".png");
            g.InterpolationMode = InterpolationMode.HighQualityBilinear;
            if (frame != null) g.DrawImage(frame, Whole);
            if (selected == null) return;
            var rect = selected.Bounds;
            if (proposed.HasValue && ReferenceEquals(gestureScene, s))
            {
                rect.Location = proposed.Value; PaintDrag(g, selected, ConvertRect(rect));
            }
            var box = ConvertRect(rect); box.Inflate(1f, 1f);
            using (var halo = new Pen(Color.White, 3)) g.DrawRectangle(halo, box.X, box.Y, box.Width, box.Height);
            using (var edge = new Pen(TimelineWindow.Accent, 1.5f)) g.DrawRectangle(edge, box.X, box.Y, box.Width, box.Height);
        }
    }

    // Only the visible thumbnails are decoded, even on slides with long click sequences.
    internal sealed class Filmstrip : Control
    {
        private readonly TimelineHost host;
        private readonly Artwork art;
        private int first;
        private float scale = 1;
        internal Filmstrip(TimelineHost host, Artwork art)
        {
            this.host = host; this.art = art; DoubleBuffered = true; AccessibleName = "Click states";
            AccessibleRole = AccessibleRole.List; TabStop = false;
        }
        private int Tile { get { return Math.Max(1, (int)Math.Round(86 * scale)); } }
        private int Shown { get { return Math.Max(1, ClientSize.Width / Tile); } }
        private int MaxFirst { get { return Math.Max(0, host.LastClick + 2 - Shown); } }
        internal void Page(int sign) { first = Math.Max(0, Math.Min(MaxFirst, first + sign * Shown)); Invalidate(); }
        internal void Reveal(float dpi)
        {
            scale = dpi; int slot = host.State + 1;
            if (slot < first) first = slot;
            if (slot >= first + Shown) first = slot - Shown + 1;
            first = Math.Max(0, Math.Min(first, MaxFirst)); Invalidate();
        }
        protected override void OnMouseWheel(MouseEventArgs e) { if (e.Delta != 0) Page(e.Delta < 0 ? 1 : -1); }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Left || !ClientRectangle.Contains(e.Location) || host.Busy) return;
            int state = first + e.X / Tile - 1;
            if (state <= host.LastClick) host.ShowState(state);
        }
        private static string NameFor(int state) { return state < 0 ? "Master" : state == 0 ? "Start" : "Click " + state; }
        private Rectangle SlotBounds(int slot) { return new Rectangle((slot - first) * Tile + 2, 1, Tile - 5, Math.Max(4, Height - 3)); }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics; g.Clear(BackColor); g.InterpolationMode = InterpolationMode.HighQualityBilinear;
            for (int slot = first; slot <= host.LastClick + 1 && (slot - first) * Tile < Width; slot++)
            {
                int state = slot - 1; bool active = state == host.State;
                var r = SlotBounds(slot);
                using (var bg = new SolidBrush(active ? TimelineWindow.Tint : Color.White)) g.FillRectangle(bg, r);
                var image = art.Get(state < 0 ? "master.png" : "state-" + state + ".png", true);
                var imgRect = Rectangle.Inflate(r, -4, -3); int labelH = Math.Max(14, (int)Math.Round(18 * scale));
                imgRect.Height = Math.Max(1, imgRect.Height - labelH);
                if (image != null)
                {
                    float factor = Math.Min((float)imgRect.Width / image.Width, (float)imgRect.Height / image.Height);
                    float w = image.Width * factor, h = image.Height * factor;
                    g.DrawImage(image, imgRect.Left + (imgRect.Width - w) / 2, imgRect.Top + (imgRect.Height - h) / 2, w, h);
                }
                else
                {
                    using (var brush = new SolidBrush(Color.FromArgb(245, 245, 245))) g.FillRectangle(brush, imgRect);
                    TextRenderer.DrawText(g, state < 0 ? "M" : state.ToString(), Font, imgRect, Color.DimGray,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                }
                var text = new Rectangle(r.X + 2, r.Bottom - labelH - 1, r.Width - 4, labelH);
                TextRenderer.DrawText(g, NameFor(state), Font, text, active ? TimelineWindow.Accent : Color.FromArgb(49, 52, 54),
                    TextFormatFlags.EndEllipsis | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                using (var border = new Pen(active ? TimelineWindow.Accent : Color.FromArgb(213, 214, 215), active ? 2f : 1f))
                    g.DrawRectangle(border, r.X, r.Y, r.Width - 1, r.Height - 1);
            }
        }
        protected override AccessibleObject CreateAccessibilityInstance() { return new StateListAccessible(this); }
        private sealed class StateListAccessible : ControlAccessibleObject
        {
            private readonly Filmstrip list;
            internal StateListAccessible(Filmstrip list) : base(list) { this.list = list; }
            public override int GetChildCount() { return Math.Max(0, list.host.LastClick + 2); }
            public override AccessibleObject GetChild(int i)
            {
                return i >= 0 && i < GetChildCount() ? new StateAccessible(list, this, i) : null;
            }
        }
        private sealed class StateAccessible : AccessibleObject
        {
            private readonly Filmstrip list; private readonly AccessibleObject parent; private readonly int slot;
            internal StateAccessible(Filmstrip s, AccessibleObject p, int i) { list = s; parent = p; slot = i; }
            public override AccessibleObject Parent { get { return parent; } }
            public override string Name { get { return NameFor(slot - 1); } set { } }
            public override string DefaultAction { get { return "Select state"; } }
            public override AccessibleRole Role { get { return AccessibleRole.ListItem; } }
            public override Rectangle Bounds { get { return list.RectangleToScreen(Rectangle.Intersect(list.ClientRectangle, list.SlotBounds(slot))); } }
            public override AccessibleStates State
            {
                get { return AccessibleStates.Selectable | (slot == list.host.State + 1 ? AccessibleStates.Selected : 0) |
                    (!list.ClientRectangle.IntersectsWith(list.SlotBounds(slot)) ? AccessibleStates.Offscreen : 0); }
            }
            public override void DoDefaultAction() { if (list.Enabled && !list.host.Busy) list.host.ShowState(slot - 1); }
        }
    }

    internal sealed class TimelineWindow : IDisposable
    {
        internal static readonly Color Accent = Color.FromArgb(164, 61, 32);
        internal static readonly Color Tint = Color.FromArgb(252, 238, 232);
        private enum SizeMode { Filmstrip, Compact, Corner }
        private sealed class OwnerRef : IWin32Window { public IntPtr Handle { get; set; } }
        private readonly OwnerRef owner = new OwnerRef();
        private readonly TimelineHost host;
        private readonly ToolWindow bar = new ToolWindow();
        private readonly StateSurface canvas;
        private readonly Filmstrip strip;
        private readonly Timer timer = new Timer { Interval = 150 };
        private readonly Artwork art = new Artwork();
        private readonly ToolTip tips = new ToolTip { ShowAlways = true };
        private readonly Font normalFont = new Font("Segoe UI", 9f);
        private readonly System.Windows.Forms.Label title, status;
        private readonly Button back, forward, master, add, modeButton, options, close, place, animate, remove, pageLeft, pageRight;
        private readonly TrackBar scrub;
        private SizeMode mode;
        private bool hasMenu, placing, placedDown, closing, disposed, syncing;
        private int priorState = int.MinValue;
        private TimelineScene priorScene;
        private float scale = 1;
        private string localNotice;
        private readonly Color hairline = Color.FromArgb(205, 209, 211);

        internal TimelineWindow(TimelineHost host)
        {
            this.host = host;
            canvas = new StateSurface(host, art); canvas.SelectionChanged = RefreshControls;
            canvas.ObjectMenu = at => OpenMenu(AnimationAndDelete(), at);
            bar.Text = "PPTimeline"; bar.AccessibleName = bar.Text;
            bar.Font = normalFont; bar.Padding = Padding.Empty; bar.BackColor = Color.FromArgb(250, 249, 248);
            bar.RawInput += RawPlacement;
            bar.Paint += (sender, e) => { using (var pen = new Pen(hairline)) e.Graphics.DrawRectangle(pen, 0, 0, bar.ClientSize.Width - 1, bar.ClientSize.Height - 1); };
            title = Label("Timeline", "Current timeline state"); title.ForeColor = Accent;
            status = Label("", "Timeline status"); status.ForeColor = Color.FromArgb(68, 67, 66);
            back = Button("‹", "Previous state", () => Go(host.State - 1));
            forward = Button("›", "Next state", () => Go(host.State + 1));
            master = Button("Master", "Return to the ordinary PowerPoint editor", () => Go(-1));
            add = Button("+ State", "Add a click after the last state", () => { EndPlacement(); host.Append(); });
            modeButton = Button("View", "Choose timeline size", () => {
                var menu = NewMenu(); ModeChoice(menu, "Filmstrip", SizeMode.Filmstrip); ModeChoice(menu, "Scrubber", SizeMode.Compact); ModeChoice(menu, "Corner counter", SizeMode.Corner);
                OpenMenu(menu, Anchor(modeButton));
            });
            options = Button("Tools", "Animation defaults and timeline actions", () => OpenMenu(Tools(), Anchor(options)));
            close = Button("×", "Close timeline", Close);
            place = Button("Place", "Place one object with a PowerPoint drawing tool", TogglePlacement);
            animate = Button("Animate…", "Choose an animation for the selected object", () => AnimationForSelection());
            remove = Button("Delete here", "Add an exit at the selected click", () => DeleteSelection());
            pageLeft = Button("‹", "Scroll thumbnails left", () => strip.Page(-1));
            pageRight = Button("›", "Scroll thumbnails right", () => strip.Page(1));
            strip = new Filmstrip(host, art) { BackColor = bar.BackColor, Font = normalFont };
            bar.Controls.Add(strip);
            scrub = new TrackBar { TickStyle = TickStyle.None, Minimum = 0, Maximum = 1, AutoSize = false, TabStop = false, AccessibleName = "Select a click state" };
            // Scrubbing is a local gesture. Read/render the chosen frame once on release.
            scrub.Scroll += (s, e) => { if (!syncing) title.Text = StateName(scrub.Value); };
            scrub.MouseUp += (s, e) => { if (e.Button == MouseButtons.Left && !host.Busy) Go(scrub.Value); };
            scrub.KeyUp += (s, e) => { if (!host.Busy && !scrub.Capture) Go(scrub.Value); };
            bar.Controls.Add(scrub);
            host.Changed += Sync;
            timer.Tick += Tick; timer.Start();
        }
        private void Tick(object sender, EventArgs e)
        {
            if (disposed || closing || hasMenu || host.Busy || canvas.Committing) return;
            if (canvas.Dragging) {
                if (WindowInput.EscapeDown) canvas.Cancel();
                else canvas.ObservePrimaryButton(WindowInput.PrimaryButtonDown);
                return;
            }
            if (placing && WindowInput.EscapeDown) { EndPlacement(); Sync(); }
            if (placedDown) return;
            if (!scrub.Capture) host.Poll();
            if (host.Ended) { timer.Stop(); canvas.Hide(); bar.Hide(); Application.ExitThread(); return; }
            Sync();
        }
        private static string StateName(int index) { return index < 0 ? "Master" : index == 0 ? "Start" : "Click " + index; }
        private System.Windows.Forms.Label Label(string text, string help)
        {
            var label = new System.Windows.Forms.Label { Text = text, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft,
                AccessibleName = help, AutoSize = false, BackColor = Color.Transparent };
            bar.Controls.Add(label); return label;
        }
        private Button Button(string text, string help, Action action)
        {
            var b = new PaletteButton { Text = text, FlatStyle = FlatStyle.Flat, BackColor = Color.White, AccessibleName = help, TabStop = false,
                Margin = Padding.Empty, Padding = Padding.Empty, UseVisualStyleBackColor = false, AutoEllipsis = true, Font = normalFont };
            b.FlatAppearance.BorderColor = hairline; b.FlatAppearance.MouseOverBackColor = Tint;
            tips.SetToolTip(b, help); b.Click += (s, e) => { if (!disposed && !closing && !host.Busy) action(); };
            bar.Controls.Add(b); return b;
        }
        private void Go(int index)
        {
            if (index < -1 || index > host.LastClick || host.Busy) return;
            EndPlacement(); canvas.Cancel(); localNotice = null; host.ShowState(index);
        }
        private void RawPlacement(IntPtr input)
        {
            if (!placing) return;
            int flags = WindowInput.PlacementSignal(input);
            if ((flags & 1) != 0 && host.Viewport.Contains(WindowInput.MessagePoint)) placedDown = true;
            if (flags == WindowInput.CancelPlacement || (placedDown && (flags & 2) != 0))
            {
                EndPlacement();
                bar.BeginInvoke(new Action(() => { if (!disposed) { host.Poll(); Sync(); } }));
            }
        }
        private void TogglePlacement()
        {
            if (placing) EndPlacement();
            else if (host.CanDraw && !host.Busy)
            {
                if (!WindowInput.WatchPlacement(bar.Handle, true)) localNotice = "Windows could not start placement. Choose Master to draw.";
                else { localNotice = null; placing = true; placedDown = false; canvas.Hide(); }
            }
            Sync();
        }
        private void EndPlacement()
        {
            if (!placing) return;
            WindowInput.WatchPlacement(IntPtr.Zero, false); placing = false; placedDown = false;
        }
        private void Close()
        {
            closing = true; EndPlacement(); canvas.Cancel();
            try
            {
                if (host.CloseTimeline()) { timer.Stop(); canvas.Hide(); bar.Hide(); Application.ExitThread(); }
                else { closing = false; Sync(); }
            }
            catch { closing = false; throw; }
        }
        private int Px(int value) { return (int)Math.Round(value * scale); }
        private void At(Control c, int x, int y, int w, int h)
        {
            c.SetBounds(Px(x), Px(y), Px(w), Px(h)); c.Visible = true;
        }
        private void LayoutBar(Rectangle available)
        {
            var effective = mode; int availableDip = (int)(available.Width / scale);
            if (availableDip < 460 && mode == SizeMode.Filmstrip) effective = SizeMode.Compact;
            if (availableDip < 360) effective = SizeMode.Corner;
            int width = Math.Min(Math.Max(0, availableDip - 12), effective == SizeMode.Filmstrip ? 730 : effective == SizeMode.Compact ? 460 : 297);
            int height = effective == SizeMode.Filmstrip ? 144 : 72;
            bool showNote = placing || host.NativeEditing || !string.IsNullOrEmpty(localNotice) || !string.IsNullOrEmpty(host.Notice) ||
                (host.Scene != null && host.Scene.Notices.ContainsKey(host.State));
            if (effective != SizeMode.Filmstrip && !showNote) height = 42;
            bool wrapCorner = effective == SizeMode.Corner && width < 270;
            if (wrapCorner) height += 31;
            int xPos = effective == SizeMode.Corner ? available.Right - Px(width + 6) : available.Left + (available.Width - Px(width)) / 2;
            var rect = new Rectangle(xPos, available.Bottom - Px(height + 5), Px(width), Px(height));
            bool firstLayout = bar.Bounds != rect || layoutKind != effective || lastWidth != width || lastScale != scale || showNoticeRow != showNote;
            if (!firstLayout) return;
            bar.SuspendLayout();
            try
            {
                bar.Bounds = rect;
                foreach (Control c in bar.Controls) c.Visible = false;
                add.Text = effective == SizeMode.Filmstrip ? "+ State" : "+";
                if (effective == SizeMode.Filmstrip)
                {
                    At(title, 10, 6, width - 314, 26);
                    At(add, width - 269, 6, 77, 26); At(options, width - 187, 6, 64, 26);
                    At(modeButton, width - 118, 6, 70, 26); At(close, width - 40, 6, 30, 26);
                    At(pageLeft, 6, 38, 23, 63); At(strip, 33, 38, width - 66, 63); At(pageRight, width - 29, 38, 23, 63);
                    At(place, 8, 108, 58, 27); At(animate, 70, 108, 77, 27); At(remove, 151, 108, 85, 27);
                    At(status, 244, 104, width - 252, 35);
                }
                else if (effective == SizeMode.Compact)
                {
                    At(master, 6, 7, 60, 27); At(title, 72, 7, 57, 27); At(scrub, 130, 7, width - 299, 30);
                    At(add, width - 163, 7, 29, 27);
                    At(options, width - 131, 7, 47, 27); At(modeButton, width - 81, 7, 44, 27); At(close, width - 35, 7, 28, 27);
                    if (showNote) At(status, 8, 39, width - 16, 28);
                }
                else
                {
                    int arrow = wrapCorner ? width - 66 : width - 183;
                    int toolsY = wrapCorner ? 38 : 7;
                    At(back, 5, 7, 26, 27); At(title, 35, 7, arrow - 39, 27);
                    At(forward, arrow, 7, 26, 27); At(add, arrow + 29, 7, 29, 27);
                    At(options, width - 122, toolsY, 44, 27);
                    At(modeButton, width - 75, toolsY, 41, 27); At(close, width - 31, toolsY, 26, 27);
                    if (showNote) At(status, 8, toolsY + 32, width - 16, 28);
                }
                strip.Reveal(scale);
            }
            finally { bar.ResumeLayout(); }
            layoutKind = effective; lastWidth = width; lastScale = scale; showNoticeRow = showNote;
        }
        private SizeMode layoutKind;
        private int lastWidth;
        private float lastScale;
        private bool showNoticeRow;
        private void Sync()
        {
            if (disposed || closing || syncing) return;
            syncing = true;
            try
            {
                if (!host.Visible || host.Owner == IntPtr.Zero)
                {
                    EndPlacement(); canvas.Cancel(); canvas.Hide(); bar.Hide(); return;
                }
                bool newOwner = owner.Handle != host.Owner;
                if (newOwner)
                {
                    EndPlacement(); canvas.ClearSelection(); canvas.Hide(); bar.Hide(); owner.Handle = host.Owner;
                    scale = WindowInput.Scale(owner.Handle); priorState = int.MinValue; lastWidth = 0;
                }
                bool changeState = priorState != host.State;
                bool newScene = !ReferenceEquals(host.Scene, priorScene);
                if (changeState) { EndPlacement(); canvas.ClearSelection(); localNotice = null; }
                if (newScene) { if (canvas.Dragging) canvas.Cancel(); art.Use(host.Scene); }
                priorScene = host.Scene; priorState = host.State;
                if (host.NativeEditing || host.State < 0) EndPlacement();
                scale = WindowInput.Scale(owner.Handle);
                var available = Rectangle.Intersect(host.WindowBounds, Screen.FromHandle(owner.Handle).WorkingArea);
                if (available.Width < Px(192) || available.Height < Px(80)) { canvas.Hide(); bar.Hide(); return; }
                LayoutBar(available);
                var clip = Rectangle.Intersect(host.Paper, host.Viewport);
                bool paint = host.CanDraw && !placing && clip.Width > 0 && clip.Height > 0;
                bool wasCanvas = canvas.Visible;
                if (paint)
                {
                    canvas.SetPaper(host.Paper, clip);
                    if (!wasCanvas) canvas.Show(owner);
                    if (changeState || newScene || !wasCanvas) canvas.Invalidate();
                }
                else canvas.Hide();
                if (!bar.Visible) bar.Show(owner);
                if (paint && !wasCanvas) WindowInput.Front(bar);
                if (newScene || changeState) strip.Reveal(scale);
                RefreshControls();
            }
            finally { syncing = false; }
        }
        private void RefreshControls()
        {
            if (disposed) return;
            string state = StateName(host.State);
            title.Text = layoutKind == SizeMode.Filmstrip ? "Timeline   ·   " + state : state;
            back.Enabled = !host.Busy && host.State > -1; forward.Enabled = !host.Busy && host.State < host.LastClick;
            master.Enabled = !host.Busy && host.State != -1; add.Enabled = !host.Busy; scrub.Enabled = !host.Busy;
            scrub.Maximum = Math.Max(1, host.LastClick);
            if (!scrub.Capture) scrub.Value = Math.Min(scrub.Maximum, Math.Max(0, host.State));
            place.Enabled = host.CanDraw && !host.Busy; place.Text = placing ? "Cancel" : "Place";
            animate.Enabled = host.CanDraw && !host.Busy; remove.Enabled = animate.Enabled && host.State > 0;
            place.BackColor = placing ? Tint : Color.White;
            string notice;
            if (placing) notice = "Choose a drawing tool, then draw on the slide. Esc cancels.";
            else if (!string.IsNullOrEmpty(host.Notice)) notice = host.Notice;
            else if (!string.IsNullOrEmpty(localNotice)) notice = localNotice;
            else if (host.NativeEditing) notice = "PowerPoint edit · " + state + ". Finish typing to resume dragging.";
            else if (host.Scene != null && host.Scene.Notices.TryGetValue(host.State, out notice)) { }
            else if (host.State < 0) notice = "Edit the original slide in PowerPoint.";
            else if (canvas.Selected != null) notice = canvas.Selected.Name + (canvas.Selected.Movable ? " selected" : " is view-only here");
            else notice = "Drag a visible object at this state.";
            if (status.Text != notice) { status.Text = notice; tips.SetToolTip(status, notice); }
            strip.Enabled = !host.Busy; options.Enabled = !host.Busy;
        }
        private Point Anchor(Control c) { var anchor = c.Visible ? c : options; return anchor.PointToScreen(new Point(0, anchor.Height)); }
        private static ContextMenuStrip NewMenu() { return new ContextMenuStrip { ShowImageMargin = false, ShowCheckMargin = true }; }
        private static ToolStripMenuItem Command(ToolStripItemCollection items, string text, Action run, bool enabled = true, bool check = false)
        {
            var command = new ToolStripMenuItem(text) { Enabled = enabled, Checked = check };
            command.Click += (s, e) => run(); items.Add(command); return command;
        }
        private static ToolStripMenuItem Sub(ToolStripItemCollection items, string text)
        {
            var sub = new ToolStripMenuItem(text); items.Add(sub); return sub;
        }
        private void OpenMenu(ContextMenuStrip menu, Point at)
        {
            if (menu == null || disposed) return;
            if (activeMenu != null) activeMenu.Close();
            activeMenu = menu; hasMenu = true;
            menu.Closed += (s, e) => {
                if (ReferenceEquals(activeMenu, menu)) { activeMenu = null; hasMenu = false; }
                // A ToolStrip's click handler may open the next menu during close.
                if (!disposed && bar.IsHandleCreated) bar.BeginInvoke(new Action(menu.Dispose));
            };
            menu.Show(at);
        }
        private ContextMenuStrip activeMenu;
        private void ModeChoice(ContextMenuStrip menu, string name, SizeMode value)
        {
            Command(menu.Items, name, () => { mode = value; lastWidth = 0; Sync(); }, true, mode == value);
        }
        private List<TimelineItem> Eligible()
        {
            List<TimelineItem> all;
            if (!host.CanDraw || host.Scene == null || !host.Scene.States.TryGetValue(host.State, out all)) return new List<TimelineItem>();
            return all.Where(i => i.Movable).OrderByDescending(i => i.Z).ToList();
        }
        private void Choose(ToolStripItemCollection menu, Action<TimelineItem> action)
        {
            var scene = host.Scene; int state = host.State;
            var candidates = Eligible();
            foreach (var item in candidates)
            {
                var chosen = item;
                Command(menu, item.Name.Replace("&", "&&") + "   ·   " + item.Id, () => {
                    if (host.State != state || !ReferenceEquals(host.Scene, scene)) return;
                    canvas.SelectItem(chosen); action(chosen);
                });
            }
            if (candidates.Count == 0) menu.Add(new ToolStripMenuItem("No movable objects at this click") { Enabled = false });
        }
        private void AnimationForSelection()
        {
            if (canvas.Selected != null && canvas.Selected.Movable) OpenMenu(Animations(canvas.Selected), Anchor(animate));
            else
            {
                var choose = NewMenu();
                Choose(choose.Items, item => bar.BeginInvoke(new Action(() => OpenMenu(Animations(item), Anchor(animate)))));
                OpenMenu(choose, Anchor(animate));
            }
        }
        private void DeleteSelection()
        {
            var selected = canvas.Selected;
            if (selected != null && selected.Movable) host.Author(selected, "hide", host.Exit);
            else
            {
                var choose = NewMenu(); Choose(choose.Items, item => host.Author(item, "hide", host.Exit)); OpenMenu(choose, Anchor(remove));
            }
        }
        private static string VisibilityName(int id, bool exit)
        {
            if (id == 1) return exit ? "Disappear" : "Appear";
            return Visibility[id - 1] + (id == 2 || id == 7 || id == 12 ? (exit ? " Out" : " In") : "");
        }
        private static void Presets(ToolStripItemCollection menu, string[] labels, int firstId, bool exit, Action<int> action, int current = 0)
        {
            for (int i = 0; i < labels.Length; i++)
            {
                int id = firstId + i;
                if (exit && id == 52) continue;
                string name = ReferenceEquals(labels, Visibility) ? VisibilityName(id, exit) : labels[i];
                Command(menu, name, () => action(id), true, current == id);
            }
        }
        private void AnimationItems(ToolStripItemCollection menu, TimelineItem item)
        {
            var captured = host.Scene; int state = host.State;
            Action<string, int> author = (kind, id) => {
                if (host.State == state && ReferenceEquals(captured, host.Scene) && host.CanDraw) host.Author(item, kind, id);
            };
            Presets(Sub(menu, "Entrance · Click " + TimelineScene.AnimationClick("entrance", state)).DropDownItems, Visibility, 1, false, id => author("entrance", id));
            Presets(Sub(menu, "Emphasis · Click " + TimelineScene.AnimationClick("effect", state)).DropDownItems, Emphasis, 54, false, id => author("effect", id));
            Presets(Sub(menu, "Motion path · Click " + TimelineScene.AnimationClick("effect", state)).DropDownItems, Paths, 86, false, id => author("effect", id));
            Presets(Sub(menu, "Exit · Click " + TimelineScene.AnimationClick("exit", state)).DropDownItems, Visibility, 1, true, id => author("exit", id));
        }
        private ContextMenuStrip Animations(TimelineItem item)
        {
            var menu = NewMenu(); menu.Items.Add(new ToolStripMenuItem(item.Name.Replace("&", "&&")) { Enabled = false });
            AnimationItems(menu.Items, item); return menu;
        }
        private ContextMenuStrip AnimationAndDelete()
        {
            var menu = NewMenu(); var item = canvas.Selected;
            if (item != null)
            {
                menu.Items.Add(new ToolStripMenuItem(item.Name.Replace("&", "&&")) { Enabled = false });
                if (item.Movable)
                {
                    AnimationItems(Sub(menu.Items, "Add animation").DropDownItems, item);
                    Command(menu.Items, "Delete here", () => host.Author(item, "hide", host.Exit), host.State > 0);
                }
            }
            return menu;
        }
        private ContextMenuStrip Tools()
        {
            var menu = NewMenu();
            Command(menu.Items, "Master", () => Go(-1), host.State != -1);
            Command(menu.Items, "Add state", () => host.Append());
            if (host.State >= 0)
            {
                Command(menu.Items, placing ? "Cancel placement" : "Place PowerPoint drawing tool", TogglePlacement, host.CanDraw || placing, placing);
                var objects = Sub(menu.Items, "Select object"); Choose(objects.DropDownItems, i => host.Select(i));
                Command(menu.Items, "Add animation…", () => bar.BeginInvoke(new Action(AnimationForSelection)), host.CanDraw);
                Command(menu.Items, "Delete here…", () => bar.BeginInvoke(new Action(DeleteSelection)), host.CanDraw && host.State > 0);
            }
            menu.Items.Add(new ToolStripSeparator());
            var drag = Sub(menu.Items, "Default move");
            Command(drag.DropDownItems, "Animated path", () => host.SetDefaults(false, host.Entrance, host.Exit), true, !host.Teleport);
            Command(drag.DropDownItems, "Sudden teleport", () => host.SetDefaults(true, host.Entrance, host.Exit), true, host.Teleport);
            Presets(Sub(menu.Items, "Default entrance").DropDownItems, Visibility, 1, false, id => host.SetDefaults(host.Teleport, id, host.Exit), host.Entrance);
            Presets(Sub(menu.Items, "Default exit").DropDownItems, Visibility, 1, true, id => host.SetDefaults(host.Teleport, host.Entrance, id), host.Exit);
            return menu;
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true; timer.Stop(); timer.Dispose(); host.Changed -= Sync;
            EndPlacement(); if (activeMenu != null) activeMenu.Dispose();
            canvas.Dispose(); bar.Dispose(); tips.Dispose(); normalFont.Dispose(); art.Dispose();
        }

        private static readonly string[] Visibility = {
            "Appear", "Fly", "Blinds", "Box", "Checkerboard", "Circle", "Crawl", "Diamond",
            "Dissolve", "Fade", "Flash Once", "Peek", "Plus", "Random Bars", "Spiral", "Split",
            "Stretch", "Strips", "Swivel", "Wedge", "Wheel", "Wipe", "Zoom", "Random Effects",
            "Boomerang", "Bounce", "Color Reveal", "Credits", "Ease", "Float", "Grow and Turn",
            "Light Speed", "Pinwheel", "Rise Up", "Swish", "Thin Line", "Unfold", "Whip",
            "Ascend", "Center Revolve", "Faded Swivel", "Descend", "Sling", "Spinner",
            "Stretchy", "Zip", "Arc", "Faded Zoom", "Glide", "Expand", "Flip", "Shimmer", "Fold"
        };

        private static readonly string[] Emphasis = {
            "Change Fill Color", "Change Font", "Change Font Color", "Change Font Size",
            "Change Font Style", "Grow/Shrink", "Change Line Color", "Spin", "Transparency",
            "Bold Flash", "Blast", "Bold Reveal", "Brush on Color", "Brush on Underline",
            "Color Blend", "Color Wave", "Complementary Color", "Complementary Color 2",
            "Contrasting Color", "Darken", "Desaturate", "Flash Bulb", "Flicker",
            "Grow with Color", "Lighten", "Style Emphasis", "Teeter", "Vertical Grow", "Wave"
        };

        private static readonly string[] Paths = {
            "Circle", "Right Triangle", "Diamond", "Hexagon", "Five-Point Star", "Crescent Moon",
            "Square", "Trapezoid", "Heart", "Octagon", "Six-Point Star", "Football", "Equilateral Triangle",
            "Parallelogram", "Pentagon", "Four-Point Star", "Eight-Point Star", "Teardrop",
            "Pointy Star", "Curved Square", "Curved X", "Vertical Figure Eight", "Curvy Star",
            "Loop de Loop", "Buzz Saw", "Horizontal Figure Eight", "Peanut", "Figure Eight Four",
            "Neutron", "Swoosh", "Bean", "Plus", "Inverted Triangle", "Inverted Square", "Left",
            "Turn Right", "Arc Down", "Zigzag", "S-Curve 2", "Sine Wave", "Bounce Left", "Down",
            "Turn Up", "Arc Up", "Heartbeat", "Spiral Right", "Wave", "Curvy Left", "Diagonal Down Right",
            "Turn Down", "Arc Left", "Funnel", "Spring", "Bounce Right", "Spiral Left", "Diagonal Up Right",
            "Turn Up Right", "Arc Right", "S-Curve 1", "Decaying Wave", "Curvy Right", "Stairs Down", "Up", "Right"
        };
    }
}
