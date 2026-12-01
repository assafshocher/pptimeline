using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace PPTimeline
{
    internal sealed class TimelineHost : IDisposable
    {
        readonly PowerPointConnection office;
        bool watching, live, inCall, closed;
        string slideKey, revision;
        int displayedShapes = -1;
        DateTime nextPoll, nextOutline;
        public event Action Changed;
        public int State { get; private set; }
        public int LastClick { get; private set; }
        public bool Visible { get; private set; }
        public bool NativeEditing { get; private set; }
        public bool Busy { get; private set; }
        public bool Teleport { get; private set; }
        public int Entrance { get; private set; }
        public int Exit { get; private set; }
        public string Notice { get; private set; }
        public TimelineScene Scene { get; private set; }
        public IntPtr Owner { get; private set; }
        public Rectangle Paper { get; private set; }
        public Rectangle Viewport { get; private set; }
        public Rectangle WindowBounds { get; private set; }
        internal uint PowerPointProcessId { get { return office.ProcessId; } }
        public bool Ended { get { return closed; } }
        public bool CanDraw { get { return Visible && State >= 0 && !NativeEditing && Scene != null; } }

        public TimelineHost()
        {
            State = -1; Notice = ""; Entrance = 1; Exit = 1;
            // The original preference location also serves upgraded Cueweave users.
            using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Cueweave")) {
                if (k != null) {
                    Teleport = object.Equals(k.GetValue("Movement"), "teleport");
                    Entrance = ReadPreset(k.GetValue("Entrance"), false);
                    Exit = ReadPreset(k.GetValue("Exit"), true);
                }
            }
            office = new PowerPointConnection();
        }

        static int ReadPreset(object value, bool exit)
        {
            int n;
            return int.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), out n) &&
                n >= 1 && n <= 53 && (!exit || n != 52) ? n : 1;
        }

        string Read(string name)
        {
            string path = Path.Combine(office.Folder, name);
            return File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8).TrimEnd('\r', '\n') : "";
        }
        bool Has(string name) { return File.Exists(Path.Combine(office.Folder, name)); }
        void Request(params string[] fields)
        {
            File.WriteAllText(Path.Combine(office.Folder, "request.tsv"), string.Join("\t", fields), new UTF8Encoding(false));
        }
        void Require(string macro, params string[] args)
        {
            if (office.Call(macro, args) == 1) return;
            string status = Read("status.txt");
            if (status.StartsWith("ERROR\t", StringComparison.Ordinal)) status = status.Substring(6);
            if (status == "" || status == "OK" || status == "NOCHANGE") status = "PowerPoint could not complete " + macro + ".";
            throw new InvalidOperationException(status);
        }
        void ChangedNow() { var changed = Changed; if (changed != null) changed(); }
        static string N(int value) { return value.ToString(CultureInfo.InvariantCulture); }
        static string N(float value) { return value.ToString("0.#####", CultureInfo.InvariantCulture); }

        SlideGeometry Geometry(bool forStateSelection = false)
        {
            int result = office.Call(forStateSelection ? "TLStateStatus" : "TLStatus");
            return result == 1 ? SlideGeometry.Read(Read("geometry.tsv")) : null;
        }
        StepInfo ReadSteps() { return StepInfo.Read(Read("live-steps.tsv")); }
        void UpdateOutline()
        {
            Require("TLLiveSteps");
            live = true;
            nextOutline = DateTime.UtcNow.AddSeconds(3);
        }

        void Finish()
        {
            if (!watching) return;
            Require("TLFinishInsert");
            watching = false;
        }

        void Master()
        {
            State = -1; Scene = null; revision = null; displayedShapes = -1; NativeEditing = false;
        }

        void Position(IntPtr owner, SlideGeometry geometry)
        {
            Owner = owner;
            WindowBounds = NativeWindowInfo.Bounds(owner);
            Paper = geometry.Paper;
            Viewport = NativeWindowInfo.SlideViewport(owner, Paper);
            if (Viewport.IsEmpty && WindowBounds.Contains(Paper) && office.ZoomToFit()) Viewport = Paper;
            if (Viewport.Width < 20 || Viewport.Height < 16) Viewport = Rectangle.Empty;
        }

        string TakeNotice()
        {
            string path = Path.Combine(office.Folder, "animation-notice.txt");
            string message = Read("animation-notice.txt");
            if (message.Length > 0) File.Delete(path);
            return message;
        }

        // Poll from the WinForms STA. Suspend on foreground changes immediately;
        // read the actual editor only on the slower interval and outside a gesture.
        public void Poll()
        {
            if (closed || inCall) return;
            if (office.Exited) { closed = true; Visible = false; ChangedNow(); return; }
            bool wasVisible = Visible, wasEditing = NativeEditing;
            int priorState = State, priorCount = LastClick;
            string priorNotice = Notice;
            IntPtr oldOwner = Owner;
            var oldPaper = Paper; var oldBounds = WindowBounds; var oldViewport = Viewport; var oldScene = Scene;
            inCall = true;
            try {
                if (!NativeWindowInfo.SameForegroundProcess(office.ProcessId)) { Visible = false; return; }
                // A modal dialog in an otherwise active PowerPoint process can
                // reject or block automation. Keep the canvas out of its way.
                if (Owner != IntPtr.Zero && !NativeWindowInfo.CanShow(Owner)) {
                    Visible = false;
                    if ((NativeWindowInfo.IsWindow(Owner) && !NativeWindowInfo.IsWindowEnabled(Owner)) ||
                        NativeWindowInfo.Root(NativeWindowInfo.Foreground) == Owner ||
                        NativeWindowInfo.Pid(NativeWindowInfo.Foreground) != office.ProcessId) return;
                }
                if (DateTime.UtcNow < nextPoll) return;
                if ((NativeWindowInfo.GetAsyncKeyState(1) & 0x8000) != 0) return;
                nextPoll = DateTime.UtcNow.AddMilliseconds(550);
                IntPtr editor = office.EditorWindow();
                if (NativeWindowInfo.Pid(editor) != office.ProcessId || !NativeWindowInfo.CanShow(editor)) {
                    Visible = false;
                    return;
                }
                if (Owner == IntPtr.Zero) { Owner = editor; WindowBounds = NativeWindowInfo.Bounds(editor); }
                int status = office.Call("TLStatus");
                if (status == -1) {
                    // The thumbnail pane can supply the slide and its clicks even
                    // when PowerPoint cannot yet supply slide-canvas coordinates.
                    Finish();
                    Master();
                    Paper = Viewport = Rectangle.Empty;
                    Owner = editor;
                    WindowBounds = NativeWindowInfo.Bounds(editor);
                    UpdateOutline();
                    var outline = ReadSteps();
                    Visible = outline != null;
                    slideKey = outline?.Key;
                    LastClick = outline?.Last ?? 0;
                    Notice = outline?.Reason ?? "";
                    nextPoll = DateTime.UtcNow.AddSeconds(2);
                    return;
                }
                var geo = status == 1 ? SlideGeometry.Read(Read("geometry.tsv")) : null;
                if (geo == null) {
                    string context = Read("geometry.tsv");
                    if (context == "SHOW" || context == "SUSPEND" || context.StartsWith("IDLE", StringComparison.Ordinal)) {
                        Visible = false; return;
                    }
                    throw new InvalidOperationException("PowerPoint could not confirm the current slide. Choose a state again when it is ready.");
                }
                bool newSlide = slideKey != geo.Key || Owner != editor;
                if (newSlide || Has("insert-navigated")) {
                    Finish();
                    Master();
                    slideKey = geo.Key;
                    Notice = "";
                    if (Has("insert-navigated")) File.Delete(Path.Combine(office.Folder, "insert-navigated"));
                }
                Position(editor, geo);
                Visible = true;
                var steps = ReadSteps();
                if (!live || newSlide || steps == null || steps.Key != geo.Key || Has("metadata-pending") ||
                    DateTime.UtcNow >= nextOutline || steps.EffectCount != office.EffectCount()) {
                    UpdateOutline();
                    steps = ReadSteps();
                }
                if (steps == null || steps.Key != geo.Key) throw new InvalidOperationException("PowerPoint changed slides during the refresh. Choose a state again.");
                LastClick = steps.Last;
                if (steps.Reason != "") {
                    Finish(); Master(); Notice = steps.Reason;
                    return;
                }
                if (State < 0) {
                    if (watching) Finish();
                    if (priorCount != LastClick || newSlide) Notice = "";
                    return;
                }
                if (Viewport.IsEmpty) { Finish(); Master(); Notice = FitMessage; return; }
                if (steps.Watch < 0) {
                    Finish(); Master(); Notice = "The selected click changed. Choose it again in the timeline.";
                    return;
                }
                if (Has("insert-native-caret")) office.Call("TLCheckNativeText");
                string mode = Read("insert-native-edit");
                NativeEditing = mode == "text" || mode == "1";
                if (NativeEditing) return;
                if (mode == "shape" || Has("insert-native-settled") || steps.Watch != State ||
                    steps.Revision != revision || displayedShapes != geo.ShapeCount) {
                    int result = office.Call("TLRestorePreview");
                    if (result < 0) throw new InvalidOperationException(Read("status.txt"));
                    if (result == 1) {
                        var refreshed = TimelineScene.Load(office.Folder);
                        Accept(refreshed, -1, geo.Key);
                    }
                }
                string message = TakeNotice();
                if (message.Length > 0) Notice = message;
            } catch (Exception ex) {
                // Without current ownership and coordinates the overlay cannot be
                // trusted as an editing surface. Recheck before displaying it again.
                Master();
                LastClick = 0;
                Paper = Rectangle.Empty; Viewport = Rectangle.Empty;
                WindowBounds = NativeWindowInfo.Bounds(Owner);
                Visible = Owner != IntPtr.Zero && NativeWindowInfo.CanShow(Owner);
                Notice = Explain(ex);
                nextPoll = DateTime.UtcNow.AddSeconds(2);
            } finally {
                inCall = false;
                if (wasVisible != Visible || wasEditing != NativeEditing || priorState != State || priorCount != LastClick ||
                    priorNotice != Notice || oldOwner != Owner || oldPaper != Paper || oldBounds != WindowBounds ||
                    oldViewport != Viewport || oldScene != Scene) ChangedNow();
            }
        }

        const string FitMessage = "Choose Fit to Window in PowerPoint, then select a timeline state.";
        void VerifyActive(bool requireCanvas, bool forStateSelection = false)
        {
            if (!Visible || !NativeWindowInfo.CanShow(Owner) || office.EditorWindow() != Owner)
                throw new InvalidOperationException("Return to the PowerPoint window where you started this edit.");
            var actual = Geometry(forStateSelection);
            if (actual == null && forStateSelection)
                throw new InvalidOperationException("Click inside the PowerPoint slide, then choose the timeline state again.");
            if (actual == null || actual.Key != slideKey)
                throw new InvalidOperationException("The active slide changed. Choose a state on the current slide.");
            if (forStateSelection) Position(Owner, actual);
            if (requireCanvas && (Viewport.IsEmpty || Paper != actual.Paper || WindowBounds != NativeWindowInfo.Bounds(Owner)))
                throw new InvalidOperationException("The slide moved or was zoomed. Repeat the drag at the current zoom.");
        }

        void Accept(TimelineScene scene, int requestedState, string expectedKey)
        {
            var geo = Geometry();
            var steps = ReadSteps();
            if (geo == null || geo.Key != expectedKey || steps == null || steps.Key != expectedKey ||
                steps.Last != scene.LastClick || steps.Watch < 0 || steps.Watch > scene.LastClick ||
                (requestedState >= 0 && steps.Watch != requestedState) || office.EditorWindow() != Owner)
                throw new InvalidOperationException("The slide or click changed while PowerPoint updated it.");
            Position(Owner, geo);
            if (Viewport.IsEmpty) throw new InvalidOperationException(FitMessage);
            Scene = scene; LastClick = scene.LastClick; State = steps.Watch;
            revision = steps.Revision; displayedShapes = geo.ShapeCount; NativeEditing = false;
        }

        void LoadState(int target)
        {
            Require("TLLoad");
            var fresh = TimelineScene.Load(office.Folder);
            if (target < 0 || target > fresh.LastClick)
                throw new InvalidOperationException("The requested click is no longer on this slide.");
            VerifyActive(false);
            Request(fresh.Token, N(target), N(Entrance));
            Require("TLBeginInsert");
            watching = true;
            Accept(fresh, target, slideKey);
        }

        bool Action(Action work, bool requireCanvas, bool recover, bool forStateSelection = false)
        {
            if (closed || inCall) return false;
            inCall = true; Busy = true;
            int previous = State;
            try {
                ChangedNow();
                VerifyActive(requireCanvas, forStateSelection);
                work();
                return true;
            } catch (Exception ex) {
                string message = Explain(ex);
                if (recover) {
                    try {
                        Finish();
                        VerifyActive(false);
                        if (previous >= 0) LoadState(previous); else Master();
                    } catch { Master(); }
                }
                Notice = message;
                return false;
            } finally { Busy = false; inCall = false; nextPoll = DateTime.MinValue; ChangedNow(); }
        }

        public void ShowState(int index)
        {
            Action(() => {
                Notice = "";
                if (index == -1) { Finish(); Master(); return; }
                if (index < 0 || index > LastClick) throw new ArgumentOutOfRangeException("index");
                if (Viewport.IsEmpty) throw new InvalidOperationException(FitMessage);
                if (watching && Scene != null && !NativeEditing) {
                    Request(Scene.Token, N(index), N(Entrance));
                    int result = office.Call("TLSelectCached");
                    if (result < 0) throw new InvalidOperationException(Read("status.txt"));
                    if (result == 1) { Accept(Scene, index, slideKey); return; }
                }
                Finish(); LoadState(index);
            }, false, true, forStateSelection: index >= 0);
        }

        public void Append()
        {
            Action(() => {
                Finish();
                Require("TLLoad");
                var scene = TimelineScene.Load(office.Folder);
                VerifyActive(false);
                Request(scene.Token);
                Require("TLAppendBridge");
                LoadState(scene.LastClick + 1);
                Notice = "";
            }, false, true, forStateSelection: true);
        }

        void RequireItem(TimelineItem item)
        {
            if (Scene == null || State < 0 || !watching || NativeEditing ||
                (item != null && !Scene.States[State].Contains(item)))
                throw new InvalidOperationException("The displayed object has changed. Select it again.");
        }

        public bool Move(TimelineItem item, PointF target)
        {
            return Action(() => {
                RequireItem(item);
                if (item == null || !item.Movable) throw new InvalidOperationException("This object is view-only at this click.");
                if (float.IsNaN(target.X) || float.IsNaN(target.Y) || float.IsInfinity(target.X) || float.IsInfinity(target.Y))
                    throw new InvalidOperationException("Invalid drag endpoint.");
                string token = Scene.Token;
                int frame = State;
                Finish();
                VerifyActive(true);
                Request(token, N(frame), N(item.Id), N(item.Bounds.X), N(item.Bounds.Y),
                    N(target.X), N(target.Y), Teleport ? "teleport" : "path");
                Require("TLCommit");
                LoadState(frame);
                var moved = Scene.States[frame].Find(o => o.Id == item.Id);
                if (moved == null || Math.Abs(moved.Bounds.X - target.X) > 0.05 || Math.Abs(moved.Bounds.Y - target.Y) > 0.05)
                    throw new InvalidOperationException("PowerPoint reported a different endpoint. The timeline shows its saved position.");
                Notice = "";
            }, true, true);
        }

        public void Select(TimelineItem item)
        {
            Action(() => {
                RequireItem(item);
                Require("TLSelectObject", Scene.Token, N(State), item == null ? "0" : N(item.Id));
            }, true, true);
        }

        public void Author(TimelineItem item, string kind, int preset)
        {
            Action(() => {
                RequireItem(item);
                if (item == null) throw new InvalidOperationException("Select an object at this click.");
                string token = Scene.Token;
                int frame = State;
                Finish(); VerifyActive(false);
                Request(token, N(frame), N(item.Id), kind, N(preset));
                Require("TLAuthorBridge");
                LoadState(TimelineScene.AnimationClick(kind, frame));
                Notice = "";
            }, false, true);
        }

        public void SetDefaults(bool teleport, int entrance, int exit)
        {
            Action(() => {
                if (ReadPreset(entrance, false) != entrance || ReadPreset(exit, true) != exit)
                    throw new ArgumentException("Choose a supported entrance and exit.");
                if (watching && entrance != Entrance) Require("TLUpdateEntrance", N(entrance));
                using (var k = Registry.CurrentUser.CreateSubKey(@"Software\Cueweave")) {
                    k.SetValue("Movement", teleport ? "teleport" : "path");
                    k.SetValue("Entrance", entrance); k.SetValue("Exit", exit);
                }
                Teleport = teleport; Entrance = entrance; Exit = exit;
            }, false, false);
        }

        static string Explain(Exception ex)
        {
            if (ex is COMException) return "PowerPoint could not complete the command. Finish any open dialog and try again. " + ex.Message;
            return ex.Message;
        }

        public bool CloseTimeline()
        {
            if (closed) return true;
            if (office.Exited) { closed = true; Visible = false; return true; }
            if (inCall) return false;
            inCall = true;
            try {
                Finish();
                if (live) Require("TLLiveStop");
                closed = true;
                Visible = false;
                return true;
            } catch (Exception ex) {
                Notice = Explain(ex);
                return false;
            } finally { inCall = false; ChangedNow(); }
        }

        public void Dispose()
        {
            if (!closed) CloseTimeline();
            office.Dispose();
            if (closed) {
                try { Directory.Delete(office.Folder, true); }
                catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }
    }
}
