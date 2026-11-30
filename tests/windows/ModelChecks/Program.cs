using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using PPTimeline;

static class Checks
{
    static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    static void Reject(Action read, string reason)
    {
        try { read(); }
        catch (InvalidDataException) { return; }
        throw new InvalidOperationException("Accepted " + reason);
    }

    static void Main()
    {
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
        string directory = Path.Combine(Path.GetTempPath(), "PPTimeline-ModelChecks-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            InstallChecks.Run(directory);
            string input = Path.Combine(directory, "scene.tsv");
            string header = "SCENE\t256-61AE31\t960\t540\t2\tDemo\t#FFFFFF";
            string row = "SHAPE\t1\t44\t50.125\t-3.2\t30\t48\t4\tBüro 🎞\t1";
            File.WriteAllText(input, string.Join("\r\n", new[] {
                header, row, "SHAPE\t1\t8\t58\t72\t90\t70\t1\tBack\t0", "NOTICE\t1\tFlattened fill.",
                "NOTICE\t1\tPowerPoint plays the full effect." }), new UTF8Encoding(false));
            byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jrQAAAABJRU5ErkJggg==");
            for (int state = 0; state <= 2; state++)
                File.WriteAllBytes(Path.Combine(directory, "state-" + state + ".png"), png);

            TimelineScene scene = TimelineScene.Load(directory);
            Check(scene.Token == "256-61AE31" && scene.LastClick == 2 && scene.Width == 960 && scene.Height == 540, "Slide header");
            Check(scene.States[0].Count == 0 && scene.States[2].Count == 0, "Empty states");
            Check(scene.States[1].Select(s => s.Id).SequenceEqual(new[] {8,44}), "Back-to-front object order");
            var front = scene.States[1][1];
            Check(front.Name == "Büro 🎞" && front.Bounds.X == 50.125f && front.Bounds.Y == -3.2f, "Unicode and locale-independent positions");
            Check(front.Movable && !scene.States[1][0].Movable, "View-only object");
            Check(scene.Notices[1] == "Flattened fill. PowerPoint plays the full effect.", "Native effect notes");

            string source = File.ReadAllText(input);
            File.WriteAllText(input, source.Replace("50.125", "NaN"));
            Reject(() => TimelineScene.Load(directory), "an invalid endpoint");
            File.WriteAllText(input, source.Replace("SHAPE\t1\t44", "SHAPE\t3\t44"));
            Reject(() => TimelineScene.Load(directory), "an unknown state");
            File.WriteAllText(input, source);
            File.WriteAllBytes(Path.Combine(directory, "state-2.png"), new byte[] { 1 });
            Reject(() => TimelineScene.Load(directory), "a corrupt state preview");
            File.Delete(Path.Combine(directory, "state-2.png"));
            Reject(() => TimelineScene.Load(directory), "a missing state preview");

            const string file = @"C:\Decks\Demo.pptx";
            var geo = SlideGeometry.Read("GEOM\t" + file + "\t256\t30\t20\t1200\t780\t-1420\t194\t960\t540\t3");
            Check(geo.Key == file + "\t256" && geo.ShapeCount == 3 && geo.Paper == new Rectangle(-1420,194,960,540),
                "Secondary monitor coordinates and native shape count");
            Check(SlideGeometry.Read("SHOW") == null, "Slide Show suspends editing");
            var steps = StepInfo.Read("STEPS\t" + file + "\t256\t2\tABC\t1\t\t5");
            Check(steps.Key == geo.Key && steps.Last == 2 && steps.Revision == "ABC" && steps.Watch == 1 && steps.EffectCount == 5, "Native click sequence");
            Check(StepInfo.Read("IDLE") == null, "Idle editor");
            Reject(() => StepInfo.Read("STEPS\tDoc\t256\t1\tABC\t2\t\t2"), "a stale click");
            Console.WriteLine("PASS Windows timeline model, hit order, Unicode, geometry, state artwork checks, and native click metadata.");
        } finally { Directory.Delete(directory, true); }
    }
}
