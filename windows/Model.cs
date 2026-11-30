using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;

namespace PPTimeline
{
    internal sealed class TimelineItem
    {
        public int Id { get; internal set; }
        public int Z { get; internal set; }
        public RectangleF Bounds { get; internal set; }
        public string Name { get; internal set; }
        public bool Movable { get; internal set; }
    }

    internal sealed class TimelineScene
    {
        public static int AnimationClick(string kind, int state)
        {
            if (kind == "hide") return state;
            return kind == "entrance" ? Math.Max(1, state) : state + 1;
        }

        public string Folder { get; private set; }
        public string Token { get; private set; }
        public float Width { get; private set; }
        public float Height { get; private set; }
        public int LastClick { get; private set; }
        public readonly Dictionary<int, List<TimelineItem>> States = new Dictionary<int, List<TimelineItem>>();
        public readonly Dictionary<int, string> Notices = new Dictionary<int, string>();

        internal static TimelineScene Load(string folder)
        {
            string[] lines = File.ReadAllLines(Path.Combine(folder, "scene.tsv"), new UTF8Encoding(false, true));
            string[] h = lines.Length > 0 ? lines[0].Split('\t') : new string[0];
            if (h.Length < 7 || h[0] != "SCENE" || h[1].Length == 0)
                throw new InvalidDataException("PowerPoint returned an incomplete slide preview.");
            var scene = new TimelineScene {
                Folder = folder, Token = h[1], Width = Number(h[2]), Height = Number(h[3]),
                LastClick = Integer(h[4], 0, 10000)
            };
            if (scene.Width <= 0 || scene.Height <= 0)
                throw new InvalidDataException("PowerPoint returned invalid slide dimensions.");
            for (int i = 0; i <= scene.LastClick; i++) {
                scene.States.Add(i, new List<TimelineItem>());
                if (!IsPreview(Path.Combine(folder, "state-" + i.ToString(CultureInfo.InvariantCulture) + ".png")))
                    throw new InvalidDataException("PowerPoint could not render state " + i + ".");
            }
            for (int i = 1; i < lines.Length; i++) {
                string[] fields = lines[i].Split('\t');
                if (fields[0] == "NOTICE" && fields.Length == 3) {
                    int index = Integer(fields[1], 0, scene.LastClick);
                    string prior;
                    scene.Notices[index] = scene.Notices.TryGetValue(index, out prior) ? prior + " " + fields[2] : fields[2];
                    continue;
                }
                if (fields[0] != "SHAPE") continue;
                // Managed state copies may include a logical identity after the editability flag.
                if (fields.Length < 10 || fields.Length > 11) throw new InvalidDataException("Incomplete state object.");
                var bounds = new RectangleF(Number(fields[3]), Number(fields[4]), Number(fields[5]), Number(fields[6]));
                if (bounds.Width < 0 || bounds.Height < 0) throw new InvalidDataException("Invalid object dimensions.");
                scene.States[Integer(fields[1], 0, scene.LastClick)].Add(new TimelineItem {
                    Id = Integer(fields[2], 1, int.MaxValue), Bounds = bounds, Z = Integer(fields[7], 0, int.MaxValue),
                    Name = fields[8], Movable = fields[9] == "1"
                });
            }
            foreach (var list in scene.States.Values) list.Sort((a, b) => a.Z.CompareTo(b.Z));
            return scene;
        }

        // PowerPoint may leave an empty or incomplete file after a failed PNG export.
        // Require the PNG header and positive IHDR dimensions before exposing an editable canvas.
        static bool IsPreview(string filename)
        {
            if (!File.Exists(filename)) return false;
            using (var stream = File.OpenRead(filename)) {
                byte[] header = new byte[24];
                byte[] png = { 137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82 };
                if (stream.Read(header, 0, header.Length) != header.Length) return false;
                for (int i = 0; i < png.Length; i++) if (header[i] != png[i]) return false;
                return (header[16] | header[17] | header[18] | header[19]) != 0 &&
                       (header[20] | header[21] | header[22] | header[23]) != 0;
            }
        }

        internal static float Number(string text)
        {
            float value;
            if (!float.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) ||
                float.IsNaN(value) || float.IsInfinity(value) || Math.Abs(value) >= 100000000)
                throw new InvalidDataException("Invalid numeric field in the PowerPoint preview.");
            return value;
        }

        internal static int Integer(string text, int min, int max)
        {
            int value;
            if (!int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out value) ||
                value < min || value > max) throw new InvalidDataException("Invalid integer in the PowerPoint preview.");
            return value;
        }
    }

    internal sealed class StepInfo
    {
        internal string Key, Revision, Reason;
        internal int Last, Watch, EffectCount;
        internal static StepInfo Read(string line)
        {
            string[] f = line.Split('\t');
            if (f.Length != 8 || f[0] != "STEPS" || f[1].Length == 0 || f[2].Length == 0 || f[4].Length == 0)
                return null;
            int last = TimelineScene.Integer(f[3], 0, 10000);
            return new StepInfo { Key = f[1] + "\t" + f[2], Revision = f[4], Last = last,
                Watch = TimelineScene.Integer(f[5], -2, last), Reason = f[6],
                EffectCount = TimelineScene.Integer(f[7], last, int.MaxValue) };
        }
    }

    internal sealed class SlideGeometry
    {
        internal string Key;
        internal Rectangle Paper;
        internal int ShapeCount;
        internal static SlideGeometry Read(string line)
        {
            string[] fields = line.Split('\t');
            if (fields.Length < 12 || fields[0] != "GEOM") return null;
            var paper = new Rectangle(TimelineScene.Integer(fields[7], -10000000, 10000000),
                TimelineScene.Integer(fields[8], -10000000, 10000000), TimelineScene.Integer(fields[9], 1, 10000000),
                TimelineScene.Integer(fields[10], 1, 10000000));
            return new SlideGeometry { Key = fields[1] + "\t" + fields[2], Paper = paper,
                ShapeCount = TimelineScene.Integer(fields[11], 0, int.MaxValue) };
        }
    }
}
