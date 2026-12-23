// 散点图里有成千上万个同样的点，逐个变成对象会让 PowerPoint 卡住。
// 用户选择合并时，在转换前把同一种点拼成一条路径，转换后每种点就只是一个对象。
// PowerPoint 会把同一条路径里重叠的部分镂空，所以重叠的点先求并集；
// 一个点由几层颜色叠成、又互相遮挡时（例如 Origin 的球形点），还要扣掉被后面的点盖住的部分，外观才和原图一致。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        public const int Many = 1000;       // 对象超过这个数才询问
        const int Repeated = 50, Run = 10;  // 同一种点至少有这么多个才算数据点；连在一起的至少有这么多个才合并
        const double Largest = 0.1;         // 点的宽高不超过画布的这个比例

        // 一种点：颜色、线宽和形状都相同
        internal sealed class Kind
        {
            public int Fill = -1, Edge = -1; // 颜色，-1 表示没有
            public double FillAlpha = 1, EdgeAlpha = 1, Weight, Miter = 4;
            public string Join = "miter", Cap = "butt", Dash = "";
            public bool EvenOdd;
            public int Count;
            public Kind Up; // 总是叠在一起的几种点算同一组
            public Kind Top { get { Kind k = this; while (k.Up != null) k = k.Up; return k; } }
            public bool Opaque { get { return (Fill < 0 || FillAlpha >= 0.999) && (Edge < 0 || EdgeAlpha >= 0.999); } }
        }

        internal sealed class Mark
        {
            public XmlElement E;
            public Affine Space;       // 元素自己的坐标 → 整张图的坐标
            public Kind Kind;
            public string Clip;
            public string Data;        // 整张图坐标里的路径；圆形为 null
            public double X, Y, Radius;
            public double L, T, R, B;  // 含边线的范围

            public bool Hits(Mark o)
            {
                if (L >= o.R || o.L >= R || T >= o.B || o.T >= B) return false;
                if (Data != null || o.Data != null) return true;
                double r = Radius + (Kind.Edge < 0 ? 0 : Kind.Weight / 2) + o.Radius + (o.Kind.Edge < 0 ? 0 : o.Kind.Weight / 2);
                return (X - o.X) * (X - o.X) + (Y - o.Y) * (Y - o.Y) < r * r;
            }
        }

        sealed class Item { public Mark Mark; public bool Known; public double L, T, R, B; } // 画面里的一个对象；不是点的只记范围

        sealed class Dot { public int Color; public bool Edge; public int Group, Points; }

        readonly Dictionary<int, Dot> dots = new Dictionary<int, Dot>(); // 键是作记号的颜色（PowerPoint 的写法）
        int groups;
        double canvas; // 画布的长边

        /// <summary>对象太多而且可以合并时询问用户。choose 的参数是合并前后的对象数，返回 true 合并，false 逐个拆分，null 取消。</summary>
        void Gather(Func<int, int, bool?> choose)
        {
            XmlElement root = doc.DocumentElement;
            double[] v = Outline.Numbers(root.GetAttribute("viewBox"));
            canvas = v.Length == 4 ? Math.Max(v[2], v[3]) : Math.Max(Number(root.GetAttribute("width"), 300), Number(root.GetAttribute("height"), 150));
            if (canvas <= 0) return;
            List<Item> items = new List<Item>();
            Dictionary<string, Kind> kinds = new Dictionary<string, Kind>();
            Scan(doc.DocumentElement, Affine.Identity, "", items, kinds);
            if (items.Count <= Many) return;
            List<List<Mark>> runs = Runs(items);
            int marks = 0, left = 0;
            List<int[]> levels = new List<int[]>();
            List<List<Kind>> stacks = new List<List<Kind>>();
            foreach (List<Mark> run in runs)
            {
                marks += run.Count;
                Pair(run);
                List<Kind> stack = new List<Kind>();
                levels.Add(Merge.Levels(run, stack)); stacks.Add(stack);
                if (levels[levels.Count - 1] != null) { left += stack.Count; continue; }
                HashSet<Kind> seen = new HashSet<Kind>();
                foreach (Mark m in run) if (seen.Add(m.Kind)) left++;
            }
            if (marks - left < Many / 2) return; // 合并了也少不了多少
            bool? answer = choose == null ? false : choose(items.Count, items.Count - marks + left);
            if (answer == null) throw new OperationCanceledException();
            if (answer == false) return;
            Merge merge = new Merge(canvas);
            for (int i = 0; i < runs.Count; i++) { Pair(runs[i]); Join(runs[i], merge, levels[i], stacks[i]); }
            changed = true;
        }

        // ---------- 找出点 ----------

        string Look(XmlElement e, XmlElement target, string name) { return (target == null ? null : Own(target, name)) ?? Style(e, name); }

        void Scan(XmlElement e, Affine space, string clip, List<Item> items, Dictionary<string, Kind> kinds)
        {
            if (e.NamespaceURI != Svg || Definition(e.LocalName) || Own(e, "display") == "none") return;
            space = space * Affine.Parse(e.GetAttribute("transform"));
            foreach (string name in new string[] { "clip-path", "mask" })
            {
                string c = Own(e, name);
                if (c != null && c != "none") clip += name + c + space;
            }
            switch (e.LocalName)
            {
                case "svg": case "g": case "a": case "switch":
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) Scan((XmlElement)n, space, clip, items, kinds);
                    return;
            }
            string seen = Style(e, "visibility");
            if (seen == "hidden" || seen == "collapse") return;
            XmlElement target = null, shape = e;
            if (e.LocalName == "use")
            {
                string id = Link(e);
                if (id == null || !ids.TryGetValue(id, out target)) return;
                space = space * Affine.Move(Number(e.GetAttribute("x"), 0), Number(e.GetAttribute("y"), 0)) * Affine.Parse(target.GetAttribute("transform"));
                shape = target;
            }
            Item item = new Item();
            switch (shape.LocalName)
            {
                case "path": case "rect": case "circle": case "ellipse": case "line": case "polyline": case "polygon": break;
                default: items.Add(item); return;
            }
            Outline o = Shape(shape);
            if (o.Empty) return;
            Kind k = new Kind();
            double own = Number(Own(e, "opacity"), 1) * (target == null ? 1 : Number(Own(target, "opacity"), 1)), scale = Math.Sqrt(Math.Abs(space.Det));
            string fill = Look(e, target, "fill") ?? "black", edge = Look(e, target, "stroke") ?? "none";
            bool plain = !fill.StartsWith("url") && !edge.StartsWith("url") && (Look(e, target, "filter") ?? "none") == "none" && scale > 0;
            if (shape.LocalName != "line" && fill != "none")
            {
                k.FillAlpha = own * Number(Look(e, target, "fill-opacity"), 1);
                k.Fill = Parse(fill, e, ref k.FillAlpha).ToArgb() & 0xFFFFFF;
            }
            double weight = Number(Look(e, target, "stroke-width"), 1);
            if (edge != "none" && weight > 0)
            {
                k.EdgeAlpha = own * Number(Look(e, target, "stroke-opacity"), 1);
                k.Edge = Parse(edge, e, ref k.EdgeAlpha).ToArgb() & 0xFFFFFF;
                k.Weight = weight * scale;
                k.Join = Look(e, target, "stroke-linejoin") ?? "miter"; k.Cap = Look(e, target, "stroke-linecap") ?? "butt"; k.Miter = Number(Look(e, target, "stroke-miterlimit"), 4);
                foreach (double d in Outline.Numbers(Look(e, target, "stroke-dasharray"))) k.Dash += Text(d) + " "; // 已经换算过，和放大倍数无关
                if (Look(e, target, "vector-effect") == "non-scaling-stroke") plain = false;
            }
            if (k.Fill < 0 && k.Edge < 0) return; // 看不见
            k.EvenOdd = Look(e, target, "fill-rule") == "evenodd";

            double l = double.MaxValue, t = double.MaxValue, r = double.MinValue, b = double.MinValue, grow = k.Edge < 0 ? 0 : k.Weight / 2;
            for (int i = 0; i < 4; i++)
            {
                double[] p = space.At(o.Left + (i % 2) * o.Width, o.Top + (i / 2) * o.Height);
                l = Math.Min(l, p[0]); r = Math.Max(r, p[0]); t = Math.Min(t, p[1]); b = Math.Max(b, p[1]);
            }
            item.Known = true; item.L = l - grow; item.T = t - grow; item.R = r + grow; item.B = b + grow;
            items.Add(item);
            if (!plain || Math.Max(r - l, b - t) > canvas * Largest) return;

            Mark m = new Mark();
            m.E = e; m.Space = space; m.Clip = clip; m.L = item.L; m.T = item.T; m.R = item.R; m.B = item.B;
            string form;
            if (shape.LocalName == "circle" && Math.Abs(r - l - (b - t)) < 0.02 * (r - l) && Math.Abs(space.A * space.C + space.B * space.D) < 0.02 * Math.Abs(space.Det))
            {
                double[] c = space.At(o.Left + o.Width / 2, o.Top + o.Height / 2);
                m.X = c[0]; m.Y = c[1]; m.Radius = o.Width / 2 * scale;
                form = "o";
            }
            else
            {
                m.X = (l + r) / 2; m.Y = (t + b) / 2;
                m.Data = Moved(Edge(shape), space);
                form = Regex.Replace(m.Data, "[^A-Z]", "");
            }
            string key = string.Join("|", new string[] { k.Fill.ToString(), Text(k.FillAlpha), k.Edge.ToString(), Text(k.EdgeAlpha), k.Weight.ToString("0.###", CultureInfo.InvariantCulture), k.Join, k.Cap, k.Dash, k.EvenOdd.ToString(), form });
            Kind same;
            if (!kinds.TryGetValue(key, out same)) kinds.Add(key, same = k);
            same.Count++;
            m.Kind = same; item.Mark = m;
        }

        // 只含 M、L、C、Z 的路径换一套坐标
        static string Moved(string data, Affine m)
        {
            StringBuilder s = new StringBuilder();
            foreach (Match x in Regex.Matches(data, "([A-Z])([^A-Z]*)"))
            {
                s.Append(x.Groups[1].Value);
                double[] v = Outline.Numbers(x.Groups[2].Value);
                for (int i = 0; i + 1 < v.Length; i += 2)
                {
                    double[] p = m.At(v[i], v[i + 1]);
                    s.Append(Text(p[0])).Append(' ').Append(Text(p[1])).Append(' ');
                }
            }
            return s.ToString();
        }

        // 把点分成一段一段，每段合并后放在最后一个点的位置。中间夹着的其他对象如果碰到前面的点，就从那里断开，上下层次才不会变。
        List<List<Mark>> Runs(List<Item> items)
        {
            List<List<Mark>> r = new List<List<Mark>>();
            List<Mark> run = new List<Mark>();
            foreach (Item i in items)
            {
                if (i.Mark != null && i.Mark.Kind.Count >= Repeated)
                {
                    if (run.Count > 0 && run[0].Clip != i.Mark.Clip) { r.Add(run); run = new List<Mark>(); }
                    run.Add(i.Mark);
                    continue;
                }
                bool cut = !i.Known;
                for (int n = run.Count - 1; n >= 0 && !cut; n--) cut = run[n].L < i.R && i.L < run[n].R && run[n].T < i.B && i.T < run[n].B;
                if (cut && run.Count > 0) { r.Add(run); run = new List<Mark>(); }
            }
            r.Add(run);
            r.RemoveAll(delegate(List<Mark> x) { return x.Count < Run; });
            return r;
        }

        // ---------- 合并 ----------

        void Join(List<Mark> run, Merge merge, int[] at, List<Kind> stack)
        {
            Dictionary<Kind, List<Mark>> sets = new Dictionary<Kind, List<Mark>>(); // 每组点；字典只用来查找，顺序记在 order 里
            List<List<Mark>> order = new List<List<Mark>>();
            foreach (Mark m in run)
            {
                List<Mark> s;
                if (!sets.TryGetValue(m.Kind.Top, out s)) { sets.Add(m.Kind.Top, s = new List<Mark>()); order.Add(s); }
                s.Add(m);
            }
            XmlElement last = run[run.Count - 1].E;
            Affine space = run[run.Count - 1].Space;
            if (last.LocalName == "use") // 引用时多出来的平移不属于 use 自己的坐标
            {
                XmlElement target = ids[Link(last)];
                space = space * (Affine.Move(Number(last.GetAttribute("x"), 0), Number(last.GetAttribute("y"), 0)) * Affine.Parse(target.GetAttribute("transform"))).Inverse();
            }
            XmlElement g = doc.CreateElement("g", Svg);
            foreach (string name in new string[] { "clip-path", "mask" }) { string c = Own(last, name); if (c != null && c != "none") g.SetAttribute(name, c); }
            if (last.HasAttribute("transform")) g.SetAttribute("transform", last.GetAttribute("transform"));
            string back = space.Inverse().ToString();

            if (at != null) // 按层次合并，每一层是单独的对象
            {
                string[] paths = merge.Paths(run, at, stack.Count);
                int[] many = new int[stack.Count];
                foreach (int n in at) many[n]++;
                for (int i = 0; i < stack.Count; i++) Put(g, back, paths[i], stack[i].Fill, stack[i].FillAlpha, stack[i], ++groups, many[i]);
            }
            string[][] inks = at != null ? null : merge.Overlay(run, order); // 每组点的各层颜色；算不出来的组为 null
            for (int i = 0; i < order.Count && at == null; i++)
            {
                int group = ++groups, points = order[i].Count, most = 0;
                Dictionary<Kind, int> count = new Dictionary<Kind, int>();
                foreach (Mark m in order[i]) { int n; count.TryGetValue(m.Kind, out n); count[m.Kind] = n + 1; most = Math.Max(most, n + 1); }
                points = most; // 一个点由几层叠成时只算一次
                if (inks[i] != null)
                {
                    for (int n = 0; n + 1 < inks[i].Length; n += 2)
                        if (inks[i][n + 1].Length > 0) Put(g, back, inks[i][n + 1], int.Parse(inks[i][n], CultureInfo.InvariantCulture), 1, null, group, points);
                    continue;
                }
                List<Kind> kinds = new List<Kind>();
                foreach (Mark m in order[i]) if (!kinds.Contains(m.Kind)) kinds.Add(m.Kind);
                foreach (Kind k in kinds)
                    foreach (string path in merge.Apart(order[i].FindAll(delegate(Mark m) { return m.Kind == k; }))) Put(g, back, path, k.Fill, k.FillAlpha, k, group, points);
            }
            last.ParentNode.InsertAfter(g, last);
            HashSet<XmlNode> gone = new HashSet<XmlNode>(), parents = new HashSet<XmlNode>();
            foreach (Mark m in run) { gone.Add(m.E); parents.Add(m.E.ParentNode); }
            foreach (XmlNode p in parents) Without(p, gone);
        }

        // 几乎总是前后相邻、位置也重合的两种点，其实是同一个点的不同层
        static void Pair(List<Mark> run)
        {
            Dictionary<Kind, int> count = new Dictionary<Kind, int>();
            Dictionary<Kind, Dictionary<Kind, int>> next = new Dictionary<Kind, Dictionary<Kind, int>>();
            for (int i = 0; i < run.Count; i++)
            {
                Mark a = run[i];
                a.Kind.Up = null;
                int n;
                count.TryGetValue(a.Kind, out n); count[a.Kind] = n + 1;
                if (i + 1 == run.Count || run[i + 1].Kind == a.Kind) continue;
                Mark b = run[i + 1];
                double half = Math.Max(Math.Max(a.R - a.L, a.B - a.T), Math.Max(b.R - b.L, b.B - b.T)) / 2;
                if (Math.Abs(a.X - b.X) > 0.6 * half || Math.Abs(a.Y - b.Y) > 0.6 * half) continue;
                Dictionary<Kind, int> d;
                if (!next.TryGetValue(a.Kind, out d)) next.Add(a.Kind, d = new Dictionary<Kind, int>());
                d.TryGetValue(b.Kind, out n); d[b.Kind] = n + 1;
            }
            foreach (KeyValuePair<Kind, Dictionary<Kind, int>> a in next)
                foreach (KeyValuePair<Kind, int> b in a.Value)
                    if (b.Value >= 0.8 * Math.Max(count[a.Key], count[b.Key]) && a.Key.Top != b.Key.Top) b.Key.Top.Up = a.Key.Top;
        }

        // 放进一条合并好的路径，换上作记号的颜色，转换后才认得出来
        void Put(XmlElement g, string back, string path, int color, double alpha, Kind k, int group, int points)
        {
            while (text.Contains(next.ToString("X6"))) next += 0x000103;
            string code = "#" + next.ToString("X6");
            bool edge = color < 0;
            Dot d = new Dot(); d.Edge = edge; d.Color = Ole(edge ? k.Edge : color); d.Group = group; d.Points = points;
            dots.Add(Ole(next), d);
            next += 0x000103;
            XmlElement p = doc.CreateElement("path", Svg);
            p.SetAttribute("transform", back);
            p.SetAttribute("d", path);
            string style = "opacity:1;fill-rule:evenodd;fill:" + (edge ? "none" : code) + ";fill-opacity:" + Text(alpha);
            if (k == null || k.Edge < 0) style += ";stroke:none";
            else style += ";stroke:" + (edge ? code : "#" + k.Edge.ToString("X6")) + ";stroke-opacity:" + Text(k.EdgeAlpha) + ";stroke-width:" + Text(k.Weight) + ";stroke-linejoin:" + k.Join
                + ";stroke-linecap:" + k.Cap + ";stroke-miterlimit:" + Text(k.Miter) + ";stroke-dashoffset:0;stroke-dasharray:" + (k.Dash.Length > 0 ? k.Dash.Trim() : "none");
            p.SetAttribute("style", style);
            g.AppendChild(p);
        }

        static int Ole(int rgb) { return (rgb >> 16) | (rgb & 0xFF00) | ((rgb & 255) << 16); }

        // ---------- 转换后 ----------

        /// <summary>给合并好的点换回本来的颜色，并记下哪些属于同一组。</summary>
        public void Recolor(List<PPT.Shape> shapes)
        {
            if (dots.Count == 0) return;
            foreach (PPT.Shape s in shapes)
            {
                if (s.Type != Office.MsoShapeType.msoFreeform && s.Type != Office.MsoShapeType.msoAutoShape) continue;
                Dot d;
                if (s.Fill.Visible == Office.MsoTriState.msoTrue && dots.TryGetValue(s.Fill.ForeColor.RGB, out d) && !d.Edge) Repaint(s.Fill.ForeColor, d.Color);
                else if (s.Line.Visible == Office.MsoTriState.msoTrue && dots.TryGetValue(s.Line.ForeColor.RGB, out d) && d.Edge) Repaint(s.Line.ForeColor, d.Color);
                else continue;
                Points.Tie(s, d.Group, d.Points);
            }
        }

        static void Repaint(PPT.ColorFormat c, int color) { c.RGB = color; } // 只换颜色，透明度不变
    }

    /// <summary>合并好的点在页面上的记号：同一组的几层放进一个组合，点一下就选中全部。</summary>
    static class Points
    {
        const string Tag = "PPTSVGEDITABLEDOTS"; // 部件上是“组:点数”；组合成 SVG 后，图片上是每一层的颜色和位置

        public static void Tie(PPT.Shape s, int group, int points) { s.Tags.Add(Tag, group + ":" + points); }

        /// <summary>命名，并把同一组的几层组合起来。返回组合后的对象列表。</summary>
        public static List<PPT.Shape> Group(PPT.Slide slide, List<PPT.Shape> shapes)
        {
            Dictionary<string, List<PPT.Shape>> sets = new Dictionary<string, List<PPT.Shape>>();
            List<string> order = new List<string>();
            foreach (PPT.Shape s in shapes)
            {
                string v = s.Tags[Tag];
                if (v.Length == 0) continue;
                List<PPT.Shape> l;
                if (!sets.TryGetValue(v, out l)) { sets.Add(v, l = new List<PPT.Shape>()); order.Add(v); }
                l.Add(s);
            }
            if (order.Count == 0) return shapes;
            List<PPT.Shape> r = shapes.FindAll(delegate(PPT.Shape s) { return s.Tags[Tag].Length == 0; });
            int n = 0;
            foreach (string v in order)
            {
                List<PPT.Shape> l = sets[v];
                string name = Lang.T("数据点 ", "Points ") + ++n + Lang.T("（", " (") + v.Substring(v.IndexOf(':') + 1) + Lang.T(" 个）", ")");
                for (int i = 0; i < l.Count; i++) l[i].Name = l.Count == 1 ? name : name + Lang.T(" 第 ", " layer ") + (i + 1) + Lang.T(" 层", "");
                if (l.Count == 1) { r.Add(l[0]); continue; }
                PPT.Shape g = Arrange.Range(slide, l).Group();
                g.Name = name;
                r.Add(g);
            }
            return r;
        }

        /// <summary>如果是插件组合的一组点，返回其中一层；不是则返回 null。</summary>
        public static PPT.Shape Layer(PPT.Shape s)
        {
            if (s.Type != Office.MsoShapeType.msoGroup) return null;
            string v = null;
            foreach (PPT.Shape c in s.GroupItems)
            {
                string t = c.Tags[Tag];
                if (t.Length == 0 || (v != null && t != v)) return null;
                v = t;
            }
            return s.GroupItems[1];
        }

        /// <summary>组合成 SVG 之前，记下每一层点的颜色和位置。</summary>
        public static List<float[]> Read(List<PPT.Shape> parts)
        {
            List<float[]> r = new List<float[]>();
            foreach (PPT.Shape s in parts)
            {
                string[] v = s.Tags[Tag].Split(':');
                if (v.Length != 2) continue;
                bool fill = s.Fill.Visible == Office.MsoTriState.msoTrue;
                r.Add(new float[] { int.Parse(v[0]), int.Parse(v[1]), fill ? s.Fill.ForeColor.RGB : s.Line.ForeColor.RGB, s.Left, s.Top, s.Width, s.Height });
            }
            return r;
        }

        public static void Write(PPT.Shape svg, List<float[]> layers)
        {
            if (layers.Count == 0) return;
            StringBuilder b = new StringBuilder();
            foreach (float[] v in layers)
                b.AppendFormat(CultureInfo.InvariantCulture, "{0} {1} {2} {3:0.#####} {4:0.#####} {5:0.#####} {6:0.#####};", v[0], v[1], (int)v[2],
                    (v[3] - svg.Left) / svg.Width, (v[4] - svg.Top) / svg.Height, v[5] / svg.Width, v[6] / svg.Height);
            svg.Tags.Add(Tag, b.ToString());
        }

        /// <summary>再次拆开由插件组合的 SVG 时，按颜色和位置认出原来的点。</summary>
        public static void Recall(string note, List<PPT.Shape> shapes, float l, float t, float w, float h)
        {
            if (string.IsNullOrEmpty(note)) return;
            HashSet<int> used = new HashSet<int>();
            foreach (string line in note.Split(';'))
            {
                double[] v = Outline.Numbers(line);
                if (v.Length != 7) continue;
                PPT.Shape best = null;
                double near = 0.01;
                foreach (PPT.Shape s in shapes)
                {
                    if (s.Type != Office.MsoShapeType.msoFreeform || used.Contains(s.Id)) continue;
                    double d = Math.Abs((s.Left - l) / w - v[3]) + Math.Abs((s.Top - t) / h - v[4]) + Math.Abs(s.Width / w - v[5]) + Math.Abs(s.Height / h - v[6]);
                    if (d >= near || (s.Fill.Visible == Office.MsoTriState.msoTrue ? s.Fill.ForeColor.RGB : s.Line.ForeColor.RGB) != (int)v[2]) continue;
                    near = d; best = s;
                }
                if (best == null) continue;
                used.Add(best.Id);
                Tie(best, (int)v[0], (int)v[1]);
            }
        }

        public static string Note(PPT.Shape svg) { return svg.Tags[Tag]; }
    }
}
