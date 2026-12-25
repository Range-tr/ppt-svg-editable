// 图里的文字只剩轮廓时（由 PDF 转来的 SVG 多半这样），转换前把轮廓换回文字，转换后就是可以改的文本框。
// 每个轮廓先在字体里找出可能是哪些字（见 Letters.cs），再看前后能不能连成一行：字体、字号、方向和基线都一致，位置正好接得上。
// 字体没有安装、又找不到很接近的，就把一行里的字母合成一个对象，样子不变，不再一个字母一个对象。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Threading;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // 图里的一个轮廓，可能是一个字
        sealed class Letter
        {
            public XmlElement E, Source; // Source：use 引用的那个路径，不是引用时就是 E
            public Affine Up, At;        // 上一层的坐标 → 整张图；路径的坐标 → 整张图
            public string Data, Color, Alpha, Within; // Within：所在的裁剪区等，不同的不能放在一起
            public int Block, Order;     // Block：中间隔着别的图形时，不能放在一起
            public Moments Shape;
            public double L, T, R, B;
            public Dictionary<Face, List<Sign>> Found = new Dictionary<Face, List<Sign>>();
            public Contour Line;
            public Letter Kind;          // 第一个形状相同的轮廓，只拿它去和字体比
            public Row Row;
            public double Like = 9;      // 和最像的字相差多少。认不出来的才看
            public double Tall { get { return Math.Max(R - L, B - T); } }
            public bool Square { get { return Shape.C11 < 0.35 && R - L < 1.5 * (B - T) && B - T < 1.5 * (R - L); } }
            public bool Follows(Letter o) { return o != null && o.Order == Order - 1 && o.Block == Block && o.Within == Within; }
            public bool Paired(Letter o) { return Follows(o) && o.Color == Color && o.Alpha == Alpha; }
        }

        // 认字的一种可能：从第一个字开始，一个接一个。Before 是前一个字
        sealed class Guess
        {
            public Guess Before;
            public Letter Letter;
            public Sign Sign;
            public double Size, Angle, X, Y, Gap; // 字号、方向、原点，和前一个字之间的空隙（单位是字号）
            public double X0, Y0, Error, Odd;     // Odd：不常用的字越多越大，形状一样时优先选常用的字。 第一个字的原点；误差的总和
            public int Count, Firm, Sure;         // 字数；其中形状有把握的；其中和字体完全一致的
            public double Score { get { return Count * 0.12 - Error - Sign.Face.Rank * 0.0003 - (Math.Abs(Math.Sin(2 * Angle)) > 0.01 ? 0.02 : 0) - (Math.Abs(Angle) > 3 ? 0.01 : 0) - (Firm == 0 ? 0.005 : 0) - Odd; } }
            public static double Rare(Sign s) { return char.IsSurrogate(s.Text[0]) ? 0.01 : s.Text[0] > 0x7F && !Joined(s.Text[0]) ? 0.003 : 0; }
        }

        // 一段格式相同的文字
        sealed class Row
        {
            public Face Face;
            public string Family, Text;
            public bool Bold, Italic, Bare; // Bare：都是横线、圆点之类，要挨着别的文字才算
            public double Size, Angle, X, Y, Length, Spacing, Error; // Length：占的长度；Spacing：字符间距，单位是字号
            public List<Letter> Letters = new List<Letter>();
            public Letter First { get { return Letters[0]; } }
            public Letter Last { get { return Letters[Letters.Count - 1]; } }
        }

        // 形状相差多少以内算同一个字。字体相同时只有取整的误差；Alike 用于没有安装的字体，和它最接近的字体比
        const double Same = 0.02, Alike = 0.25, Mean = 0.07;

        // Exact：和字体完全一致。Mend：同一个词里大部分一致，个别字母不同（字体的版本不一样）。Close：字体没有安装，用最接近的
        enum Way { Exact, Mend, Close }

        System.Windows.Rect paper = new System.Windows.Rect(-1e9, -1e9, 2e9, 2e9); // 画布

        void Read()
        {
            List<Letter> all = new List<Letter>();
            Unfold(doc.DocumentElement);
            paper = Page();
            if (paper.IsEmpty || paper.Width <= 0 || paper.Height <= 0) paper = new System.Windows.Rect(-1e9, -1e9, 2e9, 2e9);
            List<List<Row>> lines = new List<List<Row>>();
            List<Slice> cuts = new List<Slice>();
            Thread t = new Thread(delegate()
            {
                try
                {
                    Islands();
                    Cuts(cuts);
                    int block = 0;
                    Collect(doc.DocumentElement, Affine.Identity, "", null, "", all, ref block);
                    if (all.Count < 2 || all.Count > 30000) return;
                    for (int i = 0; i < all.Count; i++) all[i].Order = i;
                    List<Row> rows = Recognize(all, Math.Min(0.12 * Math.Max(paper.Width, paper.Height), 0.3 * Math.Min(paper.Width, paper.Height))); Even(rows); lines = Lines(rows);
                }
                catch (Exception) { lines = null; } // 线程里的异常没有人接，会让 PowerPoint 退出
                finally { System.Windows.Threading.Dispatcher.CurrentDispatcher.InvokeShutdown(); }
            });
            t.IsBackground = true;
            t.Start(); t.Join();
            if (lines == null) lines = new List<List<Row>>();
            // 只有符号的一行（圆圈里的叉、加号），图里又没有同样字体的字，多半是图标
            HashSet<string> spoken = new HashSet<string>();
            foreach (List<Row> line in lines) foreach (Row r in line) if (Spoken(r)) spoken.Add(r.Family);
            lines.RemoveAll(delegate(List<Row> line) { return !line.Exists(Spoken) && !line.Exists(delegate(Row r) { return spoken.Contains(r.Family); }); });
            HashSet<XmlNode> gone = new HashSet<XmlNode>();
            foreach (List<Row> line in lines) Write(line, gone);
            HashSet<XmlNode> kept = new HashSet<XmlNode>(); // 本来就是一行字，一个字也没认出来时不用再分
            foreach (Slice c in cuts) if (!c.Parts.Exists(gone.Contains) && (traced.Contains(c.Whole) || Level(all.FindAll(delegate(Letter l) { return c.Parts.Contains(l.E as XmlElement); })))) kept.UnionWith(c.Parts);
            foreach (List<Letter> word in Words(all.FindAll(delegate(Letter l) { return !kept.Contains(l.E); }))) Glue(word, gone);
            if (gone.Count == 0) { Rejoin(cuts); return; }
            HashSet<XmlNode> parents = new HashSet<XmlNode>();
            foreach (XmlNode n in gone) parents.Add(n.ParentNode);
            foreach (XmlNode p in parents) Without(p, gone);
            Rejoin(cuts);
            changed = true;
        }

        // 都在同一行，中间也没有隔得很远
        static bool Level(List<Letter> l)
        {
            if (l.Count < 2) return false;
            l.Sort(delegate(Letter a, Letter b) { return a.L.CompareTo(b.L); });
            double t = double.MaxValue, b1 = double.MinValue, h = 0, end = l[0].R;
            foreach (Letter x in l) { t = Math.Min(t, x.T); b1 = Math.Max(b1, x.B); h = Math.Max(h, x.B - x.T); }
            foreach (Letter x in l) { if (x.L - end > 1.5 * h) return false; end = Math.Max(end, x.R); }
            return b1 - t < 1.6 * h;
        }

        static bool Spoken(Row r) { foreach (char c in r.Text) if (char.IsLetterOrDigit(c) || char.IsSurrogate(c)) return true; return false; }

        // ---------- 找出可能是文字的轮廓 ----------

        // region、cut：上层的裁剪区。字整个露在外面时裁剪不起作用，不用管它；PDF 转来的图里几乎每个图形都带着裁剪区
        void Collect(XmlElement e, Affine up, string within, Region region, string cut, List<Letter> all, ref int block)
        {
            if (e.NamespaceURI != Svg || Definition(e.LocalName) || Own(e, "display") == "none") return;
            Affine space = up * Affine.Parse(e.GetAttribute("transform"));
            bool plain = true;
            foreach (string name in new string[] { "clip-path", "mask", "filter", "opacity" })
            {
                string c = Own(e, name);
                if (c == null || c == "none" || name == "opacity" && Number(c, 1) >= 1) continue;
                if (name == "clip-path" || name == "mask")
                {
                    Region now = Limit(e, space, region, true);
                    if (now != region) { region = now; cut += c + space; continue; }
                }
                plain = false; within += name + c + space;
            }
            switch (e.LocalName)
            {
                case "svg": case "g": case "a": case "switch":
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) Collect((XmlElement)n, space, within, region, cut, all, ref block);
                    return;
            }
            string seen = Style(e, "visibility");
            if (seen == "hidden" || seen == "collapse") return;
            XmlElement shape = e;
            if (e.LocalName == "use")
            {
                string id = Link(e);
                if (id == null || !ids.TryGetValue(id, out shape)) return;
                space = space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0));
                while (shape.LocalName == "symbol" && !shape.HasAttribute("viewBox") || shape.LocalName == "g") // cairo 把每个字形放在 symbol 或 g 里
                {
                    if (shape.LocalName == "g") space = space * Affine.Parse(shape.GetAttribute("transform"));
                    XmlElement only = null;
                    int n = 0;
                    foreach (XmlNode x in shape.ChildNodes) if (x is XmlElement) { only = (XmlElement)x; n++; }
                    if (n == 0) return; // 空格
                    if (n > 1) { block++; return; }
                    shape = only;
                }
                space = space * Affine.Parse(shape.GetAttribute("transform"));
            }
            if (shape.LocalName == "path" && shape.GetAttribute("d").Length < 15) return; // 空格
            Letter l = plain && shape.LocalName == "path" ? Outlined(e, shape, space) : null;
            if (l != null && region != null && region.Holds(Affine.Identity, l.L, l.T, l.R, l.B, 0.05 * l.Tall) != 1)
            {
                within += cut;
                if (Own(e, "clip-path") != null) l = null;
            }
            if (l != null && (l.R < paper.Left || l.L > paper.Right || l.B < paper.Top || l.T > paper.Bottom)) l = null; // 画布外面的，看不见
            if (l == null) { block++; return; }
            l.Up = up; l.Block = block; l.Within = within;
            all.Add(l);
        }

        Letter Outlined(XmlElement e, XmlElement shape, Affine at)
        {
            string d = shape.GetAttribute("d");
            if (d.Length > 30000) return null;
            string fill = Look(e, shape, "fill") ?? "black", stroke = Look(e, shape, "stroke") ?? "none";
            if (fill == "none" || fill.StartsWith("url") || stroke != "none" && Unit(Look(e, shape, "stroke-width") ?? "1") > 0) return null;
            Outline o = Outline.Path(d);
            if (o.Empty) return null;
            Letter l = new Letter { E = e, Source = shape, At = at, Data = o.Data, Color = fill == "currentColor" ? Style(e, "color") ?? "black" : fill, Alpha = Look(e, shape, "fill-opacity") ?? "1" };
            List<double[]> parts = Moments.Parts(l.Data, at);
            l.L = l.T = double.MaxValue; l.R = l.B = double.MinValue;
            foreach (double[] p in parts) for (int i = 0; i < 8; i += 6) { l.L = Math.Min(l.L, p[i]); l.R = Math.Max(l.R, p[i]); l.T = Math.Min(l.T, p[i + 1]); l.B = Math.Max(l.B, p[i + 1]); }
            l.Shape = Moments.Of(parts);
            return l.Shape == null ? null : l;
        }

        // ---------- 认字 ----------

        const int Patience = 5000; // 每张图最多花的毫秒数，主要是第一次读字体

        // huge：这么高的字是标志或者装饰，换成相近的字体一眼就看得出来，只有完全一致时才换
        static List<Row> Recognize(List<Letter> all, double huge)
        {
            Kinds(all);
            Stopwatch used = Stopwatch.StartNew();
            Func<bool> late = delegate { return used.ElapsedMilliseconds > Patience; };
            List<Row> r = new List<Row>();
            List<Face> faces = Library.Get(false, late), main = faces.FindAll(delegate(Face f) { return f.Rank < 6 && !f.Family.EndsWith("Math"); });
            Pass(all, faces, false, r, late);
            foreach (Letter l in all)
            {
                if (l.Row != null) continue;
                if (l.E.LocalName == "use" || l.Shape.Sides > 20 && l.Square) { l.Like = 0; continue; }
                if (l.Kind.Like == 9) l.Kind.Like = Math.Min(8, Resembles(l, main)); // 8：一个像的也没有，不用再比
                l.Like = l.Kind.Like;
            }
            Mend(all, r);
            // 还有成串的轮廓没有认出来：先试汉字，再读其余的字体，最后在常用字体里找最接近的
            if (Words(all).Exists(delegate(List<Letter> w) { return w.Exists(delegate(Letter l) { return l.Shape.Sides > 20 && l.Square; }); }))
            {
                List<Face> han = faces.FindAll(delegate(Face f) { return f.Han && !f.Family.EndsWith(" UI") && !f.Family.EndsWith(" UI Light") && !f.Family.StartsWith("Arial"); });
                Parallelize(han, delegate(Face f) { if (!late()) f.ReadHan(); });
                Pass(all, han, true, r, late);
            }
            if (Words(all).Count > 0)
            {
                int had = r.Count;
                Pass(all, Library.Get(true, late), false, r, late);
                HashSet<Face> met = new HashSet<Face>();
                for (int i = had; i < r.Count; i++) met.Add(r[i].Face);
                if (met.Count > 0) // 这些字体先前只读了字母和数字
                {
                    for (int i = had; i < r.Count; i++) foreach (Letter l in r[i].Letters) l.Row = null;
                    r.RemoveRange(had, r.Count - had);
                    List<Face> full = new List<Face>();
                    foreach (Face f in met) { full.Add(f.Full()); f.Full().Known = true; }
                    Pass(all, full, false, r, late);
                    Mend(all, r);
                }
            }
            Whole(all, r, 0.25);
            if (Words(all).Count > 0 && Similar(all, main, r, huge)) Whole(all, r, 0.1);
            r.Sort(delegate(Row a, Row b) { return a.First.Order.CompareTo(b.First.Order); });
            return r;
        }

        static void Kinds(List<Letter> all)
        {
            Dictionary<string, Letter> kinds = new Dictionary<string, Letter>();
            foreach (Letter l in all)
            {
                Moments m = l.Shape;
                string key = string.Format("{0:0.0000} {1:0.000} {2:0.000} {3:0.000} {4:0.000} {5:0.000}", m.C11, m.A20, m.B20, m.A21, m.B21, m.C22);
                if (!kinds.TryGetValue(key, out l.Kind)) kinds.Add(key, l.Kind = l);
            }
        }

        static void Parallelize(List<Face> all, Action<Face> work) { System.Threading.Tasks.Parallel.ForEach(all, work); }

        static void Pass(List<Letter> all, List<Face> faces, bool han, List<Row> r, Func<bool> late)
        {
            Dictionary<Letter, Letter> same = new Dictionary<Letter, Letter>();
            foreach (Letter l in all)
            {
                Letter o;
                if (l.Row != null) continue;
                if (same.TryGetValue(l.Kind, out o)) { l.Found = o.Found; continue; }
                l.Found = han ? new Dictionary<Face, List<Sign>>(l.Found) : new Dictionary<Face, List<Sign>>(); // 汉字常和前面读过的标点、数字排在一起
                if (!late()) Match(l, faces, han, Same * 2);
                same.Add(l.Kind, l);
            }
            Rows(all, r, Way.Exact);
        }

        // 一串轮廓里只认出了一部分：没认出来的，和旁边已经认出来的字体再比一次，放宽一些
        static void Mend(List<Letter> all, List<Row> r)
        {
            for (int i = 0, j; i < all.Count; i = j)
            {
                for (j = i + 1; j < all.Count && all[j].Paired(all[j - 1]); ) j++;
                List<Letter> part = all.GetRange(i, j - i);
                List<Row> had = new List<Row>();
                HashSet<Face> faces = new HashSet<Face>();
                int read = 0;
                foreach (Letter l in part) if (l.Row != null) { read++; if (had.Count == 0 || had[had.Count - 1] != l.Row) { had.Add(l.Row); if (l.Row.Letters.Count > 1) faces.Add(l.Row.Face); } }
                if (faces.Count == 0 || read == part.Count) continue;
                foreach (Letter l in part) { l.Row = null; l.Found = new Dictionary<Face, List<Sign>>(); Match(l, new List<Face>(faces), false, Alike); Match(l, new List<Face>(faces), true, Same * 2); }
                List<Row> now = new List<Row>();
                Rows(part, now, Way.Mend);
                int got = 0;
                foreach (Row x in now) got += x.Letters.Count;
                if (got > read) { foreach (Row x in had) r.Remove(x); r.AddRange(now); continue; }
                foreach (Letter l in part) l.Row = null;
                foreach (Row x in had) foreach (Letter l in x.Letters) l.Row = x;
            }
        }

        // 没有安装的字体，例如 Mac 上的 Helvetica 和 Arial 很像。整个词都对得上才换；大部分词都对不上时一个也不换，免得字体不统一
        static bool Similar(List<Letter> all, List<Face> faces, List<Row> r, double huge)
        {
            HashSet<Letter> words = new HashSet<Letter>();
            foreach (List<Letter> w in Words(all)) if (!w.Exists(delegate(Letter l) { return l.Tall > huge; })) foreach (Letter l in w) words.Add(l);
            Dictionary<Letter, Letter> same = new Dictionary<Letter, Letter>();
            foreach (Letter l in all)
            {
                if (l.Row != null) continue;
                l.Found = new Dictionary<Face, List<Sign>>();
                if (!words.Contains(l) || same.ContainsKey(l.Kind)) continue;
                l.Line = new Contour(Moments.Parts(l.Data, l.At), l.Shape);
                same.Add(l.Kind, l);
            }
            faces = Closest(new List<Letter>(same.Values), faces);
            if (faces == null) return false;
            foreach (Letter l in same.Values) Match(l, faces, false, Alike);
            foreach (Letter l in all) if (l.Row == null && words.Contains(l)) { l.Found = same[l.Kind].Found; l.Line = same[l.Kind].Line; }
            List<Row> now = new List<Row>();
            Rows(all, now, Way.Close);
            int got = 0;
            double error = 0;
            foreach (Row x in now) foreach (Letter l in x.Letters) if (words.Contains(l)) { got++; error += x.Error; }
            if (got > 0.75 * words.Count || got > 0.25 * words.Count && error < 0.05 * got) { r.AddRange(now); return true; } // 有几种字体时，只有一种认得出来；很像才换
            foreach (Row x in now) foreach (Letter l in x.Letters) l.Row = null;
            return false;
        }

        // 先抽一部分字，看看和哪几种字体最像，其余的不用再比。都不像时返回 null
        static List<Face> Closest(List<Letter> kinds, List<Face> faces)
        {
            List<Letter> some = kinds.FindAll(delegate(Letter l) { return l.Shape.Sides >= 8 && l.Shape.C11 > 0.2; });
            if (some.Count < 2) return null;
            while (some.Count > 40) some.RemoveAt(some.Count * 7 / 11);
            List<Dictionary<string, double>> off = new List<Dictionary<string, double>>();
            System.Threading.Tasks.Parallel.ForEach(some, delegate(Letter l)
            {
                Dictionary<string, double> best = new Dictionary<string, double>();
                foreach (Face f in faces)
                {
                    double d;
                    if (!best.TryGetValue(f.Family, out d)) d = Alike;
                    foreach (Sign s in f.Signs)
                        if (s.Line != null && s.Text[0] < 0x7F && Math.Abs(s.Shape.C11 / l.Shape.C11 - 1) < Alike && l.Shape.Near(s.Shape, Alike))
                            for (int turn = 0; turn < 3; turn++) d = Math.Min(d, 7 * l.Line.Distance(s, turn == 2 ? Math.PI / 2 : turn == 1 ? -Math.PI / 2 : 0));
                    best[f.Family] = d;
                }
                lock (off) off.Add(best);
            });
            List<KeyValuePair<double, string>> order = new List<KeyValuePair<double, string>>();
            foreach (string family in off[0].Keys)
            {
                double sum = 0, most = 0;
                List<double> each = off.ConvertAll(delegate(Dictionary<string, double> d) { return d[family]; });
                each.Sort();
                int some7 = Math.Max(2, each.Count * 7 / 10);
                for (int i = 0; i < each.Count; i++) { sum += each[i]; if (i < some7) most += each[i]; }
                // 夹着一些数学符号、图标时，看最像的七成：真是同一类字体的话，它们会非常像
                order.Add(new KeyValuePair<double, string>(most / some7 < 0.045 ? Math.Min(sum / each.Count, most / some7 + 0.02) : sum / each.Count, family));
            }
            order.Sort(delegate(KeyValuePair<double, string> a, KeyValuePair<double, string> b) { return a.Key.CompareTo(b.Key); });
            if (order.Count == 0 || order[0].Key > 0.07) return null; // Helvetica 和 Arial 相差 0.05，不像的都在 0.08 以上
            return faces.FindAll(delegate(Face f) { return order.Exists(delegate(KeyValuePair<double, string> x) { return x.Value == f.Family && x.Key < order[0].Key + 0.02; }); });
        }

        // 一个词要么整个换成文字，要么都不换。旁边还有没认出来的字母，而且占了 most 以上，就把认出来的也退回去
        static void Whole(List<Letter> all, List<Row> r, double most)
        {
            Dictionary<Row, bool> done = new Dictionary<Row, bool>();
            foreach (Row x in new List<Row>(r))
            {
                if (done.ContainsKey(x)) continue;
                List<Row> rows = new List<Row>();
                int read = 0, unread = 0;
                bool sure = true;
                Queue<Row> next = new Queue<Row>();
                next.Enqueue(x); done.Add(x, true);
                while (next.Count > 0)
                {
                    Row n = next.Dequeue();
                    rows.Add(n); read += n.Letters.Count; sure &= n.Error < 0.006;
                    for (int way = -1; way <= 1; way += 2)
                    {
                        Letter a = way < 0 ? n.First : n.Last;
                        for (int i = a.Order + way; i >= 0 && i < all.Count; i += way)
                        {
                            Letter l = all[i];
                            if (!(way < 0 ? all[i + 1].Paired(l) : l.Paired(all[i - 1])) || !Beside(n, l, all[i - way])) break;
                            if (l.Row != null) { if (!done.ContainsKey(l.Row)) { done.Add(l.Row, true); next.Enqueue(l.Row); } break; }
                            unread++;
                        }
                    }
                }
                if (most < 0.2 && !rows.Exists(delegate(Row n) { return n.First.Line != null; })) continue; // 只复查换成相近字体的，准确认出来的已经查过了
                if (unread > most * (read + unread) && !sure) foreach (Row n in rows) { r.Remove(n); foreach (Letter l in n.Letters) l.Row = null; }
            }
        }

        // l 是不是和 r 在同一行，紧挨着 a
        static bool Beside(Row r, Letter l, Letter a)
        {
            double c = Math.Cos(r.Angle), s = Math.Sin(r.Angle), x = l.Shape.X - r.X, y = l.Shape.Y - r.Y, down = (-x * s + y * c) / r.Size;
            double dx = Math.Max(0, Math.Max(l.L - a.R, a.L - l.R)), dy = Math.Max(0, Math.Max(l.T - a.B, a.T - l.B));
            return down > -1 && down < 0.35 && l.Tall < 1.4 * r.Size && Math.Sqrt(dx * dx + dy * dy) < 0.25 * r.Size;
        }

        static void Match(Letter l, List<Face> faces, bool han, double limit)
        {
            foreach (Face f in faces)
            {
                List<Sign> signs = han ? f.HanSigns : f.Signs, found = null;
                if (signs == null) continue;
                double low = l.Shape.C11 * (1 - limit), high = l.Shape.C11 * (1 + limit);
                int a = 0, b = signs.Count;
                while (a < b) { int m = (a + b) / 2; if (signs[m].Shape.C11 < low) a = m + 1; else b = m; }
                for (; a < signs.Count && signs[a].Shape.C11 <= high; a++)
                    if (l.Shape.Near(signs[a].Shape, limit)) { if (found == null) found = new List<Sign>(); found.Add(signs[a]); }
                if (found == null) continue;
                List<Sign> had;
                if (l.Found.TryGetValue(f, out had)) had.AddRange(found); else l.Found.Add(f, found);
            }
        }

        static void Rows(List<Letter> all, List<Row> r, Way way)
        {
            List<Guess> now = new List<Guess>();
            List<List<Guess>> doubts = new List<List<Guess>>();
            Dictionary<Letter, List<Guess>> begun = new Dictionary<Letter, List<Guess>>();
            int most = way == Way.Exact ? 300 : 100;
            Letter last = null;
            foreach (Letter l in all)
            {
                List<Guess> next = new List<Guess>();
                if (l.Row == null)
                {
                    if (l.Paired(last)) foreach (Guess g in now) Extend(g, l, way, next);
                    if (next.Count == 0)
                    {
                        Keep(now, r, doubts, way);
                        List<Guess> had;
                        if (l.Kind != null && begun.TryGetValue(l.Kind, out had)) foreach (Guess g in had) next.Add(Again(g, l)); // 散点图里有几千个一样的圆点
                        else { Begin(l, way, next); if (l.Kind != null) begun.Add(l.Kind, next); }
                    }
                    if (next.Count > most) { next.Sort(delegate(Guess a, Guess b) { return b.Score.CompareTo(a.Score); }); next.RemoveRange(most, next.Count - most); }
                }
                else Keep(now, r, doubts, way);
                now = next; last = l;
            }
            Keep(now, r, doubts, way);
            if (way != Way.Close) Attach(all, r, doubts);
            Numbers(r, doubts, way);
        }

        static void Attach(List<Letter> all, List<Row> r, List<List<Guess>> doubts)
        {
            // 单独的数字、标点等形状太简单，挨着认出来的文字时才算，例如下标
            int zero = all.Count == 0 ? 0 : all[0].Order;
            Row[] at = new Row[all.Count];
            foreach (Row x in r) foreach (Letter l in x.Letters) at[l.Order - zero] = x;
            for (int turn = 0; turn < 2; turn++)
                foreach (List<Guess> d in turn == 0 ? doubts : Reversed(doubts))
                {
                    Letter first = d[0].Letter, end = first;
                    for (Guess g = d[0]; g != null; g = g.Before) first = g.Letter;
                    if (first.Row != null) continue;
                    int a = first.Order - zero, b = end.Order - zero;
                    Row before = a > 0 && first.Follows(all[a - 1]) ? at[a - 1] : null, after = b + 1 < all.Count && all[b + 1].Follows(end) ? at[b + 1] : null;
                    if (before == null && after == null) continue;
                    Row best = null;
                    double score = 0;
                    foreach (Guess g in d)
                    {
                        if (g.Error > 2 * Same * g.Count) continue;
                        Row x = Compose(Chain(g), 0);
                        double s = g.Score - (before != null && Joins(before, before, x) != 0 ? before.Family == x.Family ? 0 : 0.01 : after != null && Joins(x, x, after) != 0 ? after.Family == x.Family ? 0 : 0.01 : 99);
                        if (Figure(x.Text) && (before == null || before.First.Color != first.Color) && (after == null || after.First.Color != first.Color)) continue; // 图例里的小方块，不是文字
                        if (x.Text[0] >= 0x2E80 && !(before != null && HasHan(before.Text)) && !(after != null && HasHan(after.Text))) continue;
                        if (s > -50 && (best == null || s > score)) { best = x; score = s; }
                    }
                    if (best == null) continue;
                    best.Bare = true;
                    Settled(best, before != null && Joins(before, before, best) != 0 ? before : after);
                    foreach (Letter l in best.Letters) { l.Row = best; at[l.Order - zero] = best; }
                    r.Add(best);
                }
        }

        // 横线只有一笔，随便哪种字体里都找得到一样的。旁边文字的字体里有差不多的，就用那种字体，免得一行里混进不相干的字体，行高和位置都跟着变
        static void Settled(Row r, Row by)
        {
            const string Dashes = "-\u2212\u2013\u2014";
            if (by == null || by.Face == r.Face || r.Letters.Count != 1 || r.Text.Length != 1 || (Dashes + "\u2010\u2011\u2012\u2015\u00AF_").IndexOf(r.Text[0]) < 0 || by.Face.Signs == null) return;
            Moments l = r.First.Shape;
            double c = Math.Cos(by.Angle), s = Math.Sin(by.Angle), x = (l.X - by.X) * c + (l.Y - by.Y) * s, y = (-(l.X - by.X) * s + (l.Y - by.Y) * c) / by.Size, least = 0.3;
            Sign best = null;
            foreach (Sign g in by.Face.Signs)
            {
                if (g.Text.Length != 1 || Dashes.IndexOf(g.Text[0]) < 0) continue;
                double off = Math.Abs(g.Shape.Reach * by.Size / l.Reach - 1) + Math.Abs(g.Shape.Y - y);
                if (off < least) { least = off; best = g; }
            }
            if (best == null) return;
            double at = x - best.Shape.X * by.Size;
            r.Face = by.Face; r.Family = by.Family; r.Bold = by.Bold; r.Italic = by.Italic; r.Size = by.Size; r.Angle = by.Angle; r.Text = best.Text; r.Spacing = 0;
            r.X = by.X + at * c; r.Y = by.Y + at * s; r.Length = best.Advance * by.Size;
        }

        // 坐标轴上的 0、10、1.0 等也都是简单的形状。图里别处有同样字体、同样大小的文字时才算
        static void Numbers(List<Row> r, List<List<Guess>> doubts, Way way)
        {
            if (way == Way.Close) Agree(r, doubts);
            Dictionary<Face, List<double>> sizes = new Dictionary<Face, List<double>>();
            foreach (Row x in r)
            {
                if (x.Bare) continue;
                List<double> had;
                if (!sizes.TryGetValue(x.Face, out had)) sizes.Add(x.Face, had = new List<double>());
                had.Add(x.Size);
            }
            foreach (List<Guess> d in doubts)
            {
                Guess best = null;
                foreach (Guess g in d)
                {
                    List<double> had;
                    if (g.Letter.Row != null || best != null && g.Score <= best.Score || !sizes.TryGetValue(g.Sign.Face, out had) || !had.Exists(delegate(double x) { return Math.Abs(g.Size / x - 1) < (way == Way.Close ? 0.05 : 0.015); })) continue;
                    if (g.Error > (way == Way.Close ? Mean : g.Count == 1 ? Same / 2 : Same) * g.Count) continue;
                    bool digit = false, only = true;
                    foreach (Guess x in Chain(g)) { digit |= x.Sign.Text[0] >= '0' && x.Sign.Text[0] <= '9'; only &= "0123456789.,-\u2212\u2013+%".IndexOf(x.Sign.Text[0]) >= 0; }
                    if (digit && only) best = g;
                }
                if (best == null) continue;
                Row n = Compose(Chain(best), 0);
                if (n.Letters.Exists(delegate(Letter l) { return l.Row != null; })) continue;
                foreach (Letter l in n.Letters) l.Row = n;
                r.Add(n);
            }
        }

        // 坐标轴上的数字互相作证：同一种字体、同样大小的至少三处，合起来有四种以上的数字，其中两种不是 0 和 1
        static void Agree(List<Row> r, List<List<Guess>> doubts)
        {
            List<Guess> found = new List<Guess>();
            Dictionary<Guess, int> of = new Dictionary<Guess, int>();
            for (int i = 0; i < doubts.Count && found.Count < 3000; i++)
            {
                Dictionary<Face, Guess> best = new Dictionary<Face, Guess>();
                foreach (Guess g in doubts[i])
                {
                    Guess had;
                    if (g.Letter.Row != null || g.Error > 0.1 * g.Count || best.TryGetValue(g.Sign.Face, out had) && had.Score >= g.Score) continue;
                    bool digit = false, only = true;
                    for (Guess x = g; x != null; x = x.Before) { char c = x.Sign.Text[0]; digit |= c >= '0' && c <= '9'; only &= "0123456789.,-\u2212\u2013+%".IndexOf(c) >= 0; }
                    if (digit && only) best[g.Sign.Face] = g;
                }
                foreach (Guess g in best.Values) { found.Add(g); of.Add(g, i); }
            }
            for (int turn = 0; turn < 8; turn++)
            {
                List<Guess> most = null;
                double score = 0;
                HashSet<string> seen = new HashSet<string>();
                foreach (Guess g in found)
                {
                    if (!seen.Add(g.Sign.Face.GetHashCode() + " " + Math.Round(Math.Log(g.Size) * 100) + " " + Math.Round(g.Angle * 10))) continue;
                    List<Guess> with = found.FindAll(delegate(Guess x) { return x.Sign.Face == g.Sign.Face && Math.Abs(x.Size / g.Size - 1) < 0.04 && Math.Abs(x.Angle - g.Angle) < 0.01; });
                    if (with.Count < 3) continue;
                    HashSet<char> digits = new HashSet<char>();
                    double error = 0, sum = 0;
                    int count = 0;
                    foreach (Guess x in with) { error += x.Error; count += x.Count; sum += x.Score; for (Guess y = x; y != null; y = y.Before) if (char.IsDigit(y.Sign.Text[0])) digits.Add(y.Sign.Text[0]); }
                    bool plain = digits.Contains('0') || digits.Contains('1'), both = digits.Contains('0') && digits.Contains('1');
                    if (error > Mean * count || digits.Count < 4 || digits.Count - (both ? 2 : plain ? 1 : 0) < 2 || most != null && sum <= score) continue;
                    most = with; score = sum;
                }
                if (most == null) return;
                HashSet<int> done = new HashSet<int>();
                foreach (Guess g in most)
                {
                    done.Add(of[g]);
                    Row n = Compose(Chain(g), 0);
                    if (n.Letters.Exists(delegate(Letter l) { return l.Row != null; })) continue;
                    foreach (Letter l in n.Letters) l.Row = n;
                    r.Add(n);
                }
                found.RemoveAll(delegate(Guess g) { return done.Contains(of[g]); });
            }
        }

        static bool HasHan(string s) { foreach (char x in s) if (x >= 0x2E80 && !char.IsSurrogate(x)) return true; return false; }

        static List<List<Guess>> Reversed(List<List<Guess>> a) { a = new List<List<Guess>>(a); a.Reverse(); return a; }

        // 相差多少。Close 沿着轮廓比较，乘以 7 以后和别的两种大致可比
        static double Off(Letter l, Sign s, double angle, Way way)
        {
            if (way != Way.Close) return l.Shape.Distance(s.Shape, angle);
            return 7 * l.Line.Distance(s, angle);
        }

        static void Begin(Letter l, Way way, List<Guess> to)
        {
            double limit = way == Way.Exact ? Same : Alike;
            foreach (KeyValuePair<Face, List<Sign>> f in l.Found)
                foreach (Sign s in f.Value)
                {
                    if (!l.Shape.Near(s.Shape, limit)) continue;
                    List<double> had = new List<double>();
                    foreach (double a in l.Shape.Angles(s.Shape))
                    {
                        double angle = Math.IEEERemainder(a, 2 * Math.PI);
                        if (limit > Same && Math.Abs(Math.IEEERemainder(angle, Math.PI / 2)) > 0.001) continue; // 不同的字体算不准角度
                        double d = Off(l, s, angle, way);
                        if (d > limit || way == Way.Mend && Forced(l, s, d, angle, f.Value) || had.Exists(delegate(double h) { return Math.Abs(Math.IEEERemainder(h - angle, 2 * Math.PI)) < 0.05; })) continue;
                        had.Add(angle);
                        Guess g = new Guess { Letter = l, Sign = s, Angle = angle, Size = l.Shape.Reach / s.Shape.Reach, Error = d + (limit > Same && s.Text[0] > 0x7F && !Joined(s.Text[0]) ? 0.05 : 0), Count = 1, Firm = s.Plain ? 0 : 1, Sure = d > Same ? 0 : 1, Odd = Guess.Rare(s) };
                        Place(g);
                        g.X0 = g.X; g.Y0 = g.Y;
                        to.Add(g);
                    }
                }
        }

        // 汉字不要凑成 Œ 之类的字母；明明更像另一个字母（N 的边缘裁掉了一点）时，也不要凑成这一个
        static bool Forced(Letter l, Sign s, double d, double angle, List<Sign> signs)
        {
            char c = s.Text[0];
            if (d <= 0.1) return false;
            if (c > 0x7E && !Joined(c) && Tailed.IndexOf(c) < 0) return true;
            return signs.Exists(delegate(Sign x) { return !x.Plain && x.Text.Length == 1 && x.Text[0] < 0x7F && char.IsLetterOrDigit(x.Text[0]) && char.ToUpperInvariant(x.Text[0]) != char.ToUpperInvariant(c) && Off(l, x, angle, Way.Mend) < 0.85 * d; });
        }

        static Guess Again(Guess o, Letter l)
        {
            Guess g = new Guess { Letter = l, Sign = o.Sign, Angle = o.Angle, Size = l.Shape.Reach / o.Sign.Shape.Reach, Error = o.Error, Count = 1, Firm = o.Firm, Sure = o.Sure, Odd = o.Odd };
            Place(g);
            g.X0 = g.X; g.Y0 = g.Y;
            return g;
        }

        // 由重心推算原点
        static void Place(Guess g)
        {
            double c = Math.Cos(g.Angle) * g.Size, s = Math.Sin(g.Angle) * g.Size;
            g.X = g.Letter.Shape.X - (g.Sign.Shape.X * c - g.Sign.Shape.Y * s);
            g.Y = g.Letter.Shape.Y - (g.Sign.Shape.X * s + g.Sign.Shape.Y * c);
        }

        static void Extend(Guess b, Letter l, Way way, List<Guess> to)
        {
            List<Sign> signs;
            if (!l.Found.TryGetValue(b.Sign.Face, out signs)) return;
            if (Math.Abs(l.Shape.X - b.Letter.Shape.X) + Math.Abs(l.Shape.Y - b.Letter.Shape.Y) > 5 * b.Size) return;
            double c = Math.Cos(b.Angle), s = Math.Sin(b.Angle);
            bool other = way != Way.Exact; // 别的字体，大小和位置也只是接近
            foreach (Sign x in signs)
            {
                double size = l.Shape.Reach / x.Shape.Reach;
                if (Math.Abs(size / b.Size - 1) > (!other ? 0.04 : x.Plain ? 0.3 : 0.13)) continue;
                double gx = l.Shape.X - (x.Shape.X * c - x.Shape.Y * s) * b.Size, gy = l.Shape.Y - (x.Shape.X * s + x.Shape.Y * c) * b.Size;
                double off = (-(gx - b.X0) * s + (gy - b.Y0) * c) / b.Size, gap = ((gx - b.X) * c + (gy - b.Y) * s) / b.Size - b.Sign.Advance;
                if (Math.Abs(off) > (other ? 0.06 : 0.03) || gap < (other ? -0.15 : -0.3) || gap > 1.2) continue;
                double d = Off(l, x, b.Angle, way);
                if (d > (other ? Alike : b.Count == 1 ? Same : 2 * Same)) continue;
                bool sure = d < 2 * Same;
                if (way == Way.Mend && (sure ? Math.Abs(size / b.Size - 1) > 0.04 && !x.Plain : !Joined(x.Text[0]) && (x.Text[0] > 0x17F || !char.IsLetterOrDigit(x.Text[0]) || char.IsDigit(x.Text[0]) && char.IsLetter(b.Sign.Text[0])) || gap > 0.7)) continue;
                if (way == Way.Mend && Forced(l, x, d, b.Angle, signs)) continue;
                Guess g = new Guess { Before = b, Letter = l, Sign = x, Angle = b.Angle, X = gx, Y = gy, X0 = b.X0, Y0 = b.Y0 };
                g.Gap = gap; g.Odd = b.Odd + Guess.Rare(x); g.Count = b.Count + 1; g.Firm = b.Firm + (x.Plain ? 0 : 1); g.Sure = b.Sure + (sure ? 1 : 0); g.Error = b.Error + d + Math.Abs(off) + (other && x.Text[0] > 0x7F && !Joined(x.Text[0]) ? 0.05 : 0);
                g.Size = other && x.Plain || way == Way.Mend && !sure ? b.Size : (b.Size * b.Count + size) / g.Count;
                to.Add(g);
            }
        }

        static void Keep(List<Guess> now, List<Row> to, List<List<Guess>> doubts, Way way)
        {
            Guess best = null;
            foreach (Guess g in now) if (best == null || g.Score > best.Score) best = g;
            if (best == null) return;
            if (way == Way.Close)
            {
                if (best.Count < 3 || best.Firm < 2 || best.Error > Mean * best.Count) { doubts.Add(now.FindAll(delegate(Guess g) { return g.Count == best.Count; })); return; }
            }
            else if (best.Sure * 2 < best.Count) return;
            else if (best.Firm == 0) { doubts.Add(now.FindAll(delegate(Guess g) { return g.Count == best.Count; })); return; }
            else if (!Library.Usual(best.Sign.Face) && (!best.Sign.Face.Known && (best.Count < 3 || best.Firm < 2) || way == Way.Exact && best.Error > Same / 2 * best.Count)) return; // 少见的字体里什么形状都有，一两个不算
            foreach (Row r in Split(best)) { foreach (Letter l in r.Letters) l.Row = r; to.Add(r); }
        }

        // Cambria Math 里专门的斜体、粗体字母，换成普通字母加上斜体、粗体，才好改；和别的字分成几段
        static List<Row> Split(Guess best)
        {
            List<Row> r = new List<Row>();
            List<Guess> now = new List<Guess>();
            int look = 0;
            List<Guess> line = Chain(best);
            double wide = Usual(line);
            foreach (Guess g in line)
            {
                string plain;
                int k = Plainly(g.Sign.Text, out plain);
                // 隔得很开的是另一段，例如一排坐标刻度
                if (now.Count > 0 && (k != look || g.Gap - wide > 0.7)) { r.Add(Compose(now, look)); now = new List<Guess>(); }
                now.Add(g); look = k;
            }
            r.Add(Compose(now, look));
            return r;
        }

        static List<Guess> Chain(Guess best)
        {
            List<Guess> line = new List<Guess>();
            for (Guess g = best; g != null; g = g.Before) line.Add(g);
            line.Reverse();
            return line;
        }

        // 数学用的字母对应的普通字母。返回 1 粗体、2 斜体、3 粗斜体，0 表示不是
        static int Plainly(string s, out string plain)
        {
            plain = s;
            if (s.Length != 2 || !char.IsSurrogatePair(s, 0)) return 0;
            int c = char.ConvertToUtf32(s, 0) - 0x1D400;
            if (c >= 0x3CE && c < 0x3D8) { plain = ((char)('0' + c - 0x3CE)).ToString(); return 1; }
            if (c < 0 || c >= 156) return 0;
            plain = ((char)((c % 52 < 26 ? 'A' : 'a' - 26) + c % 52)).ToString();
            return c / 52 + 1;
        }

        // 字和字之间平常空多少。加了字符间距时，每两个字之间都空着；有几处不空，就不是（例如 12 < m < 14）
        static double Usual(List<Guess> line)
        {
            List<double> gaps = new List<double>();
            for (int i = 1; i < line.Count; i++) gaps.Add(line[i].Gap);
            gaps.Sort();
            double wide = gaps.Count > 3 ? gaps[gaps.Count / 4] : 0;
            return wide < 0.05 || Math.Abs(wide - line[0].Sign.Face.Space) < 0.01 ? 0 : wide;
        }

        // look 见 Plainly
        static Row Compose(List<Guess> line, int look)
        {
            Guess first = line[0], best = line[line.Count - 1];
            double error = 0;
            foreach (Guess g in line) error += g.Letter.Line != null ? g.Error - (g.Before == null ? 0 : g.Before.Error) : g.Letter.Shape.Distance(g.Sign.Shape, g.Angle);
            Row r = new Row { Face = first.Sign.Face, Family = first.Sign.Face.Family, Size = best.Size, Angle = best.Angle, X = first.X, Y = first.Y, Error = error / line.Count };
            r.Bold = r.Face.Bold || (look & 1) != 0; r.Italic = r.Face.Italic || (look & 2) != 0;
            // 大多数字之间都空着差不多的距离，说明加了字符间距，不是空格
            double space = Math.Max(0.12, r.Face.Space / 2), wide = Usual(line);
            StringBuilder b = new StringBuilder();
            double natural = 0, extra = 0; // 空格比平常宽出来的部分
            int script = Script(line);
            bool odd = false;
            foreach (Guess g in line)
            {
                string plain;
                if (g != first && g.Gap - wide > space) { b.Append(' '); natural += r.Face.Space; extra += g.Gap - wide - r.Face.Space; }
                if (Plainly(g.Sign.Text, out plain) == 0) { plain = Letters(g.Sign, script); odd |= !char.IsLetterOrDigit(plain[0]); }
                b.Append(plain); natural += g.Sign.Advance;
                r.Letters.Add(g.Letter);
            }
            Likely(b, line, r.Error > Same);
            r.Text = b.ToString();
            r.Length = Math.Sqrt((best.X - r.X) * (best.X - r.X) + (best.Y - r.Y) * (best.Y - r.Y)) + best.Sign.Advance * r.Size;
            if (b.Length > 1 && (wide > 0 || r.Error > Same)) r.Spacing = (r.Length / r.Size - natural) / (b.Length - 1); // 字体相同时，差一点是字距微调，PowerPoint 自己会做
            else if (b.Length > 1 && Math.Abs(extra) > 0.1) r.Spacing = extra / (b.Length - 1); // 两端对齐的文字，空格宽窄不一
            if (r.Family == "Cambria Math" && !odd) r.Family = "Cambria"; // 字母、数字是一样的，运算符大小不同
            return r;
        }

        const string Tailed = "\u00EC\u00ED\u00EE\u00EF\u0129\u012B\u012D\u013A\u013C\u013E"; // 带重音的 i 和 l

        // 有些字体里 l、I、1 的形状完全一样，按前后的字决定是哪一个。close：用的是相近的字体，形状本来就不完全一样
        static void Likely(StringBuilder b, List<Guess> line, bool close)
        {
            for (int i = 0, n = 0; i < b.Length; i++)
            {
                char c = b[i], a = i > 0 ? b[i - 1] : ' ', z = i + 1 < b.Length ? b[i + 1] : ' ', want = c;
                if (c == ' ' || char.IsLowSurrogate(c)) continue;
                Guess g = n < line.Count ? line[n] : null;
                n++;
                if (g != null && Tailed.IndexOf(c) >= 0 && g.Letter.Shape.Distance(g.Sign.Shape, g.Angle) > 0.1) { b[i] = 'l'; continue; } // 字体版本不同，l 的写法变了，最像的成了带重音的 i
                if (g == null || c != 'I' && c != 'l' && c != '1') continue;
                if (char.IsLetter(a) && char.IsLower(a) || char.IsLower(z) && char.IsLetter(a)) want = char.IsLower(a) ? 'l' : c == '1' ? 'I' : c;
                else if (char.IsDigit(a) || char.IsDigit(z) || z == '.' && i + 2 < b.Length && char.IsDigit(b[i + 2])) want = '1';
                else if (c == '1' && char.IsLower(z) && !char.IsLetterOrDigit(a) && a != '.') want = 'I';
                if (want == c || g.Sign.Face.Signs == null) continue;
                Sign s = g.Sign.Face.Signs.Find(delegate(Sign x) { return x.Text.Length == 1 && x.Text[0] == want; });
                if (s != null && Math.Abs(s.Advance - g.Sign.Advance) < 0.1 && Math.Abs(s.Shape.X - g.Sign.Shape.X) < 0.05 && Math.Abs(s.Shape.Reach / g.Sign.Shape.Reach - 1) < (close ? 0.12 : 0.03) && (close || s.Shape.Distance(g.Sign.Shape, 0) < Same)) b[i] = want;
            }
        }

        // 外形一样的字母属于哪种文字：看其他字母。0 拉丁，1 希腊，2 西里尔
        static int Script(List<Guess> line)
        {
            int greek = 0, cyrillic = 0, latin = 0;
            foreach (Guess g in line)
            {
                char c = g.Sign.Text[0];
                if (Alikes.Exists(delegate(string x) { return x.IndexOf(c) >= 0; })) continue;
                if (c >= 0x400 && c < 0x500) cyrillic++; else if (c >= 0x370 && c < 0x400) greek++; else if (char.IsLetter(c)) latin++;
            }
            return cyrillic > latin ? 2 : greek > latin && greek > 1 ? 1 : 0;
        }

        // 外形相同的字母，依次是拉丁、希腊、西里尔，空格表示没有
        static readonly List<string> Alikes = new List<string> { "AΑА", "BΒВ", "C С", "EΕЕ", "HΗН", "IΙІ", "J Ј", "KΚК", "MΜМ", "NΝ ", "OΟО", "PΡР", "S Ѕ", "TΤТ", "XΧХ", "YΥ ", "ZΖ ", "a а", "c с", "e е", "i і", "j ј", "oοо", "p р", "s ѕ", "vν ", "x х", "y у" };

        static bool Joined(char c) { return c >= 0xFB00 && c <= 0xFB04; } // fi、fl 等连字

        // 只有箭头、方块之类的图形
        static bool Figure(string s)
        {
            foreach (char c in s) if (c != ' ' && !(c >= 0x2190 && c < 0x2BFF && c != 0x2212)) return false;
            return true;
        }

        static string Letters(Sign s, int script)
        {
            if (Joined(s.Text[0])) return new string[] { "ff", "fi", "fl", "ffi", "ffl" }[s.Text[0] - 0xFB00];
            foreach (string x in Alikes) if (s.Text.Length == 1 && x.IndexOf(s.Text[0]) >= 0) return x[script] == ' ' ? s.Text : x[script].ToString();
            return s.Text;
        }

        // ---------- 连成一行 ----------

        // b 能不能接在 a 后面。main 是这一行里正常大小的文字。0 不能，1 同一条基线，2 上下标
        static int Joins(Row main, Row a, Row b)
        {
            if (Math.Abs(Math.IEEERemainder(a.Angle - b.Angle, 2 * Math.PI)) > 0.03 || !b.First.Follows(a.Last)) return 0;
            double c = Math.Cos(main.Angle), s = Math.Sin(main.Angle), size = main.Size;
            double gap = ((b.X - a.X) * c + (b.Y - a.Y) * s - a.Length) / size, down = (-(b.X - main.X) * s + (b.Y - main.Y) * c) / size, ratio = b.Size / size;
            if (gap < -0.35 || gap > 0.7) return 0;
            if (Math.Abs(down) < 0.04 && ratio > 0.9 && ratio < 1.1) return 1;
            return ratio > 0.4 && ratio < 0.9 && down > -0.7 && down < 0.5 && gap < 0.3 ? 2 : 0;
        }

        static List<List<Row>> Lines(List<Row> rows)
        {
            List<List<Row>> r = new List<List<Row>>();
            List<Row> now = null;
            Row main = null;
            foreach (Row x in rows)
            {
                int how = now == null ? 0 : Joins(main, now[now.Count - 1], x);
                if (how == 0) { r.Add(now = new List<Row>()); main = x; }
                now.Add(x);
                if (how == 1 && !x.Bare) main = x;
            }
            return r;
        }

        // 量出来的字号有一点误差，相差不到 1% 的统一成一样大
        static void Even(List<Row> rows)
        {
            List<Row> all = new List<Row>(rows);
            all.Sort(delegate(Row a, Row b) { return a.Size.CompareTo(b.Size); });
            for (int i = 0, j; i < all.Count; i = j)
            {
                double sum = 0, n = 0;
                for (j = i; j < all.Count && all[j].Size < all[i].Size * 1.01; j++) { sum += all[j].Size * all[j].Letters.Count; n += all[j].Letters.Count; }
                for (int k = i; k < j; k++) all[k].Size = sum / n;
            }
        }

        // ---------- 换成文字 ----------

        // xml:space。必须用 xml 这个前缀，否则文件不合规，PowerPoint 打不开
        void Keep(XmlElement e, string value)
        {
            XmlAttribute a = doc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace");
            a.Value = value; e.SetAttributeNode(a);
        }

        void Write(List<Row> line, HashSet<XmlNode> gone)
        {
            Row main = line[0];
            Letter first = main.First;
            List<Letter> all = new List<Letter>();
            foreach (Row r in line) all.AddRange(r.Letters);
            all.Remove(first); all.Insert(0, first);
            Affine up;
            XmlNode at = Common(all, out up);
            Affine back = up.Inverse(), m = back * Affine.Move(main.X, main.Y) * Affine.Turn(main.Angle * 180 / Math.PI);
            double k = Math.Sqrt(Math.Abs(back.Det)), c = Math.Cos(main.Angle), s = Math.Sin(main.Angle);
            XmlElement t = doc.CreateElement("text", Svg);
            t.SetAttribute("transform", new Affine(m.A / k, m.B / k, m.C / k, m.D / k, m.E, m.F).ToString());
            t.SetAttribute("x", "0"); t.SetAttribute("y", "0");
            Keep(t, "preserve");
            t.SetAttribute("style", "stroke:none;text-anchor:start;text-decoration:none;word-spacing:0");
            double level = 0;
            for (int i = 0; i < line.Count; i++)
            {
                Row r = line[i], a = i > 0 ? line[i - 1] : null;
                XmlElement p = line.Count == 1 ? t : doc.CreateElement("tspan", Svg);
                if (p != t) t.AppendChild(p);
                double down = (-(r.X - main.X) * s + (r.Y - main.Y) * c) * k, gap = a == null ? 0 : ((r.X - a.X) * c + (r.Y - a.Y) * s - a.Length) / a.Size;
                if (Math.Abs(down) < 0.04 * main.Size * k) down = 0;
                if (Math.Abs(down - level) > 0.001 * main.Size * k) { p.SetAttribute("dy", Text(down - level)); level = down; }
                p.SetAttribute("style", (p == t ? p.GetAttribute("style") + ";" : "") + "font-family:'" + r.Family.Replace("'", "") + "';font-size:" + Text(r.Size * k) + "px;font-weight:" + (r.Bold ? "bold" : "normal") + ";font-style:" + (r.Italic ? "italic" : "normal")
                    + ";letter-spacing:" + (Math.Abs(r.Spacing) > 0.012 ? Text(r.Spacing * r.Size * k) : "0") + ";fill:" + r.First.Color + ";fill-opacity:" + r.First.Alpha);
                p.InnerText = (gap > Math.Max(0.12, a == null ? 0 : a.Face.Space / 2) ? " " : "") + r.Text;
                foreach (Letter l in r.Letters) gone.Add(l.E);
            }
            at.ParentNode.InsertBefore(t, at);
        }

        // ---------- 认不出来的 ----------

        // 一个挨着一个、大小差不多的轮廓，多半是文字。已经认出来的不算
        static List<List<Letter>> Words(List<Letter> all)
        {
            List<List<Letter>> r = new List<List<Letter>>();
            List<Letter> now = new List<Letter>();
            double tall = 0;
            foreach (Letter l in all)
            {
                Letter a = now.Count == 0 ? null : now[now.Count - 1];
                if (a != null && l.Row == null && l.Paired(a))
                {
                    double most = Math.Max(tall, l.Tall), dx = Math.Max(0, Math.Max(l.L - a.R, a.L - l.R)), dy = Math.Max(0, Math.Max(l.T - a.B, a.T - l.B));
                    if (Math.Sqrt(dx * dx + dy * dy) < 0.6 * most && l.Tall < 6 * tall && tall < 12 * l.Tall) { now.Add(l); tall = most; continue; }
                }
                if (Wordy(now)) r.Add(now);
                now = new List<Letter>(); tall = 0;
                if (l.Row == null) { now.Add(l); tall = l.Tall; }
            }
            if (Wordy(now)) r.Add(now);
            return r;
        }

        // 不管是哪种字体，字母的样子总是差不多的；图标、箭头和什么字都不像。汉字的笔画多，近似方形
        static double Resembles(Letter l, List<Face> faces)
        {
            double best = 9;
            foreach (Face f in faces)
                foreach (Sign s in f.Signs)
                    if (!s.Plain && Math.Abs(s.Shape.C11 / l.Shape.C11 - 1) < 0.3 && l.Shape.Near(s.Shape, 0.3)) foreach (double a in l.Shape.Angles(s.Shape)) if ((best = Math.Min(best, l.Shape.Distance(s.Shape, a))) < 0.15) return best; // 够像了
            return best;
        }

        // 至少一半有弯曲或者转折，像是字，而且不能都是一样的图形（例如一排星形、方块）。画在一起的普通路径要求更严：三个以上，排成一行
        static bool Wordy(List<Letter> w)
        {
            bool used = w.Count > 0 && w[0].E.LocalName == "use"; // 重复使用的字形，基本可以肯定是文字
            if (w.Count < (used ? 2 : 3) || !used && (!Straight(w) || Rough(w))) return false;
            int rich = 0;
            List<Moments> kinds = new List<Moments>();
            foreach (Letter l in w)
            {
                if (l.Shape.Sides < 6 || l.Shape.C11 < 0.17 || l.Like > 0.2 || Solid(l.Shape)) continue;
                rich++;
                if (!kinds.Exists(delegate(Moments m) { return Math.Abs(m.C11 / l.Shape.C11 - 1) < 0.01 && m.Near(l.Shape, 0.01); })) kinds.Add(l.Shape);
            }
            return rich * 2 >= w.Count && (kinds.Count > rich / 4 && kinds.Count > 1 || rich == 1 && w.Count == 2);
        }

        // 实心的长方形、圆角长方形、椭圆，不管怎么转、怎么拉长：柱子、横条、圆点，不是字母
        static bool Solid(Moments m) { return m.C11 * m.C11 * (1 - m.A20 * m.A20 - m.B20 * m.B20) < 0.0305; } // 长方形是 1/36，椭圆是 1/39.5，再放宽一成

        // 地图上相邻的国家也挨在一起，但是边界曲折，底边对不齐
        static bool Rough(List<Letter> w)
        {
            int rough = 0, most = 0;
            foreach (Letter l in w)
            {
                if (l.Shape.Sides > 90 || l.Shape.Sides > 16 && l.Data.IndexOfAny(new char[] { 'C', 'Q', 'S', 'T', 'A' }) < 0) rough++;
                int same = 0;
                foreach (Letter o in w) if (Math.Abs(o.B - l.B) < 0.05 * Math.Max(l.B - l.T, o.B - o.T)) same++;
                most = Math.Max(most, same);
            }
            return rough * 3 >= w.Count && (w.Count < 4 || most * 2 < w.Count);
        }

        // 横着或者竖着排成一行：都不超出最大的那个字太多
        static bool Straight(List<Letter> w)
        {
            Letter a = w[0], b = w[0];
            foreach (Letter l in w) { if (l.B - l.T > a.B - a.T) a = l; if (l.R - l.L > b.R - b.L) b = l; }
            double h = a.B - a.T, v = b.R - b.L;
            return w.TrueForAll(delegate(Letter l) { return l.T > a.T - 0.4 * h && l.B < a.B + 0.4 * h; }) || w.TrueForAll(delegate(Letter l) { return l.L > b.L - 0.4 * v && l.R < b.R + 0.4 * v; });
        }

        void Glue(List<Letter> w, HashSet<XmlNode> gone)
        {
            Letter first = w[0];
            Affine up;
            XmlNode at = Common(w, out up);
            Affine back = up.Inverse();
            StringBuilder d = new StringBuilder();
            foreach (Letter l in w)
            {
                Affine m = back * l.At;
                double x = 0;
                d.Append(Outline.Change(l.Data, delegate(double v, int i) { if (i % 2 == 0) { x = v; return ""; } double[] p = m.At(x, v); return p[0].ToString("0.########", System.Globalization.CultureInfo.InvariantCulture) + " " + p[1].ToString("0.########", System.Globalization.CultureInfo.InvariantCulture); }));
                gone.Add(l.E);
            }
            XmlElement e = doc.CreateElement("path", Svg);
            e.SetAttribute("d", d.ToString());
            e.SetAttribute("style", "stroke:none;fill:" + first.Color + ";fill-opacity:" + first.Alpha + ";fill-rule:" + (Look(first.E, first.Source, "fill-rule") ?? "nonzero"));
            at.ParentNode.InsertBefore(e, at);
        }

        // 字母分在几个组里时，放到共同的上一层，免得被第一个组的裁剪区截掉。返回第一个字母所在的、最外面的那个组
        XmlNode Common(List<Letter> w, out Affine up)
        {
            XmlNode at = w[0].E;
            up = w[0].Up;
            for (XmlElement g = at.ParentNode as XmlElement; g != null && g != doc.DocumentElement && !w.TrueForAll(delegate(Letter l) { return Within(l.E, g); }); g = g.ParentNode as XmlElement)
            {
                foreach (string name in new string[] { "clip-path", "mask", "filter", "opacity" })
                {
                    string v = Own(g, name);
                    if (v != null && v != "none" && w[0].Within.Contains(name + v)) return at; // 真的裁掉或者改变了这些字，见 Collect
                }
                Affine own = Affine.Parse(g.GetAttribute("transform"));
                if (Math.Abs(own.Det) < 1e-12) break;
                up = up * own.Inverse(); at = g;
            }
            return at;
        }

        static bool Within(XmlNode e, XmlNode g) { for (; e != null; e = e.ParentNode) if (e == g) return true; return false; }
    }
}
