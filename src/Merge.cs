// 合并点的几何计算，用 .NET Framework 自带的几何功能，放在后台线程里算。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Media;
using System.Windows.Threading;
using Point = System.Windows.Point;

namespace PptSvgEditable
{
    sealed class Merge
    {
        const int Budget = 20000; // 每张图最多用的毫秒数
        readonly Stopwatch used = new Stopwatch();
        readonly double tolerance;
        readonly string digits;

        /// <param name="size">画布的大小，决定计算精度。</param>
        public Merge(double size)
        {
            tolerance = size / 50000;
            digits = "0." + new string('#', Math.Max(2, Math.Min(9, 6 - (int)Math.Ceiling(Math.Log10(size)))));
        }

        // 一个点的填充或边线
        sealed class Piece
        {
            public Paint.Mark Mark;
            public int Part, Ink; // Part：0 填充，1 边线，2 两者颜色相同，合在一起
            public Geometry Shape;
            public double Round { get { return Mark.Data != null || Part == 1 ? 0 : Mark.Radius + (Part == 2 ? Mark.Kind.Weight / 2 : 0); } }
        }

        // 按位置分格，用来快速找到相邻的点
        sealed class Grid
        {
            readonly Dictionary<long, List<int>> cells = new Dictionary<long, List<int>>();
            readonly double size;
            public Grid(double size) { this.size = size; }

            public IEnumerable<long> Cells(Paint.Mark m)
            {
                for (long x = (long)Math.Floor(m.L / size); x <= (long)Math.Floor(m.R / size); x++)
                    for (long y = (long)Math.Floor(m.T / size); y <= (long)Math.Floor(m.B / size); y++) yield return x * 4000037 + y;
            }

            public void Add(Paint.Mark m, int i)
            {
                foreach (long c in Cells(m))
                {
                    List<int> l;
                    if (!cells.TryGetValue(c, out l)) cells.Add(c, l = new List<int>());
                    l.Add(i);
                }
            }

            public List<int> Near(Paint.Mark m)
            {
                HashSet<int> r = new HashSet<int>();
                foreach (long c in Cells(m)) { List<int> l; if (cells.TryGetValue(c, out l)) r.UnionWith(l); }
                return new List<int>(r);
            }
        }

        static Grid Sort(List<Paint.Mark> marks)
        {
            double size = 1e-9;
            foreach (Paint.Mark m in marks) size = Math.Max(size, Math.Max(m.R - m.L, m.B - m.T));
            Grid g = new Grid(size);
            for (int i = 0; i < marks.Count; i++) g.Add(marks[i], i);
            return g;
        }

        /// <summary>
        /// 不同种类的半透明图形交错叠放时，按种类合并会改变上下层次。这里分成若干层，从下往上画出来和原来完全一样：
        /// 每个图形放进同一种类里最靠下、又在它盖住的所有图形之上的那一层。返回每个图形的层号；没有这种情况返回 null。
        /// </summary>
        public static int[] Levels(List<Paint.Mark> run, List<Paint.Kind> kinds)
        {
            Dictionary<Paint.Kind, int> order = new Dictionary<Paint.Kind, int>(); // 平常合并时先画哪一种
            Dictionary<Paint.Kind, int> tops = new Dictionary<Paint.Kind, int>();
            foreach (Paint.Mark m in run)
            {
                if (!tops.ContainsKey(m.Kind.Top)) tops.Add(m.Kind.Top, tops.Count);
                if (!order.ContainsKey(m.Kind)) order.Add(m.Kind, tops[m.Kind.Top] * 100000 + order.Count);
            }
            if (order.Count == 1) return null;
            Grid grid = Sort(run);
            int[] at = new int[run.Count];
            Dictionary<Paint.Kind, List<int>> of = new Dictionary<Paint.Kind, List<int>>();
            bool mixed = false;
            for (int i = 0; i < run.Count; i++)
            {
                Paint.Mark m = run[i];
                int above = -1;
                foreach (int j in grid.Near(m))
                {
                    if (j >= i || at[j] <= above && mixed || !m.Hits(run[j])) continue;
                    above = Math.Max(above, at[j]);
                    if (!mixed && order[m.Kind] < order[run[j].Kind] && !(m.Kind.Opaque && run[j].Kind.Opaque)) mixed = true;
                }
                List<int> own;
                if (!of.TryGetValue(m.Kind, out own)) of.Add(m.Kind, own = new List<int>());
                int n = own.BinarySearch(above + 1);
                if (n < 0) n = ~n;
                if (n == own.Count) { own.Add(kinds.Count); kinds.Add(m.Kind); }
                at[i] = own[n];
            }
            return mixed ? at : null;
        }

        /// <summary>同一层的图形写成一条路径。</summary>
        public string[] Paths(List<Paint.Mark> run, int[] at, int levels)
        {
            StringBuilder[] r = new StringBuilder[levels];
            for (int i = 0; i < levels; i++) r[i] = new StringBuilder();
            for (int i = 0; i < run.Count; i++) Append(r[at[i]], run[i]);
            return Array.ConvertAll(r, delegate(StringBuilder s) { return s.ToString(); });
        }

        /// <summary>把重叠的点分到不同的路径里，每条路径内互不重叠。用于半透明的点（叠加处颜色更深，不能求并集），或者本来就不重叠的点。</summary>
        public List<string> Apart(List<Paint.Mark> marks)
        {
            Grid grid = Sort(marks);
            int[] at = new int[marks.Count];
            List<StringBuilder> r = new List<StringBuilder>();
            for (int i = 0; i < marks.Count; i++)
            {
                HashSet<int> taken = new HashSet<int>();
                foreach (int j in grid.Near(marks[i])) if (j < i && marks[i].Hits(marks[j])) taken.Add(at[j]);
                int n = 0;
                while (taken.Contains(n)) n++;
                at[i] = n;
                if (n == r.Count) r.Add(new StringBuilder());
                Append(r[n], marks[i]);
            }
            return r.ConvertAll(delegate(StringBuilder s) { return s.ToString(); });
        }

        void Append(StringBuilder s, Paint.Mark m)
        {
            if (m.Data != null) { s.Append(Short(m.Data)); return; }
            string r = m.Radius.ToString(digits, CultureInfo.InvariantCulture), a = "A" + r + " " + r + " 0 0 1 ", y = " " + m.Y.ToString(digits, CultureInfo.InvariantCulture);
            string left = (m.X - m.Radius).ToString(digits, CultureInfo.InvariantCulture) + y, right = (m.X + m.Radius).ToString(digits, CultureInfo.InvariantCulture) + y;
            s.Append("M" + left + a + right + a + left + "Z");
        }

        string Short(string path)
        {
            return Regex.Replace(path, @"-?\d+(?:\.\d+)?(?:E[+-]?\d+)?", delegate(Match m) { return double.Parse(m.Value, CultureInfo.InvariantCulture).ToString(digits, CultureInfo.InvariantCulture); });
        }

        /// <summary>
        /// 按颜色分层合并。每层放得下的条件是：某处最终看到的颜色，正是盖住它的最上面一层。所以每一层只需扣掉后画的、属于更低层的点；
        /// 低层可以伸到高层下面，交界处也就没有缝隙。返回每组点的 { 颜色, 路径, 颜色, 路径 … }；半透明、不重叠或者太慢的组返回 null，由 Apart 处理。
        /// </summary>
        public string[][] Overlay(List<Paint.Mark> run, List<List<Paint.Mark>> order)
        {
            string[][] result = new string[order.Count][];
            Dictionary<Paint.Mark, int> group = new Dictionary<Paint.Mark, int>();
            for (int i = 0; i < order.Count; i++) foreach (Paint.Mark m in order[i]) group.Add(m, i);
            Grid grid = Sort(run);
            bool[] solid = new bool[order.Count], crowded = new bool[order.Count];
            for (int i = 0; i < order.Count; i++) solid[i] = order[i].TrueForAll(delegate(Paint.Mark m) { return m.Kind.Opaque && m.Kind.Dash.Length == 0; });
            for (int i = 0; i < run.Count; i++)
            {
                int g = group[run[i]];
                if (crowded[g]) continue;
                foreach (int j in grid.Near(run[i]))
                    if (j > i && group[run[j]] <= g && run[i].Hits(run[j])) { crowded[g] = true; break; }
            }

            List<Piece> pieces = new List<Piece>();
            List<int[]> inks = new List<int[]>(); // 组、颜色
            List<List<int>> of = new List<List<int>>(); // 每个点拆成的各部分
            for (int i = 0; i < run.Count; i++)
            {
                of.Add(new List<int>());
                Paint.Kind k = run[i].Kind;
                if (!solid[group[run[i]]]) continue; // 半透明的点不会完全盖住别的点
                for (int part = 0; part < 2; part++)
                {
                    int color = part == 0 ? k.Fill : k.Edge;
                    if (color < 0 || (part == 1 && k.Fill == k.Edge)) continue;
                    Piece p = new Piece(); p.Mark = run[i]; p.Part = part == 0 && k.Fill == k.Edge ? 2 : part;
                    p.Ink = inks.FindIndex(delegate(int[] x) { return x[0] == group[run[i]] && x[1] == color; });
                    if (p.Ink < 0) { p.Ink = inks.Count; inks.Add(new int[] { group[run[i]], color }); }
                    of[i].Add(pieces.Count); pieces.Add(p);
                }
            }
            // 层的先后：先按组，组内按出现的顺序
            List<int> rank = new List<int>();
            for (int i = 0; i < inks.Count; i++) rank.Add(i);
            rank.Sort(delegate(int a, int b) { return inks[a][0] != inks[b][0] ? inks[a][0].CompareTo(inks[b][0]) : a.CompareTo(b); });
            int[] level = new int[inks.Count];
            for (int i = 0; i < rank.Count; i++) level[rank[i]] = i;

            List<int> work = new List<int>();
            for (int i = 0; i < pieces.Count; i++) if (crowded[inks[pieces[i].Ink][0]]) work.Add(i);
            if (work.Count == 0) return result;
            Dictionary<Paint.Mark, int> index = new Dictionary<Paint.Mark, int>();
            for (int i = 0; i < run.Count; i++) index.Add(run[i], i);

            used.Start();
            bool done = Spread(work.Count, delegate(int w)
            {
                Piece p = pieces[work[w]];
                int own = index[p.Mark];
                List<Piece> over = new List<Piece>();
                foreach (int j in grid.Near(p.Mark))
                {
                    if (j < own || (j > own && !p.Mark.Hits(run[j]))) continue;
                    foreach (int n in of[j]) if (n > work[w] && level[pieces[n].Ink] < level[p.Ink]) over.Add(pieces[n]);
                }
                p.Shape = Visible(p, over);
            });

            // 每一层里互相重叠的部分求并集
            List<List<Piece>> heaps = new List<List<Piece>>();
            if (done) for (int i = 0; i < inks.Count; i++) if (crowded[inks[i][0]]) heaps.AddRange(Heaps(pieces.FindAll(delegate(Piece p) { return p.Ink == i && p.Shape != null; })));
            string[] paths = new string[heaps.Count];
            done = done && Spread(heaps.Count, delegate(int h) { paths[h] = Union(heaps[h]); });
            used.Stop();
            if (!done) return result;

            StringBuilder[] all = new StringBuilder[inks.Count];
            for (int h = 0; h < heaps.Count; h++)
            {
                int ink = heaps[h][0].Ink;
                if (all[ink] == null) all[ink] = new StringBuilder();
                all[ink].Append(paths[h]);
            }
            for (int g = 0; g < order.Count; g++)
            {
                if (!solid[g] || !crowded[g]) continue;
                List<string> r = new List<string>();
                foreach (int i in rank) if (inks[i][0] == g && all[i] != null) { r.Add(inks[i][1].ToString(CultureInfo.InvariantCulture)); r.Add(all[i].ToString()); }
                result[g] = r.ToArray();
            }
            return result;
        }

        Geometry Draw(Piece p)
        {
            Paint.Mark m = p.Mark;
            Paint.Kind k = m.Kind;
            if (m.Data == null)
            {
                Point c = new Point(m.X, m.Y);
                if (p.Part != 1) return new EllipseGeometry(c, p.Round, p.Round);
                double a = m.Radius + k.Weight / 2, b = m.Radius - k.Weight / 2;
                Geometry disc = new EllipseGeometry(c, a, a);
                return b <= 0 ? disc : Geometry.Combine(disc, new EllipseGeometry(c, b, b), GeometryCombineMode.Exclude, null, tolerance, ToleranceType.Absolute);
            }
            Geometry fill = Geometry.Parse((k.EvenOdd ? "F0" : "F1") + m.Data);
            if (p.Part == 0) return fill;
            Pen pen = new Pen(Brushes.Black, k.Weight);
            pen.StartLineCap = pen.EndLineCap = k.Cap == "round" ? PenLineCap.Round : k.Cap == "square" ? PenLineCap.Square : PenLineCap.Flat;
            pen.LineJoin = k.Join == "round" ? PenLineJoin.Round : k.Join == "bevel" ? PenLineJoin.Bevel : PenLineJoin.Miter;
            pen.MiterLimit = Math.Max(1, k.Miter);
            Geometry line = fill.GetWidenedPathGeometry(pen, tolerance, ToleranceType.Absolute);
            return p.Part == 1 ? line : Geometry.Combine(fill, line, GeometryCombineMode.Union, null, tolerance, ToleranceType.Absolute);
        }

        // 扣掉盖在上面的部分；整个被盖住时返回 null
        Geometry Visible(Piece p, List<Piece> over)
        {
            foreach (Piece o in over)
                if (o.Round > 0 && p.Mark.Data == null)
                {
                    double dx = o.Mark.X - p.Mark.X, dy = o.Mark.Y - p.Mark.Y, r = p.Mark.Radius + (p.Part > 0 ? p.Mark.Kind.Weight / 2 : 0);
                    if (Math.Sqrt(dx * dx + dy * dy) + r <= o.Round) return null;
                }
            Geometry g = Draw(p);
            foreach (Piece o in over)
            {
                if (g.IsEmpty()) return null;
                Geometry cover = Draw(o);
                if (g.Bounds.IntersectsWith(cover.Bounds)) g = Geometry.Combine(g, cover, GeometryCombineMode.Exclude, null, tolerance, ToleranceType.Absolute);
            }
            if (g.IsEmpty()) return null;
            g.Freeze();
            return g;
        }

        // 互相碰到的分在一堆
        static List<List<Piece>> Heaps(List<Piece> pieces)
        {
            List<Paint.Mark> marks = pieces.ConvertAll(delegate(Piece p) { return p.Mark; });
            Grid grid = Sort(marks);
            bool[] seen = new bool[pieces.Count];
            List<List<Piece>> r = new List<List<Piece>>();
            for (int i = 0; i < pieces.Count; i++)
            {
                if (seen[i]) continue;
                seen[i] = true;
                List<Piece> heap = new List<Piece>();
                Queue<int> next = new Queue<int>();
                next.Enqueue(i);
                while (next.Count > 0)
                {
                    int a = next.Dequeue();
                    heap.Add(pieces[a]);
                    foreach (int b in grid.Near(marks[a])) if (!seen[b] && marks[a].Hits(marks[b])) { seen[b] = true; next.Enqueue(b); }
                }
                r.Add(heap);
            }
            return r;
        }

        // 两两合并，直到剩下一个
        string Union(List<Piece> heap)
        {
            List<Geometry> g = heap.ConvertAll(delegate(Piece p) { return p.Shape; });
            while (g.Count > 1)
            {
                List<Geometry> half = new List<Geometry>();
                for (int i = 0; i < g.Count; i += 2)
                    half.Add(i + 1 == g.Count ? g[i] : Geometry.Combine(g[i], g[i + 1], GeometryCombineMode.Union, null, tolerance, ToleranceType.Absolute));
                g = half;
                if (late) return "";
            }
            // 只有一个点时没有求过并集，它自己也可能有重叠，例如“+”号的两笔
            PathGeometry one = heap.Count == 1 && heap[0].Mark.Data != null ? g[0].GetOutlinedPathGeometry(tolerance, ToleranceType.Absolute) : PathGeometry.CreateFromGeometry(g[0]);
            string s = one.ToString(CultureInfo.InvariantCulture);
            return Short(s.StartsWith("F") ? s.Substring(2) : s);
        }

        volatile bool late;

        // 分给几个线程做；超时、出错都返回 false。线程用完要关掉各自的消息循环，否则会一直占着资源
        bool Spread(int count, Action<int> step)
        {
            int next = -1, left = Budget - (int)used.ElapsedMilliseconds;
            bool failed = false;
            Thread[] all = new Thread[Math.Max(1, Math.Min(6, Environment.ProcessorCount - 2))];
            for (int i = 0; i < all.Length; i++)
            {
                all[i] = new Thread(delegate()
                {
                    try { for (int n = Interlocked.Increment(ref next); n < count && !late && !failed; n = Interlocked.Increment(ref next)) step(n); }
                    catch (Exception) { failed = true; }
                    finally { Dispatcher.CurrentDispatcher.InvokeShutdown(); }
                });
                all[i].IsBackground = true; all[i].Start();
            }
            Stopwatch w = Stopwatch.StartNew();
            foreach (Thread t in all) if (!t.Join(Math.Max(0, left - (int)w.ElapsedMilliseconds))) late = true;
            return !late && !failed;
        }
    }
}
