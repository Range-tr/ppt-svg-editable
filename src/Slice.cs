// 有的软件（例如 Figma 导出 SVG 时）把一整行字合成一条路径。先拆成一个字一条，再交给 Read.cs 去认；认不出来的合回一条，样子不变。
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        sealed class Slice { public XmlElement Whole; public List<XmlElement> Parts = new List<XmlElement>(); }

        // 路径里连在一起的一块：最外面的一圈，加上它里面的洞
        sealed class Lump
        {
            public List<string> Data = new List<string>();
            public List<double[]> Lines = new List<double[]>();
            public double L = double.MaxValue, T = double.MaxValue, R = double.MinValue, B = double.MinValue;
            public double Area; // 第一圈的面积，正负是方向
            public bool Block;  // 方块，不是字母
            public double W { get { return R - L; } }
            public double H { get { return B - T; } }

            public Lump(string d)
            {
                Data.Add(d); Lines = Moments.Parts(d, Affine.Identity);
                foreach (double[] p in Lines) for (int i = 0; i < 8; i += 6) { L = Math.Min(L, p[i]); R = Math.Max(R, p[i]); T = Math.Min(T, p[i + 1]); B = Math.Max(B, p[i + 1]); }
            }

            public void Add(Lump o)
            {
                Data.AddRange(o.Data); Lines.AddRange(o.Lines);
                L = Math.Min(L, o.L); R = Math.Max(R, o.R); T = Math.Min(T, o.T); B = Math.Max(B, o.B);
            }

            public void Measure()
            {
                double s = 0, l = L, t = T, r = R, b = B;
                foreach (double[] p in Lines) // 先算弦，再加上曲线鼓出来的部分
                {
                    double x1 = p[2] - p[0], y1 = p[3] - p[1], x2 = p[4] - p[0], y2 = p[5] - p[1], x3 = p[6] - p[0], y3 = p[7] - p[1];
                    s += (p[0] * p[7] - p[6] * p[1]) / 2 - 0.15 * (x1 * (-y2 - y3) + x2 * (y1 - 2 * y3) + x3 * (y1 + 2 * y2));
                    for (double k = 0.125; k < 1; k += 0.125) // L、R 只看了端点
                    {
                        double u = 1 - k, x = p[0] + 3 * u * u * k * x1 + 3 * u * k * k * x2 + k * k * k * x3, y = p[1] + 3 * u * u * k * y1 + 3 * u * k * k * y2 + k * k * k * y3;
                        l = Math.Min(l, x); r = Math.Max(r, x); t = Math.Min(t, y); b = Math.Max(b, y);
                    }
                }
                double[] a = Lines[0], z = Lines[Lines.Count - 1];
                Area = s + (z[6] * a[1] - z[7] * a[0]) / 2;
                Block = Math.Abs(Area) > 0.95 * (r - l) * (b - t) && r - l > 0.4 * (b - t) && r - l < 2.5 * (b - t);
                L = l; T = t; R = r; B = b;
            }

            // 整个在 o 里面
            public bool In(Lump o)
            {
                double e = 1e-6 * (o.W + o.H);
                if (L < o.L - e || R > o.R + e || T < o.T - e || B > o.B + e) return false;
                return o.Holds(Lines[0][0], Lines[0][1]);
            }

            // 描出来的轮廓，边角常常正好碰在一起，所以看多数的点
            public bool Within(Lump o)
            {
                double e = 0.1 * Math.Min(W, H);
                if (L < o.L - e || R > o.R + e || T < o.T - e || B > o.B + e) return false;
                int yes = 0, all = 0;
                for (int i = 0; i < Lines.Count; i += 1 + Lines.Count / 9, all++)
                {
                    double[] p = Lines[i];
                    if (o.Holds((p[0] + 3 * p[2] + 3 * p[4] + p[6]) / 8, (p[1] + 3 * p[3] + 3 * p[5] + p[7]) / 8)) yes++;
                }
                return yes * 2 > all;
            }

            bool Holds(double x, double y)
            {
                bool inside = false;
                foreach (double[] p in Lines)
                {
                    double ax = p[0], ay = p[1];
                    for (int k = 1; k <= 4; k++) // 曲线分成四段直线，够准了
                    {
                        double t = k / 4.0, u = 1 - t, bx = u * u * u * p[0] + 3 * u * u * t * p[2] + 3 * u * t * t * p[4] + t * t * t * p[6], by = u * u * u * p[1] + 3 * u * u * t * p[3] + 3 * u * t * t * p[5] + t * t * t * p[7];
                        if (ay > y != by > y && x < (bx - ax) * (y - ay) / (by - ay) + ax) inside = !inside;
                        ax = bx; ay = by;
                    }
                }
                return inside;
            }
        }

        // 拆开的路径。原来的元素先拿掉，最后由 Rejoin 决定要不要放回去
        void Cuts(List<Slice> r)
        {
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement e in doc.GetElementsByTagName("path", Svg)) all.Add(e);
            if (all.Count > 20000) return;
            int total = 0;
            foreach (XmlElement e in all)
            {
                string d = e.GetAttribute("d");
                if (d.Length < 60 || d.Length > 300000 || d.IndexOfAny(new char[] { 'M', 'm' }, 1) < 0) continue;
                if (Unseen(e)) continue;
                string fill = Style(e, "fill") ?? "black", stroke = Style(e, "stroke") ?? "none";
                if (fill == "none" || fill.StartsWith("url") || stroke != "none" && Unit(Style(e, "stroke-width") ?? "1") > 0) continue;
                List<Lump> parts = Apart(Outline.Path(d).Data);
                if (parts == null || parts.Count < 2 || (total += parts.Count) > 5000) continue;
                if (!Lettered(parts)) continue;
                Slice c = new Slice { Whole = e };
                r.Add(c);
                foreach (Lump p in parts)
                {
                    XmlElement x = (XmlElement)e.CloneNode(false);
                    x.RemoveAttribute("id");
                    x.SetAttribute("d", string.Concat(p.Data));
                    e.ParentNode.InsertBefore(x, e);
                    c.Parts.Add(x);
                }
                e.ParentNode.RemoveChild(e);
            }
        }

        // 写在 defs 等定义里，不会直接画出来
        static bool Unseen(XmlElement e)
        {
            for (XmlElement p = e; p != null; p = p.ParentNode as XmlElement) if (Definition(p.LocalName)) return true;
            return false;
        }

        readonly HashSet<XmlElement> traced = new HashSet<XmlElement>(); // Islands 拆出来的部分

        // 把位图描成 SVG 的工具，常把整张图写成一条或几条路径，转换后只有一两个对象。这里按互不相连的部分拆开，挨在一起的字母留作一个对象，每个部分就能单独选中
        void Islands()
        {
            List<XmlElement> all = new List<XmlElement>();
            int drawn = 0, room = 600;
            foreach (XmlElement e in doc.GetElementsByTagName("*", Svg))
            {
                if (!Drawn(e) && e.LocalName != "text" && e.LocalName != "image" && e.LocalName != "use" || Unseen(e)) continue;
                if (++drawn > 12) return; // 已经分成很多部分了
                if (e.LocalName == "path") all.Add(e);
            }
            System.Windows.Rect paper = all.Count == 0 ? System.Windows.Rect.Empty : Page();
            if (paper.IsEmpty) return;
            foreach (XmlElement e in all)
            {
                string fill = Style(e, "fill") ?? "black", stroke = Style(e, "stroke") ?? "none", id = e.GetAttribute("id");
                if (fill == "none" || fill.StartsWith("url") || stroke != "none" && Unit(Style(e, "stroke-width") ?? "1") > 0 || id != "" && text.Contains("#" + id.ToUpperInvariant())) continue;
                Affine space = Affine.Identity;
                for (XmlElement p = e; p != null; p = p.ParentNode as XmlElement) space = Affine.Parse(p.GetAttribute("transform")) * space;
                Outline o = Shape(e);
                double wide = o.Width, high = o.Height;
                if (o.Empty || Math.Abs(space.A * wide) + Math.Abs(space.C * high) < 0.6 * paper.Width || Math.Abs(space.B * wide) + Math.Abs(space.D * high) < 0.6 * paper.Height) continue;
                List<Lump> parts = Scattered(o.Data, Math.Max(wide, high));
                if (parts == null || parts.Count < 2 || room < 2) continue;
                if (parts.Count > room) // 太多时，最小的那些合在一起
                {
                    List<Lump> big = new List<Lump>(parts);
                    big.Sort(delegate(Lump x, Lump y) { return (y.W * y.H).CompareTo(x.W * x.H); });
                    for (int i = big.Count - 1; i >= room; i--) { big[room - 1].Add(big[i]); parts.Remove(big[i]); }
                }
                room -= parts.Count;
                foreach (Lump p in parts)
                {
                    XmlElement x = (XmlElement)e.CloneNode(false);
                    x.RemoveAttribute("id");
                    x.SetAttribute("d", string.Concat(p.Data));
                    e.ParentNode.InsertBefore(x, e);
                    traced.Add(x);
                }
                e.ParentNode.RemoveChild(e);
                changed = true;
            }
        }

        // 按互不相连的部分拆开。不像描出来的图时返回 null：描出来的轮廓一层套一层，外圈和洞的方向相反，而且互不交叉。size：整张图有多大
        static List<Lump> Scattered(string data, double size)
        {
            string[] rings = data.Split(new char[] { 'M' }, StringSplitOptions.RemoveEmptyEntries);
            if (rings.Length < 6 || rings.Length > 4000) return null;
            List<Lump> one = new List<Lump>();
            foreach (string s in rings) { Lump p = new Lump("M" + s); if (p.Lines.Count > 1) one.Add(p); }
            List<int> order = new List<int>();
            for (int i = 0; i < one.Count; i++) { order.Add(i); one[i].Measure(); }
            order.Sort(delegate(int x, int y) { int c = Math.Abs(one[y].Area).CompareTo(Math.Abs(one[x].Area)); return c != 0 ? c : x.CompareTo(y); });
            int[] outer = new int[one.Count], depth = new int[one.Count];
            bool sign = one.Count > 0 && one[order[0]].Area > 0; // 外圈的方向
            int odd = 0;
            for (int n = 0; n < order.Count; n++)
            {
                int i = order[n], hull = -1;
                outer[i] = -1;
                for (int m = n - 1; m >= 0 && (outer[i] < 0 || hull < 0); m--)
                {
                    int j = order[m];
                    if (outer[i] >= 0 && one[j].Area > 0 != sign || !one[i].Within(one[j])) continue;
                    if (outer[i] < 0) { outer[i] = j; depth[i] = depth[j] + 1; }
                    if (one[j].Area > 0 == sign) hull = j;
                }
                if (depth[i] % 2 == 0 == (one[i].Area > 0 == sign)) { outer[i] = hull; continue; }
                double cx = (one[i].L + one[i].R) / 2, cy = (one[i].T + one[i].B) / 2;
                for (int m = n - 1; m >= 0 && hull < 0; m--) { Lump o = one[order[m]]; if (o.Area > 0 == sign && o.L < cx && cx < o.R && o.T < cy && cy < o.B) hull = order[m]; }
                if (++odd > 2 + one.Count / 50 || one[i].Area > 0 != sign && hull < 0) return null;
                outer[i] = hull;
            }
            foreach (int i in order) if (one[i].Area > 0 != sign) one[outer[i]].Add(one[i]);
            List<Lump> r = new List<Lump>();
            for (int i = 0; i < one.Count; i++) if (one[i].Area > 0 == sign) r.Add(one[i]);
            if (r.Count < 6 || r.FindAll(delegate(Lump p) { return p.Block; }).Count * 2 > r.Count) return null; // 大半是方块的是二维码
            // 标题那样的大字：挨得很近，而且确实像字母
            List<Lump> large = r.FindAll(delegate(Lump p) { double m = Math.Max(p.W, p.H); return m > 0.06 * size && m <= 0.3 * size; });
            foreach (List<Lump> word in Joined(large, Tight))
            {
                if (word.Count < 3) continue;
                if (!Lettered(word)) continue;
                for (int i = 1; i < word.Count; i++) { word[0].Add(word[i]); r.Remove(word[i]); }
                Lump w = word[0];
                foreach (Lump p in r.FindAll(delegate(Lump q) { return q != w && Math.Max(q.W, q.H) < 0.4 * w.H && q.L >= w.L && q.R <= w.R && q.T >= w.T - 0.1 * w.H && q.B <= w.B + 0.2 * w.H; })) { w.Add(p); r.Remove(p); } // i 上面的点、标点
            }
            // 小字，以及描图时留下的噪点
            Lump dust = null;
            List<List<Lump>> small = Joined(r.FindAll(delegate(Lump p) { return Math.Max(p.W, p.H) <= 0.06 * size; }), Adjoin);
            Predicate<List<Lump>> sliver = delegate(List<Lump> w) { double sum = 0; foreach (Lump p in w) sum += Math.Abs(p.Area); return sum < 0.000016 * size * size; };
            bool frayed = small.FindAll(sliver).Count > 40; // 边缘上有很多细碎的小片
            foreach (List<Lump> word in small)
            {
                Lump first = word[0];
                bool thin = frayed && sliver(word);
                for (int i = 1; i < word.Count; i++) { first.Add(word[i]); r.Remove(word[i]); }
                if (!thin && Math.Max(first.W, first.H) > 0.003 * size) continue;
                if (dust == null) dust = first; else { dust.Add(first); r.Remove(first); }
            }
            return r;
        }

        // 把两两相邻的归成一组
        static List<List<Lump>> Joined(List<Lump> r, Func<Lump, Lump, bool> near)
        {
            int[] of = new int[r.Count];
            for (int i = 0; i < r.Count; i++) of[i] = i;
            for (int i = 0; i < r.Count; i++)
                for (int j = i + 1; j < r.Count; j++)
                    if (near(r[i], r[j]))
                    {
                        int a = i, b = j;
                        while (of[a] != a) a = of[a] = of[of[a]];
                        while (of[b] != b) b = of[b] = of[of[b]];
                        of[Math.Max(a, b)] = Math.Min(a, b);
                    }
            List<Lump>[] at = new List<Lump>[r.Count];
            List<List<Lump>> all = new List<List<Lump>>();
            for (int i = 0; i < r.Count; i++)
            {
                int a = i;
                while (of[a] != a) a = of[a];
                if (a == i) all.Add(at[i] = new List<Lump>());
                at[a].Add(r[i]);
            }
            return all;
        }

        static bool Tight(Lump a, Lump b)
        {
            double x = Math.Max(a.L, b.L) - Math.Min(a.R, b.R), y = Math.Max(a.T, b.T) - Math.Min(a.B, b.B), h = Math.Max(a.H, b.H);
            return x <= 0.3 * Math.Min(a.H, b.H) && -y >= 0.6 * Math.Min(a.H, b.H) || -x >= 0.5 * Math.Min(a.W, b.W) && y <= 0.3 * h && Math.Min(a.H, b.H) < 0.4 * h;
        }

        // 像同一个词里的两个字母：横着挨在一起，或者转了 90 度的字竖着挨在一起，或者 i 上面的点
        static bool Adjoin(Lump a, Lump b)
        {
            double h = Math.Max(a.H, b.H), w = Math.Min(a.W, b.W), x = Math.Max(a.L, b.L) - Math.Min(a.R, b.R), y = Math.Max(a.T, b.T) - Math.Min(a.B, b.B); // 正数是间隔，负数是重叠
            if (a.Block && a.H > 0.6 * b.H || b.Block && b.H > 0.6 * a.H) return false;
            if (-y >= 0.3 * Math.Min(a.H, b.H) && x <= 0.8 * h) return true;
            if (-x >= 0.3 * w && y <= 0.35 * w) return true;
            return -x >= 0.5 * w && y <= 0.3 * h && Math.Min(a.H, b.H) < 0.4 * h;
        }

        static List<Face> letters; // 常用的字体

        // 至少一半的块像字母，而且不能都是一个样
        static bool Lettered(List<Lump> parts)
        {
            if (letters == null) letters = Library.Get(false, delegate { return false; }).FindAll(delegate(Face f) { return f.Rank < 6 && !f.Family.EndsWith("Math"); });
            int rich = 0, seen = 0, step = 1 + parts.Count / 60;
            List<Moments> kinds = new List<Moments>();
            for (int i = 0; i < parts.Count; i += step)
            {
                seen++;
                Moments m = Moments.Of(parts[i].Lines);
                if (m == null || m.Sides < 6 || m.C11 < 0.17 || Resembles(new Letter { Shape = m }, letters) > 0.2) continue;
                rich++;
                if (!kinds.Exists(delegate(Moments k) { return Math.Abs(k.C11 / m.C11 - 1) < 0.01 && k.Near(m, 0.01); })) kinds.Add(m);
            }
            return rich >= 2 && rich * 2 >= seen && kinds.Count > 1 && kinds.Count > rich / 5;
        }

        // 拆成一个字一块。i、j、冒号、等号等上下分开的合在一起，百分号的三部分也合在一起
        static List<Lump> Apart(string data)
        {
            string[] rings = data.Split(new char[] { 'M' }, StringSplitOptions.RemoveEmptyEntries);
            if (rings.Length < 2 || rings.Length > 3000) return null;
            List<Lump> one = new List<Lump>();
            foreach (string s in rings) { Lump p = new Lump("M" + s); if (p.Lines.Count > 1) one.Add(p); }
            // 洞归到最外面的一圈。只和附近的比，字母的轮廓总是挨着写的
            int[] of = new int[one.Count];
            for (int i = 0; i < one.Count; i++)
            {
                of[i] = i;
                for (int j = Math.Max(0, i - 40); j < Math.Min(one.Count, i + 40); j++)
                    if (j != i && one[j].W * one[j].H > one[i].W * one[i].H && (of[i] == i || one[j].W * one[j].H > one[of[i]].W * one[of[i]].H) && one[i].In(one[j])) of[i] = j;
            }
            List<Lump> r = new List<Lump>();
            Dictionary<int, Lump> at = new Dictionary<int, Lump>();
            for (int i = 0; i < one.Count; i++)
            {
                int k = i;
                for (int n = 0; of[k] != k && n < 50; n++) k = of[k];
                Lump p;
                if (at.TryGetValue(k, out p)) p.Add(one[i]); else { at.Add(k, one[i]); r.Add(one[i]); }
            }
            // 文字横着还是竖着走
            int wide = 0, high = 0;
            double tall = 0;
            for (int i = 1; i < r.Count; i++) if (Math.Abs(r[i].L + r[i].R - r[i - 1].L - r[i - 1].R) > Math.Abs(r[i].T + r[i].B - r[i - 1].T - r[i - 1].B)) wide++; else high++;
            bool down = high > wide * 1.5;
            foreach (Lump p in r) tall = Math.Max(tall, down ? p.W : p.H);
            List<Lump> all = new List<Lump>();
            foreach (Lump p in r)
            {
                all.Add(p);
                while (all.Count > 1 && Stacked(all[all.Count - 2], all[all.Count - 1], down, tall)) { all[all.Count - 2].Add(all[all.Count - 1]); all.RemoveAt(all.Count - 1); }
                if (all.Count > 2 && Percent(all[all.Count - 3], all[all.Count - 2], all[all.Count - 1], down)) { all[all.Count - 3].Add(all[all.Count - 2]); all[all.Count - 3].Add(all[all.Count - 1]); all.RemoveRange(all.Count - 2, 2); }
            }
            return all;
        }

        // 一上一下，或者叠在一起
        static bool Stacked(Lump a, Lump b, bool down, double tall)
        {
            double al = down ? a.T : a.L, ar = down ? a.B : a.R, bl = down ? b.T : b.L, br = down ? b.B : b.R;
            if (Math.Min(ar, br) - Math.Max(al, bl) < 0.6 * Math.Min(ar - al, br - bl)) return false;
            double at = down ? a.L : a.T, ab = down ? a.R : a.B, bt = down ? b.L : b.T, bb = down ? b.R : b.B;
            return Math.Max(at, bt) - Math.Min(ab, bb) < 0.6 * tall && Math.Max(ab, bb) - Math.Min(at, bt) < 1.6 * tall;
        }

        // 一条斜线，左上和右下各有一个圈
        static bool Percent(Lump a, Lump b, Lump c, bool down)
        {
            if (down) return false;
            Lump[] p = { a, b, c };
            Array.Sort(p, delegate(Lump x, Lump y) { return y.H.CompareTo(x.H); });
            Lump slash = p[0], m = p[1].L < p[2].L ? p[1] : p[2], n = m == p[1] ? p[2] : p[1];
            double h = slash.H;
            return m.H < 0.65 * h && n.H < 0.65 * h && m.H > 0.35 * h && Math.Abs(m.H / n.H - 1) < 0.1 && m.T - slash.T < 0.15 * h && slash.B - n.B < 0.15 * h && m.B < n.B - 0.2 * h
                && m.R > slash.L - 0.05 * h && n.L < slash.R + 0.05 * h && n.R - m.L < 1.6 * h && m.L <= slash.L && n.R >= slash.R;
        }

        // 认完以后：一个字都没认出来的恢复原样，剩下没认出来的几个合成一条
        void Rejoin(List<Slice> cuts)
        {
            foreach (Slice c in cuts)
            {
                List<XmlElement> left = c.Parts.FindAll(delegate(XmlElement x) { return x.ParentNode != null; });
                if (left.Count == 0) continue;
                XmlElement first = left[0];
                if (left.Count == c.Parts.Count) first.ParentNode.InsertBefore(c.Whole, first);
                else
                {
                    if (left.Count == 1) continue;
                    StringBuilder d = new StringBuilder();
                    foreach (XmlElement x in left) d.Append(x.GetAttribute("d"));
                    first.SetAttribute("d", d.ToString());
                    left.RemoveAt(0);
                }
                foreach (XmlElement x in left) x.ParentNode.RemoveChild(x);
            }
        }
    }
}
