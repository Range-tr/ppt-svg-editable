// PowerPoint 转换时会丢掉裁剪区域（clip-path），坐标轴以外的线段、圆形窗口以外的部分就都露出来了。
// 这里在转换前把图形真正裁好：线条在边界处截断，仍然是线条；填充的形状和裁剪区域求交。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Xml;

namespace PptSvgEditable
{
    /// <summary>裁剪区域，用整张图的坐标。</summary>
    sealed class Region
    {
        public readonly Geometry Shape;
        readonly double tolerance;
        Affine last; // 最近一次换算用的坐标系，同一组里的图形一般都相同
        Geometry local;
        List<double[]> edges;
        Rect box;
        bool plain; // 是横平竖直的矩形

        public Region(Geometry shape, double tolerance) { Shape = shape; this.tolerance = tolerance; Shape.Freeze(); }

        static Matrix To(Affine m) { return new Matrix(m.A, m.B, m.C, m.D, m.E, m.F); }

        public static Geometry Move(Geometry g, Affine m)
        {
            Geometry r = g.CloneCurrentValue();
            r.Transform = new MatrixTransform(g.Transform == null ? To(m) : Matrix.Multiply(g.Transform.Value, To(m)));
            return r;
        }

        /// <summary>两个区域共同的部分。</summary>
        public static Region Both(Region a, Region b, double tolerance)
        {
            if (a == null || b == null) return a ?? b;
            return new Region(Geometry.Combine(a.Shape, b.Shape, GeometryCombineMode.Intersect, null, tolerance, ToleranceType.Absolute), tolerance);
        }

        void Enter(Affine space)
        {
            if (local != null && space.Equals(last)) return;
            last = space;
            local = Move(Shape, space.Inverse());
            local.Freeze(); // 认字时在另一个线程里算好的，后面还要用
            double k = Math.Sqrt(Math.Abs(space.Det));
            PathGeometry flat = local.GetFlattenedPathGeometry(tolerance / (k > 0 ? k : 1), ToleranceType.Absolute);
            edges = new List<double[]>();
            foreach (PathFigure f in flat.Figures)
            {
                Point at = f.StartPoint;
                foreach (PathSegment s in f.Segments)
                {
                    PolyLineSegment many = s as PolyLineSegment;
                    LineSegment one = s as LineSegment;
                    if (one != null) { Edge(at, one.Point); at = one.Point; }
                    if (many != null) foreach (Point p in many.Points) { Edge(at, p); at = p; }
                }
                Edge(at, f.StartPoint);
            }
            box = local.IsEmpty() ? Rect.Empty : local.Bounds;
            plain = edges.Count == 4;
            foreach (double[] e in edges) if (Math.Abs(e[0] - e[2]) > 1e-9 && Math.Abs(e[1] - e[3]) > 1e-9) plain = false;
        }

        void Edge(Point a, Point b) { if (Math.Abs(a.X - b.X) > 1e-12 || Math.Abs(a.Y - b.Y) > 1e-12) edges.Add(new double[] { a.X, a.Y, b.X, b.Y }); }

        /// <summary>1 完全在里面，-1 完全在外面，0 只有一部分或者说不准。slack 是允许超出的距离。</summary>
        public int Holds(Affine space, double l, double t, double r, double b, double slack)
        {
            Enter(space);
            if (box.IsEmpty || r < box.Left || l > box.Right || b < box.Top || t > box.Bottom) return -1;
            if (plain) return l >= box.Left - slack && r <= box.Right + slack && t >= box.Top - slack && b <= box.Bottom + slack ? 1 : 0;
            // 四个角都在里面，而且没有边界穿过
            foreach (double[] e in edges)
                if (Math.Max(e[0], e[2]) > l && Math.Min(e[0], e[2]) < r && Math.Max(e[1], e[3]) > t && Math.Min(e[1], e[3]) < b) return 0;
            return Inside((l + r) / 2, (t + b) / 2) ? 1 : -1;
        }

        /// <summary>整个包含另一个区域。只用于没有变换的矩形。</summary>
        public bool Around(Region other)
        {
            Rect a = Shape.Bounds, b = other.Shape.Bounds;
            return b.IsEmpty || a.Contains(b);
        }

        /// <summary>换成 space 里的折线，用来裁剪图片。box 是左、上、右、下。</summary>
        public List<System.Drawing.PointF[]> Lines(Affine space, out double[] bounds)
        {
            Enter(space);
            bounds = new double[] { box.Left, box.Top, box.Right, box.Bottom };
            List<System.Drawing.PointF[]> r = new List<System.Drawing.PointF[]>();
            List<System.Drawing.PointF> at = new List<System.Drawing.PointF>();
            double[] last = null;
            foreach (double[] e in edges)
            {
                if (last != null && (Math.Abs(last[2] - e[0]) > 1e-9 || Math.Abs(last[3] - e[1]) > 1e-9)) { r.Add(at.ToArray()); at.Clear(); }
                at.Add(new System.Drawing.PointF((float)e[0], (float)e[1]));
                last = e;
            }
            if (at.Count > 0) r.Add(at.ToArray());
            return r;
        }

        bool Inside(double x, double y)
        {
            if (plain) return x >= box.Left && x <= box.Right && y >= box.Top && y <= box.Bottom;
            int turns = 0;
            foreach (double[] e in edges)
            {
                if ((e[1] <= y) == (e[3] <= y)) continue;
                if (e[0] + (y - e[1]) / (e[3] - e[1]) * (e[2] - e[0]) > x) turns += e[3] > e[1] ? 1 : -1;
            }
            return turns != 0;
        }

        bool Near(double x, double y, double slack)
        {
            foreach (double[] e in edges)
            {
                double dx = e[2] - e[0], dy = e[3] - e[1], t = Math.Max(0, Math.Min(1, ((x - e[0]) * dx + (y - e[1]) * dy) / (dx * dx + dy * dy))), ox = e[0] + t * dx - x, oy = e[1] + t * dy - y;
                if (ox * ox + oy * oy <= slack * slack) return true;
            }
            return false;
        }

        /// <summary>填充的形状和区域求交，返回路径；没有剩下的返回空字符串，算不出来返回 null。</summary>
        public string Fill(Affine space, string path, bool evenOdd, Stroke guard)
        {
            Enter(space);
            Geometry with = local;
            with.Freeze();
            double k = Math.Sqrt(Math.Abs(space.Det)), close = tolerance / (k > 0 ? k : 1);
            return guard.Run(delegate()
            {
                Geometry g = Geometry.Combine(Geometry.Parse((evenOdd ? "F0" : "F1") + path), with, GeometryCombineMode.Intersect, null, close, ToleranceType.Absolute);
                return g.IsEmpty() || g.GetArea() <= 0 ? "" : g.ToString(CultureInfo.InvariantCulture).TrimStart('F', '0', '1', ' ');
            });
        }

        /// <summary>有宽度的线条和区域求交，得到填充的形状。kept 是露出来的面积占多少。</summary>
        public string Band(Affine space, string path, Pen pen, Stroke guard, out double kept, out double lost)
        {
            Enter(space);
            Geometry with = local;
            with.Freeze(); pen.Freeze();
            double k = Math.Sqrt(Math.Abs(space.Det)), close = tolerance / (k > 0 ? k : 1), share = 1, gone = 0;
            string r = guard.Run(delegate()
            {
                PathGeometry wide = Geometry.Parse("F1" + path).GetWidenedPathGeometry(pen, close, ToleranceType.Absolute);
                double all = wide.GetArea();
                Geometry g = Geometry.Combine(wide, with, GeometryCombineMode.Intersect, null, close, ToleranceType.Absolute);
                double left = g.IsEmpty() ? 0 : g.GetArea();
                share = all > 0 ? left / all : 1; gone = (all - left) * k * k;
                return left <= 0 ? "" : g.ToString(CultureInfo.InvariantCulture).TrimStart('F', '0', '1', ' ');
            });
            kept = share; lost = gone;
            return r;
        }

        /// <summary>线条只留下区域里面的部分。path 是 Outline 整理过的路径。没有剩下的返回空字符串。slack 同 Holds。</summary>
        public string Cut(Affine space, string path, double slack)
        {
            Enter(space);
            StringBuilder r = new StringBuilder();
            double x = 0, y = 0, sx = 0, sy = 0;
            int first = 0;          // 当前子路径在 r 里的起点
            bool open = false, whole = true; // open：上一段的末尾在里面，可以接着画
            for (int i = 0; i < path.Length; )
            {
                char c = path[i];
                int j = i + 1;
                while (j < path.Length && "MLCZ".IndexOf(path[j]) < 0) j++;
                double[] v = Outline.Numbers(path.Substring(i + 1, j - i - 1));
                i = j;
                if (c == 'M') { x = sx = v[0]; y = sy = v[1]; open = false; whole = true; first = r.Length; continue; }
                if (c == 'Z') { if (whole && open) r.Append('Z'); x = sx; y = sy; open = false; continue; }
                double[] p = c == 'L' ? new double[] { x, y, v[0], v[1] } : new double[] { x, y, v[0], v[1], v[2], v[3], v[4], v[5] };
                double ex = p[p.Length - 2], ey = p[p.Length - 1];
                List<double> at = Crossings(p);
                double from = 0, start = -1; // start：还没有写出的一段从哪里开始
                for (int n = 0; n <= at.Count; n++)
                {
                    double to = n < at.Count ? at[n] : 1;
                    if (to - from < 1e-9 && to < 1) continue;
                    double[] mid = At(p, (from + to) / 2);
                    bool keep = Inside(mid[0], mid[1]) || Near(mid[0], mid[1], slack); // 沿着边界走的线也保留
                    if (keep && start < 0) start = from;
                    if (start >= 0 && (!keep || to >= 1))
                    {
                        double[] q = Part(p, start, keep ? to : from);
                        if (!open || start > 0) r.Append('M').Append(N(q[0])).Append(' ').Append(N(q[1]));
                        r.Append(q.Length == 4 ? 'L' : 'C');
                        for (int k = 2; k < q.Length; k++) r.Append(N(q[k])).Append(' ');
                        start = -1; open = keep;
                    }
                    if (!keep) { open = false; whole = false; }
                    from = to;
                }
                x = ex; y = ey;
            }
            return r.ToString();
        }

        static string N(double v) { return v.ToString("0.########", CultureInfo.InvariantCulture); }

        // 一段线和区域边界的交点，按先后排好
        List<double> Crossings(double[] p)
        {
            List<double> r = new List<double>();
            if (plain && Inside(p[0], p[1]) && Inside(p[p.Length - 2], p[p.Length - 1]) && (p.Length == 4 || (Inside(p[2], p[3]) && Inside(p[4], p[5])))) return r;
            int n = p.Length == 4 ? 1 : 32; // 曲线分成小段来算
            double[] a = { p[0], p[1] };
            for (int i = 0; i < n; i++)
            {
                double[] b = At(p, (i + 1.0) / n);
                double dx = b[0] - a[0], dy = b[1] - a[1];
                foreach (double[] e in edges)
                {
                    double fx = e[2] - e[0], fy = e[3] - e[1], d = dx * fy - dy * fx;
                    if (Math.Abs(d) < 1e-15) continue;
                    double t = ((e[0] - a[0]) * fy - (e[1] - a[1]) * fx) / d, u = ((e[0] - a[0]) * dy - (e[1] - a[1]) * dx) / d;
                    if (t > 0 && t < 1 && u >= -1e-9 && u <= 1 + 1e-9) r.Add((i + t) / n);
                }
                a = b;
            }
            r.Sort();
            return r;
        }

        internal static double[] At(double[] p, double t)
        {
            double u = 1 - t;
            if (p.Length == 4) return new double[] { u * p[0] + t * p[2], u * p[1] + t * p[3] };
            double a = u * u * u, b = 3 * u * u * t, c = 3 * u * t * t, d = t * t * t;
            return new double[] { a * p[0] + b * p[2] + c * p[4] + d * p[6], a * p[1] + b * p[3] + c * p[5] + d * p[7] };
        }

        // 取曲线的一段
        internal static double[] Part(double[] p, double from, double to)
        {
            if (from <= 0 && to >= 1) return p;
            double[] a = At(p, from), b = At(p, to);
            if (p.Length == 4) return new double[] { a[0], a[1], b[0], b[1] };
            double[] s = Slope(p, from), e = Slope(p, to);
            double k = (to - from) / 3;
            return new double[] { a[0], a[1], a[0] + s[0] * k, a[1] + s[1] * k, b[0] - e[0] * k, b[1] - e[1] * k, b[0], b[1] };
        }

        static double[] Slope(double[] p, double t)
        {
            double u = 1 - t, a = 3 * u * u, b = 6 * u * t, c = 3 * t * t;
            return new double[] { a * (p[2] - p[0]) + b * (p[4] - p[2]) + c * (p[6] - p[4]), a * (p[3] - p[1]) + b * (p[5] - p[3]) + c * (p[7] - p[5]) };
        }
    }

    sealed partial class Paint
    {
        readonly Dictionary<string, Region> regions = new Dictionary<string, Region>();

        double Fine() { double[] v = Outline.Numbers(doc.DocumentElement.GetAttribute("viewBox")); return Math.Max(1e-6, (v.Length == 4 ? Math.Max(v[2], v[3]) : 1000) / 50000); } // 允许的误差

        Region sheet; // 整张画布

        // 画布在内容坐标里的范围
        Rect Page()
        {
            XmlElement root = doc.DocumentElement;
            double[] v = Outline.Numbers(root.GetAttribute("viewBox"));
            double w, h;
            page = new string[] { root.GetAttribute("viewBox"), root.GetAttribute("width"), root.GetAttribute("height"), root.GetAttribute("preserveAspectRatio") }; // Size 要用
            Size(out w, out h);
            if (v.Length != 4) return Number(page[1], 0) <= 0 || Number(page[2], 0) <= 0 || page[1].EndsWith("%") || page[2].EndsWith("%") ? Rect.Empty : new Rect(0, 0, w, h); // 没有写明大小
            if (v[2] <= 0 || v[3] <= 0) return Rect.Empty;
            if (w <= 0 || h <= 0 || Math.Abs(w * v[3] - h * v[2]) < 0.01 * h * v[2]) return new Rect(v[0], v[1], v[2], v[3]);
            Affine back = Fit(v, w, h, root.GetAttribute("preserveAspectRatio")).Inverse(); // 比例不同时四周会留空
            double[] a = back.At(0, 0), b = back.At(w, h);
            return new Rect(new Point(a[0], a[1]), new Point(b[0], b[1]));
        }

        // 伸到画布外面的内容本来看不见，转换后却会露出来
        Region Sheeted()
        {
            Rect r = Page();
            return r.IsEmpty || r.Width <= 0 || r.Height <= 0 ? null : new Region(new RectangleGeometry(r), Fine());
        }

        // 铺满整页的不透明底色把它下面的内容全部盖住（例如动画图把每一帧叠在一起）。看不见的不用转换
        void Bury()
        {
            Rect r = Page();
            if (r.IsEmpty || r.Width <= 0 || r.Height <= 0) return;
            r.Inflate(-0.001 * r.Width, -0.001 * r.Height);
            XmlElement cover = null, root = doc.DocumentElement;
            Covers(root, Affine.Identity, null, r, 0, ref cover);
            if (cover == null) return;
            List<XmlElement> gone = new List<XmlElement>();
            for (XmlElement x = cover; x != root; x = (XmlElement)x.ParentNode)
                for (XmlNode n = x.PreviousSibling; n != null; n = n.PreviousSibling)
                    if (n is XmlElement && n.NamespaceURI == Svg && !Definition(n.LocalName)) gone.Add((XmlElement)n);
            if (gone.Count == 0) return;
            foreach (XmlElement e in gone) e.ParentNode.RemoveChild(e);
            changed = true;
            // 别处还要引用的，放进定义里
            HashSet<string> used = new HashSet<string>();
            Mentioned(root, used);
            XmlElement defs = null;
            for (int had = -1; had != gone.Count; )
            {
                had = gone.Count;
                foreach (XmlElement e in gone.ToArray())
                {
                    bool needed = false;
                    foreach (XmlAttribute a in e.SelectNodes("descendant-or-self::*/@id")) if (used.Contains(a.Value)) { needed = true; break; }
                    if (!needed) continue;
                    if (defs == null) { defs = doc.CreateElement("defs", Svg); root.InsertBefore(defs, root.FirstChild); }
                    defs.AppendChild(e); gone.Remove(e); Mentioned(e, used);
                }
            }
        }

        static void Mentioned(XmlElement e, HashSet<string> used)
        {
            foreach (XmlAttribute a in e.SelectNodes("descendant-or-self::*/@*[contains(.,'#')]"))
                if (a.LocalName == "href") used.Add(a.Value.TrimStart('#'));
                else foreach (Match m in Regex.Matches(a.Value, @"url\(\s*['""]?#([^'"")]+)")) used.Add(m.Groups[1].Value.Trim());
        }

        // 找最后一个盖住整页的图形。by：引用它的 use
        void Covers(XmlElement e, Affine space, XmlElement by, Rect r, int depth, ref XmlElement cover)
        {
            if (e.NamespaceURI != Svg || Definition(e.LocalName) || depth > 60 || Own(e, "display") == "none" || Number(Own(e, "opacity"), 1) < 1 || (Own(e, "mix-blend-mode") ?? "normal") != "normal") return;
            if ((Own(e, "mask") ?? "none") != "none" || (Own(e, "filter") ?? "none") != "none") return;
            Affine above = space;
            space = space * Affine.Parse(e.GetAttribute("transform"));
            string clip = Own(e, "clip-path") ?? "none";
            if (clip != "none")
            {
                Region g = clip.Contains("#pse-") ? null : Limit(e, space, null);
                if (g == null || g.Holds(Affine.Identity, r.Left, r.Top, r.Right, r.Bottom, 0) != 1) return;
            }
            switch (e.LocalName)
            {
                case "svg":
                    if (e != doc.DocumentElement)
                    {
                        double[] port = Port(e), v = Outline.Numbers(e.GetAttribute("viewBox"));
                        double w = e.HasAttribute("width") ? Unit(e.GetAttribute("width")) : port[0], h = e.HasAttribute("height") ? Unit(e.GetAttribute("height")) : port[1];
                        space = space * Affine.Move(Unit(e.GetAttribute("x")), Unit(e.GetAttribute("y")));
                        Rect box = Rect.Transform(new Rect(0, 0, Math.Max(0, w), Math.Max(0, h)), Flat(space));
                        if (!box.Contains(r)) return;
                        if (v.Length == 4 && v[2] > 0 && v[3] > 0) space = space * Fit(v, w, h, e.GetAttribute("preserveAspectRatio"));
                    }
                    goto case "g";
                case "g": case "a":
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) Covers((XmlElement)n, space, by, r, depth + 1, ref cover);
                    return;
                case "use":
                    XmlElement target;
                    string id = Link(e);
                    if (id == null || !ids.TryGetValue(id, out target) || target.LocalName == "symbol" || target.LocalName == "svg") return;
                    Covers(target, space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)), by ?? e, r, depth + 10, ref cover);
                    return;
                case "rect": case "path": case "polygon":
                    string d = e.GetAttribute("d"), fill = by == null ? Style(e, "fill") ?? "black" : Own(e, "fill"), seen = Style(e, "visibility");
                    if (seen == "hidden" || seen == "collapse" || d.Length > 400 || d.LastIndexOfAny(new char[] { 'M', 'm' }) > 0 && d.TrimStart().LastIndexOfAny(new char[] { 'M', 'm' }) > 0) return;
                    if (fill == null || !Regex.IsMatch(fill, @"^(#([0-9a-f]{3}|[0-9a-f]{6})|rgb\([^,/]*,[^,/]*,[^,/]*\)|(?!none$|transparent$|currentcolor$|context|inherit$)[a-z]+)$", RegexOptions.IgnoreCase) || Number(Style(e, "fill-opacity"), 1) < 0.999) return;
                    Outline o = Shape(e);
                    if (o.Empty || Math.Abs(space.A * o.Width) + Math.Abs(space.C * o.Height) < 0.99 * r.Width || Math.Abs(space.B * o.Width) + Math.Abs(space.D * o.Height) < 0.99 * r.Height) return;
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement && n.LocalName.StartsWith("animate")) return;
                    Geometry shape = Solid(e, above, 0);
                    if (shape != null && new Region(shape, Fine()).Holds(Affine.Identity, r.Left, r.Top, r.Right, r.Bottom, 0) == 1) cover = by ?? e;
                    return;
            }
        }

        // 元素自己的裁剪区域，再和上层的合在一起
        // look：只看一看，后面还要再算
        Region Limit(XmlElement e, Affine space, Region above, bool look = false)
        {
            foreach (string name in new string[] { "clip-path", "mask" })
            {
                string v = Own(e, name);
                if (v == null || !v.StartsWith("url(")) continue;
                string id = v.Substring(4, Math.Max(0, v.IndexOf(')') - 4)).Trim('"', '\'', ' ', '#');
                XmlElement clip;
                if (!look && id.StartsWith("pse-")) e.RemoveAttribute("clip-path"); // 自己加的，见 Flat
                if (!ids.TryGetValue(id, out clip) || clip.LocalName != (name == "mask" ? "mask" : "clipPath")) continue;
                bool box = clip.GetAttribute(name == "mask" ? "maskContentUnits" : "clipPathUnits") == "objectBoundingBox";
                Affine at = space;
                if (box)
                {
                    Outline o = Shape(e);
                    if (o.Empty || o.Width <= 0 || o.Height <= 0) continue; // 组的范围不算
                    at = space * new Affine(o.Width, 0, 0, o.Height, o.Left, o.Top);
                }
                string key = name + id + at;
                Region own;
                if (!regions.TryGetValue(key, out own))
                {
                    if (regions.Count > 2000) return above;
                    try { own = Area(clip, at, name == "mask"); } catch (Exception) { own = null; } // 算不出来就不裁剪
                    regions[key] = own;
                }
                if (own == null) continue;
                if (above != null && above == sheet && sheet.Around(own)) above = null; // 本来就在画布里面
                if (above != null)
                {
                    key = "both" + own.GetHashCode() + "/" + above.GetHashCode();
                    Region both;
                    if (!regions.TryGetValue(key, out both)) regions[key] = both = Region.Both(above, own, Fine());
                    own = both;
                }
                above = own;
            }
            return above;
        }

        // 裁剪区域的形状。里面有文字、渐变或半透明的蒙版时返回 null
        Region Area(XmlElement clip, Affine space, bool mask)
        {
            Geometry all = null;
            if (mask)
            {
                foreach (XmlNode n in clip.ChildNodes) if (n is XmlElement && !Stencil((XmlElement)n, space, Own(clip, "mask-type") == "alpha", ref all, 0)) return null;
                if (all == null) return null;
                if (clip.GetAttribute("maskUnits") == "userSpaceOnUse" && clip.GetAttribute("maskContentUnits") != "objectBoundingBox")
                {
                    Rect range = Range(clip, "maskUnits", Rect.Empty);
                    Geometry g = new RectangleGeometry(range.IsEmpty ? new Rect() : range, 0, 0, new MatrixTransform(Flat(space)));
                    if (!Rect.Inflate(g.Bounds, 1e-3 * g.Bounds.Width, 1e-3 * g.Bounds.Height).Contains(all.Bounds)) all = Geometry.Combine(all, g, GeometryCombineMode.Intersect, null, Fine(), ToleranceType.Absolute);
                }
                return new Region(PathGeometry.CreateFromGeometry(all), Fine());
            }
            foreach (XmlNode n in clip.ChildNodes)
            {
                XmlElement e = n as XmlElement;
                if (e == null || Definition(e.LocalName) || Own(e, "display") == "none") continue;
                Geometry g = Solid(e, space * Affine.Parse(clip.GetAttribute("transform")), 0);
                if (g == null) return null;
                all = all == null ? g : Geometry.Combine(all, g, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
            }
            return all == null ? new Region(new PathGeometry(), Fine()) : new Region(PathGeometry.CreateFromGeometry(all), Fine());
        }

        Geometry Solid(XmlElement e, Affine space, int depth)
        {
            space = space * Affine.Parse(e.GetAttribute("transform"));
            if (e.LocalName == "use" || e.LocalName == "g")
            {
                if (depth > 5) return null;
                Geometry all = null;
                XmlElement target = null;
                if (e.LocalName == "use")
                {
                    target = Untouched(Link(e));
                    if (target == null) return new PathGeometry(); // 引用的图形不存在，什么都露不出来
                    return Solid(target, space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)), depth + 1);
                }
                foreach (XmlNode n in e.ChildNodes)
                {
                    XmlElement c = n as XmlElement;
                    if (c == null || Definition(c.LocalName)) continue;
                    Geometry g = Solid(c, space, depth + 1);
                    if (g == null) return null;
                    all = all == null ? g : Geometry.Combine(all, g, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
                }
                return all;
            }
            if (!Drawn(e)) return e.LocalName == "text" ? null : new PathGeometry(); // 图形和文字以外的不算
            string d = Edge(e);
            Geometry shape = d.Length == 0 ? new PathGeometry() : Geometry.Parse(((Style(e, "clip-rule") ?? "nonzero") == "evenodd" ? "F0" : "F1") + d);
            return PathGeometry.CreateFromGeometry(Region.Move(shape, space));
        }

        static bool Drawn(XmlElement e)
        {
            switch (e.LocalName) { case "path": case "rect": case "circle": case "ellipse": case "line": case "polyline": case "polygon": return true; }
            return false;
        }

        // 按区域裁剪一个图形。返回 false 表示整个在外面，已经去掉
        bool Trim(XmlElement e, Outline shape, Affine space, Region region)
        {
            if (region == null || Math.Abs(space.Det) < 1e-12) return true;
            string fill = Style(e, "fill") ?? "black", stroke = Style(e, "stroke") ?? "none";
            double weight = stroke == "none" ? 0 : Unit(Style(e, "stroke-width") ?? "1"), k = Math.Sqrt(Math.Abs(space.Det)), far = weight / 2;
            double l = shape.Left, t = shape.Top, r = l + shape.Width, b = t + shape.Height;
            int where = region.Holds(space, l, t, r, b, Math.Max(far, 0.01 / k));
            // 粗的描边被裁掉一边（Figma 用它表示“描边在里面”）或者斜着切断：只裁中心线不对，换成填充的形状
            double page = 50000 * Fine(), bold = weight * k;
            if (region == sheet && (where > 0 || region.Holds(space, l, t, r, b, Math.Max(far, 200 * Fine() / k)) > 0)) return true; // 只伸出去一点点，保持原样
            string look = Edge(e), band = null;
            if (bold > page / 2500 && look.Length < 20000 && (Style(e, "stroke-dasharray") ?? "none") == "none" && region.Holds(space, l - far, t - far, r + far, b + far, 0) == 0 && (bold > page / 150 || look.IndexOf('Z') > 0))
            {
                double kept, lost;
                band = region.Band(space, look, Nib(e, System.Windows.Media.Brushes.Black, weight), outliner, out kept, out lost);
                if (band != null)
                {
                    string part = where > 0 ? look : region.Cut(space, look, Math.Max(far, 0.01 / k)); // 只裁中心线时露出来的面积
                    double cut = part.Length == 0 ? 0 : Geometry.Parse(part).GetWidenedPathGeometry(Nib(e, System.Windows.Media.Brushes.Black, weight), Fine() / k, ToleranceType.Absolute).GetArea() * k * k;
                    double whole = kept < 1 ? lost / (1 - kept) * kept : cut;
                    if (!(look.IndexOf('Z') > 0 && cut > 1.4 * whole || bold > page / 150 && Math.Abs(cut - whole) > page * page / 3600)) band = null;
                }
            }
            if (band != null)
            {
                changed = true;
                if (fill != "none")
                {
                    string inner = region.Fill(space, look, Style(e, "fill-rule") == "evenodd", outliner);
                    if (inner == null) inner = look;
                    if (inner.Length > 0) { XmlElement x = Redraw(e, inner); SetStyle(x, "stroke", "none"); e.ParentNode.InsertBefore(x, e); }
                }
                if (band.Length > 0)
                {
                    XmlElement y = Redraw(e, band);
                    SetStyle(y, "fill", stroke); SetStyle(y, "fill-opacity", Style(e, "stroke-opacity") ?? "1"); SetStyle(y, "fill-rule", "nonzero"); SetStyle(y, "stroke", "none");
                    e.ParentNode.InsertBefore(y, e);
                }
                e.ParentNode.RemoveChild(e);
                return false;
            }
            if (where > 0) return true;
            if (where < 0 && region.Holds(space, l - far, t - far, r + far, b + far, 0) >= 0) return true; // 只有线条的边沿露出来
            if (where < 0) { e.ParentNode.RemoveChild(e); changed = true; return false; }
            string edge = Edge(e), rest = null, line = null;
            if (fill != "none")
            {
                rest = region.Fill(space, edge, Style(e, "fill-rule") == "evenodd", outliner);
                if (rest == null) return true;
            }
            if (stroke != "none" && weight > 0) line = region.Cut(space, edge, Math.Max(far, 0.01 / k));
            bool left = !string.IsNullOrEmpty(rest), drawn = !string.IsNullOrEmpty(line);
            changed = true;
            if (!left && !drawn) { e.ParentNode.RemoveChild(e); return false; }
            if (left && drawn) // 填充和边线分开，边线在上面
            {
                XmlElement under = Redraw(e, rest);
                SetStyle(under, "stroke", "none");
                e.ParentNode.InsertBefore(under, e);
            }
            XmlElement z = Redraw(e, drawn ? line : rest);
            SetStyle(z, drawn ? "fill" : "stroke", "none");
            e.ParentNode.InsertBefore(z, e);
            e.ParentNode.RemoveChild(e);
            if (drawn) Finish(z, space);
            return false;
        }

        // 只露出其中几个字的长句子（从论文里剪下来的插图常有），去掉看不见的字
        void Shorten(XmlElement e, Affine space, Region region)
        {
            if (region == null || Math.Abs(space.Det) < 1e-12 || !Regex.IsMatch(Style(e, "writing-mode") ?? "h", "^(?:h|lr)") || (Style(e, "direction") ?? "ltr") != "ltr") return;
            foreach (char c in e.InnerText) if (c >= 0x590 && c < 0x900 || c >= 0xFB1D && c < 0xFF00) return; // 从右往左写的
            List<XmlText> runs = new List<XmlText>();
            XmlElement at = null;
            foreach (XmlElement s in e.SelectNodes("descendant-or-self::*"))
            {
                if (s.LocalName != "text" && s.LocalName != "tspan" || s.HasAttribute("dx") || s.HasAttribute("dy") || s.HasAttribute("rotate") || s.HasAttribute("textLength") || Own(s, "baseline-shift") != null) return;
                if (s.HasAttribute("x") || s.HasAttribute("y")) { if (at != null) return; at = s; }
                foreach (XmlNode n in s.ChildNodes) if (n is XmlText || n is XmlSignificantWhitespace) runs.Add(n as XmlText);
            }
            if (at == null || runs.Count == 0 || runs.Contains(null) || runs[0].ParentNode != at && runs[0].ParentNode.ParentNode != at) return;
            double[] xs = Outline.Numbers(at.GetAttribute("x")), ys = Outline.Numbers(at.GetAttribute("y"));
            if (xs.Length != 1 || ys.Length != 1) return;
            double size = Size(e), x = xs[0], y = ys[0], now = 0, far;
            bool blank = true;
            List<double[]> spans = new List<double[]>(); // 每个字的起点、终点，是否看得见
            foreach (XmlText t in runs)
            {
                XmlElement up = (XmlElement)t.ParentNode;
                int face = Face(up);
                double own = Size(up), gap = Unit(Style(up, "letter-spacing") ?? "0");
                size = Math.Max(size, own);
                if (t.Value.Length > 2000) return;
                bool keep = Kept(up);
                StringBuilder shown = new StringBuilder(); // 连续的空白只算一个
                far = 0;
                for (int i = 0; i < t.Value.Length; i++)
                {
                    bool gone = char.IsWhiteSpace(t.Value[i]) && t.Value[i] != '\u00A0';
                    if (gone && blank && !keep) { spans.Add(new double[] { now + far, now + far, 0 }); continue; }
                    blank = gone; shown.Append(gone ? ' ' : t.Value[i]);
                    double wide = Measure(new Piece { Text = shown.ToString(), Family = Installed(Style(up, "font-family")), Size = own, Bold = (face & 1) != 0, Italic = (face & 2) != 0 }) + gap * shown.Length;
                    spans.Add(new double[] { now + far, now + wide, 0 }); far = wide;
                }
                now += far;
            }
            string anchor = Style(e, "text-anchor") ?? "start";
            double back = anchor == "end" ? now : anchor == "middle" ? now / 2 : 0;
            int from = -1, to = -1, k = 0;
            double hidden = 0;
            foreach (double[] s in spans)
            {
                double edge = 0.3 * (s[1] - s[0]);
                if (edge <= 0) { k++; continue; }
                if (region.Holds(space, x - back + s[0] + edge, y - 0.55 * size, x - back + s[1] - edge, y - 0.1 * size, 0) >= 0) { if (from < 0) from = k; to = k; }
                else hidden += s[1] - s[0];
                k++;
            }
            if (from < 0) { e.ParentNode.RemoveChild(e); changed = true; return; } // 一个字也看不见
            if (hidden < 2 * size) return; // 只差一点，保持完整
            k = 0;
            foreach (XmlText t in runs)
            {
                StringBuilder b = new StringBuilder();
                foreach (char c in t.Value) { if (k >= from && k <= to) b.Append(c); k++; }
                t.Value = b.ToString();
            }
            at.SetAttribute("x", Text(x - back + spans[from][0]));
            if (anchor != "start") foreach (XmlElement s in e.SelectNodes("descendant-or-self::*")) if (s == e || Own(s, "text-anchor") != null) SetStyle(s, "text-anchor", "start");
            foreach (XmlText t in runs) if (t.Value.Length == 0 && t.ParentNode != e && t.ParentNode != at) t.ParentNode.ParentNode.RemoveChild(t.ParentNode);
            changed = true;
        }

        // 整段都在外面的文字去掉；露出一部分的保留，方便修改
        bool Outside(XmlElement e, Affine space, Region region)
        {
            if (region == null || Math.Abs(space.Det) < 1e-12) return false;
            double[] xs = { 0 }, ys = { 0 };
            bool odd = (Style(e, "writing-mode") ?? "lr").IndexOf("lr") < 0 && (Style(e, "writing-mode") ?? "h")[0] != 'h' || (Style(e, "direction") ?? "ltr") != "ltr";
            foreach (XmlElement s in e.SelectNodes("descendant-or-self::*[self::*[local-name()='text' or local-name()='tspan']]")) // 每一段有自己的位置
            {
                double[] a = Outline.Numbers(s.GetAttribute("x")), b = Outline.Numbers(s.GetAttribute("y"));
                if (s != e && a.Length + b.Length == 0) continue;
                if (a.Length > 0) xs = a;
                if (b.Length > 0) ys = b;
                string words = Regex.Replace(s.InnerText, "\\s+", " ").Trim();
                if (words.Length == 0) continue;
                double size = Size(s), gap = Math.Max(0, Unit(Style(s, "letter-spacing") ?? "0")), wide = 0, move = 0;
                for (int i = Math.Min(xs.Length, words.Length) - 1; i < words.Length; i++) wide += gap + size * (words[i] < 0x2E80 ? 0.75 : 1.1);
                foreach (XmlElement d in e.SelectNodes("descendant-or-self::*[@dx or @dy]")) foreach (string n in new string[] { "dx", "dy" }) foreach (double v in Outline.Numbers(d.GetAttribute(n))) move += Math.Abs(v) * (d.GetAttribute(n).EndsWith("em") ? size : 1);
                string anchor = Style(s, "text-anchor") ?? "start";
                double l = xs[0], r = xs[0], t = ys[0], u = ys[0], far = odd ? wide : 0;
                foreach (double v in xs) { l = Math.Min(l, v); r = Math.Max(r, v); }
                foreach (double v in ys) { t = Math.Min(t, v); u = Math.Max(u, v); }
                l -= (anchor == "end" ? wide : anchor == "middle" ? wide / 2 : 0) + size / 2 + move + far;
                r += (anchor == "start" ? wide : anchor == "middle" ? wide / 2 : 0) + size / 2 + move + far;
                if (region.Holds(space, l, t - 1.2 * size - move - far, r, u + size / 2 + move + far, 0) >= 0) return false;
            }
            return true;
        }

        XmlElement Redraw(XmlElement e, string path)
        {
            XmlElement x = doc.CreateElement("path", Svg);
            foreach (XmlAttribute a in e.Attributes)
                switch (a.Name)
                {
                    case "d": case "points": case "x": case "y": case "width": case "height": case "cx": case "cy": case "r": case "rx": case "ry": case "x1": case "x2": case "y1": case "y2": case "clip-path": case "mask": break;
                    default: if (a.Prefix != "xmlns" && a.Name != "xmlns") x.SetAttribute(a.LocalName, a.NamespaceURI, a.Value); break;
                }
            x.SetAttribute("d", path);
            SetStyle(x, "fill-rule", "nonzero");
            return x;
        }

        void Finish(XmlElement e, Affine space)
        {
            Uneven(e, space);
            if (e.ParentNode != null) Dashes(e);
        }

        // use 引用的图形或图片在区域以外时去掉，跨在边上时展开，才能裁剪
        int Reach(XmlElement e, Affine space, Region region)
        {
            XmlElement target = Untouched(Link(e));
            bool photo = target != null && target.LocalName == "image";
            if (region == null || target == null || !Drawn(target) && !photo) return 1;
            Outline o = Shape(target);
            if (o.Empty) return photo ? 0 : 1; // 省略了宽高的图片，展开以后再算
            return region.Holds(space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)) * Affine.Parse(target.GetAttribute("transform")), o.Left, o.Top, o.Left + o.Width, o.Top + o.Height, photo ? Math.Max(o.Width, o.Height) / 1000 : 0);
        }

        // ---------- 百分比和嵌套的画布 ----------

        static bool Share(XmlElement e)
        {
            foreach (XmlAttribute a in e.Attributes) if (a.Value.Length > 1 && a.Value.Length < 20 && a.Value[a.Value.Length - 1] == '%') return true;
            return false;
        }

        static void Percents(XmlElement e, double w, double h)
        {
            foreach (XmlAttribute a in e.Attributes)
            {
                if (a.Value.Length < 2 || a.Value[a.Value.Length - 1] != '%') continue;
                double whole;
                switch (a.Name)
                {
                    case "x": case "width": case "cx": case "rx": case "x1": case "x2": case "dx": whole = w; break;
                    case "y": case "height": case "cy": case "ry": case "y1": case "y2": case "dy": whole = h; break;
                    case "r": case "stroke-width": whole = Math.Sqrt((w * w + h * h) / 2); break;
                    default: continue;
                }
                a.Value = Text(Number(a.Value, 0, whole));
            }
        }

        // 嵌套的 svg 和引用的 symbol 有自己的画布，换成带坐标变换的组
        XmlElement Flat(XmlElement from, double x, double y, double w, double h)
        {
            double[] v = Outline.Numbers(from.GetAttribute("viewBox"));
            bool own = v.Length == 4 && v[2] > 0 && v[3] > 0;
            XmlElement g = doc.CreateElement("g", Svg);
            foreach (XmlNode n in from.ChildNodes) g.AppendChild(doc.ImportNode(n, true));
            double pw = own ? v[2] : w, ph = own ? v[3] : h;
            foreach (XmlElement c in g.SelectNodes(".//*")) if (!Unitless(c)) Percents(c, pw, ph);
            Affine m = Affine.Move(x, y);
            if (own && w > 0 && h > 0) m = m * Fit(v, w, h, from.GetAttribute("preserveAspectRatio"));
            g.SetAttribute("transform", m.ToString());
            foreach (XmlAttribute a in from.Attributes)
                if (a.NamespaceURI.Length == 0 && (Shown(a.Name) || a.Name == "class" || a.Name == "style")) g.SetAttribute(a.Name, a.Value);
            string over = Style(from, "overflow");
            if (over != "visible" && over != "auto" && w > 0 && h > 0)
            {
                XmlElement clip = doc.CreateElement("clipPath", Svg), box = doc.CreateElement("rect", Svg);
                string id = "pse-" + ids.Count + "-" + regions.Count + "-" + Guid.NewGuid().ToString("N").Substring(0, 6);
                Affine back = m.Inverse() * Affine.Move(x, y);
                double[] a = back.At(0, 0), b = back.At(w, h);
                box.SetAttribute("x", Text(a[0])); box.SetAttribute("y", Text(a[1])); box.SetAttribute("width", Text(b[0] - a[0])); box.SetAttribute("height", Text(b[1] - a[1]));
                clip.SetAttribute("id", id); clip.AppendChild(box); ids[id] = clip;
                if (!g.HasAttribute("clip-path") && Declarations(g.GetAttribute("style")).ContainsKey("clip-path") == false) g.SetAttribute("clip-path", "url(#" + id + ")");
            }
            return g;
        }

        // 这些元素里的百分比另有含义，或者已经处理
        static bool Unitless(XmlElement e)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
                switch (x.LocalName)
                {
                    case "linearGradient": case "radialGradient": case "pattern": case "filter": case "mask": case "marker": return true;
                    case "clipPath": if (x.GetAttribute("clipPathUnits") == "objectBoundingBox") return true; break;
                }
            return false;
        }
    }
}
