// PowerPoint 转换时会丢掉裁剪区域（clip-path），坐标轴以外的线段、圆形窗口以外的部分就都露出来了。
// 这里在转换前把图形真正裁好：线条在边界处截断，仍然是线条；填充的形状和裁剪区域求交。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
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

        static double[] At(double[] p, double t)
        {
            double u = 1 - t;
            if (p.Length == 4) return new double[] { u * p[0] + t * p[2], u * p[1] + t * p[3] };
            double a = u * u * u, b = 3 * u * u * t, c = 3 * u * t * t, d = t * t * t;
            return new double[] { a * p[0] + b * p[2] + c * p[4] + d * p[6], a * p[1] + b * p[3] + c * p[5] + d * p[7] };
        }

        // 取曲线的一段
        static double[] Part(double[] p, double from, double to)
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

        // 元素自己的裁剪区域，再和上层的合在一起
        Region Limit(XmlElement e, Affine space, Region above)
        {
            foreach (string name in new string[] { "clip-path", "mask" })
            {
                string v = Own(e, name);
                if (v == null || !v.StartsWith("url(")) continue;
                string id = v.Substring(4, Math.Max(0, v.IndexOf(')') - 4)).Trim('"', '\'', ' ', '#');
                XmlElement clip;
                if (id.StartsWith("pse-")) e.RemoveAttribute("clip-path"); // 自己加的，见 Flat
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
            foreach (XmlNode n in clip.ChildNodes)
            {
                XmlElement e = n as XmlElement;
                if (e == null || Definition(e.LocalName) || Own(e, "display") == "none") continue;
                Geometry g = Solid(e, space * Affine.Parse(clip.GetAttribute("transform")), mask, 0);
                if (g == null) return null;
                all = all == null ? g : Geometry.Combine(all, g, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
            }
            return all == null ? (mask ? null : new Region(new PathGeometry(), Fine())) : new Region(PathGeometry.CreateFromGeometry(all), Fine());
        }

        Geometry Solid(XmlElement e, Affine space, bool mask, int depth)
        {
            space = space * Affine.Parse(e.GetAttribute("transform"));
            if (mask && (Number(Own(e, "opacity"), 1) < 1 || Own(e, "filter") != null)) return null;
            if (e.LocalName == "use" || e.LocalName == "g")
            {
                if (depth > 5) return null;
                Geometry all = null;
                XmlElement target = null;
                if (e.LocalName == "use")
                {
                    target = Untouched(Link(e));
                    if (target == null) return null;
                    return Solid(target, space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)), mask, depth + 1);
                }
                foreach (XmlNode n in e.ChildNodes)
                {
                    XmlElement c = n as XmlElement;
                    if (c == null || Definition(c.LocalName)) continue;
                    Geometry g = Solid(c, space, mask, depth + 1);
                    if (g == null) return null;
                    all = all == null ? g : Geometry.Combine(all, g, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
                }
                return all;
            }
            if (!Drawn(e)) return null;
            if (mask) // 蒙版只有纯白的部分完全显示；mask-type 为 alpha 时什么颜色都行
            {
                double alpha = Number(Style(e, "fill-opacity"), 1);
                string fill = Style(e, "fill") ?? "black", stroke = Style(e, "stroke") ?? "none";
                System.Drawing.Color c = Parse(fill, e, ref alpha);
                XmlElement m = e;
                while (m != null && m.LocalName != "mask") m = m.ParentNode as XmlElement;
                bool white = c.R > 250 && c.G > 250 && c.B > 250, any = m != null && Own(m, "mask-type") == "alpha";
                if (fill == "none" || fill.StartsWith("url") || stroke != "none" || alpha < 1 || !(white || any)) return null;
            }
            string d = Edge(e);
            Geometry shape = d.Length == 0 ? new PathGeometry() : Geometry.Parse(((Style(e, mask ? "fill-rule" : "clip-rule") ?? "nonzero") == "evenodd" ? "F0" : "F1") + d);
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
                XmlElement x = Redraw(e, rest);
                SetStyle(x, "stroke", "none");
                e.ParentNode.InsertBefore(x, e);
            }
            XmlElement y = Redraw(e, drawn ? line : rest);
            SetStyle(y, drawn ? "fill" : "stroke", "none");
            e.ParentNode.InsertBefore(y, e);
            e.ParentNode.RemoveChild(e);
            if (drawn) Finish(y, space);
            return false;
        }

        // 整段都在外面的文字去掉；露出一部分的保留，方便修改
        bool Outside(XmlElement e, Affine space, Region region)
        {
            if (region == null || Math.Abs(space.Det) < 1e-12) return false;
            XmlElement at = e;
            foreach (XmlElement s in e.SelectNodes(".//*[@x]")) if (!e.HasAttribute("x")) { at = s; break; }
            double size = Size(e), far = size * (1 + e.InnerText.Trim().Length), x = Get(at, "x", 0), y = Get(at, "y", 0);
            return region.Holds(space, x - far, y - 2 * size, x + far, y + 2 * size, 0) < 0;
        }

        XmlElement Redraw(XmlElement e, string path)
        {
            XmlElement x = doc.CreateElement("path", Svg);
            foreach (XmlAttribute a in e.Attributes)
                switch (a.Name)
                {
                    case "d": case "points": case "x": case "y": case "width": case "height": case "cx": case "cy": case "r": case "rx": case "ry": case "x1": case "x2": case "y1": case "y2": case "clip-path": case "mask": break;
                    default: x.SetAttribute(a.LocalName, a.NamespaceURI, a.Value); break;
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

        // use 引用的图形在区域以外时去掉，跨在边上时展开，才能裁剪
        int Reach(XmlElement e, Affine space, Region region)
        {
            XmlElement target = Untouched(Link(e));
            if (region == null || target == null || !Drawn(target)) return 1;
            Outline o = Shape(target);
            if (o.Empty) return 1;
            return region.Holds(space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)) * Affine.Parse(target.GetAttribute("transform")), o.Left, o.Top, o.Left + o.Width, o.Top + o.Height, 0);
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
