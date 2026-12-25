// PDF 等文件里的文字常常只剩下字母的轮廓，没有写是什么字。轮廓取自字体，所以拿来和这台电脑上安装的字体逐个比对，就能认出是哪种字体的哪个字。
// 比对用的是几何矩：和位置、大小无关，旋转以后也能算出转了多少度。只比较形状，不联网，也不用文字识别。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media;
using Point = System.Windows.Point;

namespace PptSvgEditable
{
    /// <summary>一个轮廓的面积、重心和二到四阶矩。用复数表示：Cpq 是 (x+iy)^p (x-iy)^q 在轮廓内的积分，除以面积的幂以后和大小无关。</summary>
    sealed class Moments
    {
        public double Area, X, Y;         // 面积和重心
        public double C11, C22;           // 实数
        public double A20, B20, A21, B21, A30, B30, A31, B31, A40, B40; // 实部和虚部
        public double S20, S21, S30;      // 长度，和方向无关，用来先筛掉大部分
        public int Sides;                 // 有几段
        public double Reach { get { return Math.Sqrt(C11 * Area); } } // 平均半径。笔画粗细不同时，用它比较大小比用面积准

        // 高斯积分的四个点
        static readonly double[] At = { 0.0694318442029737, 0.330009478207572, 0.669990521792428, 0.930568155797026 };
        static readonly double[] Weight = { 0.173927422568727, 0.326072577431273, 0.326072577431273, 0.173927422568727 };

        // 每一段是三次曲线的八个数
        public static Moments Of(List<double[]> parts)
        {
            Moments m = new Moments();
            int n = parts.Count * 4, k = 0;
            double[] px = new double[n], py = new double[n], dx = new double[n], dy = new double[n];
            double area = 0, sx = 0, sy = 0;
            foreach (double[] c in parts)
                for (int i = 0; i < 4; i++, k++)
                {
                    double t = At[i], u = 1 - t, w = Weight[i];
                    px[k] = u * u * u * c[0] + 3 * u * u * t * c[2] + 3 * u * t * t * c[4] + t * t * t * c[6];
                    py[k] = u * u * u * c[1] + 3 * u * u * t * c[3] + 3 * u * t * t * c[5] + t * t * t * c[7];
                    dx[k] = w * 3 * (u * u * (c[2] - c[0]) + 2 * u * t * (c[4] - c[2]) + t * t * (c[6] - c[4]));
                    dy[k] = w * 3 * (u * u * (c[3] - c[1]) + 2 * u * t * (c[5] - c[3]) + t * t * (c[7] - c[5]));
                    double r = px[k] * dy[k] - py[k] * dx[k];
                    area += r / 2; sx += px[k] * r / 3; sy += py[k] * r / 3;
                }
            if (Math.Abs(area) < 1e-12) return null;
            m.Sides = parts.Count;
            m.X = sx / area; m.Y = sy / area; m.Area = Math.Abs(area);
            double c11 = 0, c22 = 0;
            for (int i = 0; i < n; i++)
            {
                double x = px[i] - m.X, y = py[i] - m.Y, r = x * dy[i] - y * dx[i]; // 齐次多项式的面积分 = 边界积分 / (次数 + 2)
                double xx = x * x - y * y, xy = 2 * x * y, q = x * x + y * y; // z²
                double x3 = xx * x - xy * y, y3 = xx * y + xy * x;            // z³
                c11 += q * r / 4; m.A20 += xx * r / 4; m.B20 += xy * r / 4;
                m.A21 += x * q * r / 5; m.B21 += y * q * r / 5; m.A30 += x3 * r / 5; m.B30 += y3 * r / 5;
                c22 += q * q * r / 6; m.A31 += xx * q * r / 6; m.B31 += xy * q * r / 6;
                m.A40 += (xx * xx - xy * xy) * r / 6; m.B40 += 2 * xx * xy * r / 6;
            }
            double s = Math.Sign(area), a = m.Area;
            m.C11 = s * c11 / (a * a);
            if (!(m.C11 > 0.1)) return null; // 圆最小，约 0.159
            // 再除以 C11 的幂，细长的和圆的字形可以用同样的误差标准
            double k2 = s / (a * a) / m.C11, k3 = s / Math.Pow(a, 2.5) / Math.Pow(m.C11, 1.5), k4 = s / (a * a * a) / (m.C11 * m.C11);
            m.A20 *= k2; m.B20 *= k2; m.A21 *= k3; m.B21 *= k3; m.A30 *= k3; m.B30 *= k3;
            m.C22 = c22 * k4; m.A31 *= k4; m.B31 *= k4; m.A40 *= k4; m.B40 *= k4;
            m.S20 = Math.Sqrt(m.A20 * m.A20 + m.B20 * m.B20); m.S21 = Math.Sqrt(m.A21 * m.A21 + m.B21 * m.B21); m.S30 = Math.Sqrt(m.A30 * m.A30 + m.B30 * m.B30);
            return m;
        }

        /// <summary>和 r 转过 angle（弧度）以后相差多少。</summary>
        public double Distance(Moments r, double angle)
        {
            double c = Math.Cos(angle), s = Math.Sin(angle), c2 = c * c - s * s, s2 = 2 * c * s, c3 = c2 * c - s2 * s, s3 = c2 * s + s2 * c, c4 = c2 * c2 - s2 * s2, s4 = 2 * c2 * s2;
            double d = (C11 / r.C11 - 1) * (C11 / r.C11 - 1) + (C22 - r.C22) * (C22 - r.C22) / 4;
            d += Off(A20, B20, r.A20, r.B20, c2, s2) + Off(A21, B21, r.A21, r.B21, c, s) + Off(A30, B30, r.A30, r.B30, c3, s3);
            d += (Off(A31, B31, r.A31, r.B31, c2, s2) + Off(A40, B40, r.A40, r.B40, c4, s4)) / 4;
            return Math.Sqrt(d);
        }

        static double Off(double a, double b, double x, double y, double c, double s)
        {
            double p = a - (x * c - y * s), q = b - (x * s + y * c);
            return p * p + q * q;
        }

        /// <summary>不看方向，明显不同时返回 false。</summary>
        public bool Near(Moments r, double limit)
        {
            return Math.Abs(S20 - r.S20) < limit && Math.Abs(S21 - r.S21) < limit && Math.Abs(S30 - r.S30) < limit && Math.Abs(C22 - r.C22) < 2 * limit;
        }

        /// <summary>可能的旋转角度。对称的字形不止一个，例如 o、H。</summary>
        public List<double> Angles(Moments r)
        {
            List<double> all = new List<double> { 0, -Math.PI / 2, Math.PI / 2, Math.PI };
            if (r.S21 > 0.02) all.Add(Math.Atan2(B21, A21) - Math.Atan2(r.B21, r.A21));
            if (r.S20 > 0.03) { double a = (Math.Atan2(B20, A20) - Math.Atan2(r.B20, r.A20)) / 2; all.Add(a); all.Add(a + Math.PI); }
            else if (r.S30 > 0.02) { double a = (Math.Atan2(B30, A30) - Math.Atan2(r.B30, r.A30)) / 3; for (int i = 0; i < 3; i++) all.Add(a + i * Math.PI * 2 / 3); }
            return all;
        }

        // ---------- 从路径和字体取轮廓 ----------

        /// <summary>整理过的路径（见 Outline.Data）。</summary>
        public static List<double[]> Parts(string data, Affine m)
        {
            List<double[]> r = new List<double[]>();
            double x = 0, y = 0, sx = 0, sy = 0;
            for (int at = 0; at < data.Length; )
            {
                char c = data[at++];
                if (c == 'Z') { if (x != sx || y != sy) r.Add(FontFile.Straight(x, y, sx, sy)); x = sx; y = sy; continue; }
                if (c != 'M' && c != 'L' && c != 'C') continue;
                double[] v = new double[c == 'C' ? 6 : 2];
                for (int i = 0; i < v.Length; i++) { int end = Outline.Next(data, ref at); v[i] = double.Parse(data.Substring(at, end - at), NumberStyles.Float, CultureInfo.InvariantCulture); at = end; }
                for (int i = 0; i < v.Length; i += 2) { double[] p = m.At(v[i], v[i + 1]); v[i] = p[0]; v[i + 1] = p[1]; }
                if (c == 'M') { if (x != sx || y != sy) r.Add(FontFile.Straight(x, y, sx, sy)); x = sx = v[0]; y = sy = v[1]; }
                else if (c == 'L') { r.Add(FontFile.Straight(x, y, v[0], v[1])); x = v[0]; y = v[1]; }
                else { r.Add(new double[] { x, y, v[0], v[1], v[2], v[3], v[4], v[5] }); x = v[4]; y = v[5]; }
            }
            if (x != sx || y != sy) r.Add(FontFile.Straight(x, y, sx, sy));
            return r;
        }

        public static List<double[]> Parts(Geometry g, double scale)
        {
            List<double[]> r = new List<double[]>();
            foreach (PathFigure f in PathGeometry.CreateFromGeometry(g).Figures)
            {
                double x = f.StartPoint.X * scale, y = f.StartPoint.Y * scale, sx = x, sy = y;
                foreach (PathSegment s in f.Segments)
                {
                    IList<Point> p; int step;
                    LineSegment l = s as LineSegment; PolyLineSegment pl = s as PolyLineSegment; BezierSegment b = s as BezierSegment; PolyBezierSegment pb = s as PolyBezierSegment;
                    QuadraticBezierSegment q = s as QuadraticBezierSegment; PolyQuadraticBezierSegment pq = s as PolyQuadraticBezierSegment;
                    if (l != null) { p = new Point[] { l.Point }; step = 1; }
                    else if (pl != null) { p = pl.Points; step = 1; }
                    else if (b != null) { p = new Point[] { b.Point1, b.Point2, b.Point3 }; step = 3; }
                    else if (pb != null) { p = pb.Points; step = 3; }
                    else if (q != null) { p = new Point[] { q.Point1, q.Point2 }; step = 2; }
                    else if (pq != null) { p = pq.Points; step = 2; }
                    else continue;
                    for (int i = 0; i + step <= p.Count; i += step)
                    {
                        double ex = p[i + step - 1].X * scale, ey = p[i + step - 1].Y * scale;
                        if (step == 1) r.Add(FontFile.Straight(x, y, ex, ey));
                        else if (step == 3) r.Add(new double[] { x, y, p[i].X * scale, p[i].Y * scale, p[i + 1].X * scale, p[i + 1].Y * scale, ex, ey });
                        else r.Add(FontFile.Bend(x, y, p[i].X * scale, p[i].Y * scale, ex, ey));
                        x = ex; y = ey;
                    }
                }
                if (x != sx || y != sy) r.Add(FontFile.Straight(x, y, sx, sy));
            }
            return r;
        }
    }

    /// <summary>轮廓上的点和线段，以重心为原点，平均半径为 1。没有安装的字体只能找相近的，矩不够准，要沿着轮廓比较。</summary>
    sealed class Contour
    {
        double[] dots, lines; // 均匀取的点（x、y）；折线的每一段（x、y、x、y）
        const int Count = 32;
        readonly Dictionary<Sign, double[]> known = new Dictionary<Sign, double[]>();

        /// <summary>和 s 相差多少，单位是字号。同一个字在图里会出现很多次，算过的记下来。</summary>
        public double Distance(Sign s, double angle)
        {
            if (s.Line == null) return 9;
            int turn = (int)Math.Round(angle / (Math.PI / 2)) & 3;
            double[] d;
            if (!known.TryGetValue(s, out d)) known.Add(s, d = new double[] { -1, -1, -1, -1 });
            if (d[turn] < 0) d[turn] = Distance(s.Line, turn * Math.PI / 2) * s.Shape.Reach;
            return d[turn];
        }

        public Contour(List<double[]> parts, Moments m)
        {
            List<double> l = new List<double>();
            double total = 0, k = 1 / m.Reach;
            foreach (double[] c in parts)
            {
                bool straight = Math.Abs((c[2] - c[0]) * (c[7] - c[1]) - (c[3] - c[1]) * (c[6] - c[0])) + Math.Abs((c[4] - c[0]) * (c[7] - c[1]) - (c[5] - c[1]) * (c[6] - c[0])) < 1e-3 / (k * k);
                int n = straight ? 1 : 5;
                double x = c[0], y = c[1];
                for (int i = 1; i <= n; i++)
                {
                    double t = (double)i / n, u = 1 - t, a = u * u * u * c[0] + 3 * u * u * t * c[2] + 3 * u * t * t * c[4] + t * t * t * c[6], b = u * u * u * c[1] + 3 * u * u * t * c[3] + 3 * u * t * t * c[5] + t * t * t * c[7];
                    l.Add((x - m.X) * k); l.Add((y - m.Y) * k); l.Add((a - m.X) * k); l.Add((b - m.Y) * k);
                    total += Math.Sqrt((a - x) * (a - x) + (b - y) * (b - y)) * k; x = a; y = b;
                }
            }
            lines = l.ToArray(); dots = new double[2 * Count];
            double at = total / Count / 2, done = 0;
            int j = 0;
            for (int i = 0; i < lines.Length && j < Count; i += 4)
            {
                double dx = lines[i + 2] - lines[i], dy = lines[i + 3] - lines[i + 1], len = Math.Sqrt(dx * dx + dy * dy);
                for (; j < Count && at <= done + len; j++, at += total / Count) { double t = len == 0 ? 0 : (at - done) / len; dots[2 * j] = lines[i] + t * dx; dots[2 * j + 1] = lines[i + 1] + t * dy; }
                done += len;
            }
        }

        /// <summary>r 转过 angle 以后，两个轮廓平均离开多远。</summary>
        public double Distance(Contour r, double angle)
        {
            double c = Math.Cos(angle), s = Math.Sin(angle);
            return Math.Max(Mean(r, c, -s), r.Mean(this, c, s)); // 前一个把自己的点转回去
        }

        double Mean(Contour to, double c, double s)
        {
            double sum = 0;
            double[] l = to.lines;
            for (int i = 0; i < dots.Length; i += 2)
            {
                double x = dots[i] * c - dots[i + 1] * s, y = dots[i] * s + dots[i + 1] * c, best = double.MaxValue;
                for (int j = 0; j < l.Length; j += 4)
                {
                    double dx = l[j + 2] - l[j], dy = l[j + 3] - l[j + 1], px = x - l[j], py = y - l[j + 1], q = dx * dx + dy * dy, t = q == 0 ? 0 : (px * dx + py * dy) / q;
                    if (t < 0) t = 0; else if (t > 1) t = 1;
                    px -= t * dx; py -= t * dy;
                    double d = px * px + py * py;
                    if (d < best) best = d;
                }
                sum += best;
            }
            return Math.Sqrt(sum / Count);
        }
    }

    /// <summary>字体里的一个字形。</summary>
    sealed class Sign
    {
        public Contour Line;    // 只有最常用的字体才有
        public Face Face;
        public string Text;     // 连写的字形对应几个字，例如 ti、ffi
        public string Others = ""; // 外形完全一样的别的字，例如希腊字母和西里尔字母
        public double Advance;  // 占的宽度，单位是字号
        public Moments Shape;   // 按字号 1 计算，原点在基线上，y 向下
        public bool Plain;      // 形状太简单（横线、圆点、三角等），单独出现时不能当作文字
    }

    /// <summary>一种字体的一种样式，例如 Arial 粗体。</summary>
    sealed class Face
    {
        public string Family;
        public bool Bold, Italic;
        public int Rank;                // 越小越常用
        public double Space;            // 空格的宽度
        public bool Han;                // 有汉字
        public bool Known;              // 少见的字体，但用它认出过整个词
        public List<Sign> Signs = new List<Sign>(), HanSigns;
        string file;
        int index;
        Face full;

        const double Em = 1000;

        /// <summary>file 是字体文件，TTC 里有好几种字体，用 index 指明。不是普通字体时返回 null。</summary>
        /// <param name="brief">只读英文字母、数字和常用标点，快得多。</param>
        public static Face Open(string file, int index, int rank, bool brief)
        {
            try
            {
                using (FontFile t = new FontFile(file, index))
                {
                    string style = t.Style ?? "";
                    Face f = new Face { file = file, index = index, Family = t.Family, Rank = rank, Bold = Has(style, "Bold"), Italic = Has(style, "Italic") || Has(style, "Oblique") };
                    f.Space = t.Glyph(' ') > 0 ? t.Advance(t.Glyph(' ')) : 0.25;
                    f.Han = t.Glyph(0x7684) > 0;
                    if (t.Glyph('A') == 0 && !f.Han) return null; // 只有图标或别的文字
                    GlyphTypeface slow = t.Outlines ? null : new GlyphTypeface(new Uri(new Uri(file).AbsoluteUri + (index > 0 ? "#" + index : "")));
                    Dictionary<int, Sign> seen = new Dictionary<int, Sign>();
                    Dictionary<int, char> chars = new Dictionary<int, char>();
                    foreach (int[] range in Ranges)
                        for (int c = range[0]; c <= range[1]; c++)
                        {
                            if ((brief || slow != null) && c > 0x7E && (c < 0x2010 || c > 0x2026)) break;
                            int g = c == 0xAD ? 0 : t.Glyph(c);
                            if (g == 0) continue;
                            if (c < 0x10000 && char.IsLetter((char)c) && !chars.ContainsKey(g)) chars.Add(g, (char)c);
                            Sign s;
                            if (!seen.TryGetValue(g, out s)) seen.Add(g, s = f.Add(f.Signs, t, slow, g, char.ConvertFromUtf32(c), Weak(c)));
                            else if (s != null) s.Others += char.ConvertFromUtf32(c);
                        }
                    if (slow == null) foreach (KeyValuePair<int, string> l in t.Joined(chars)) if (!seen.ContainsKey(l.Key)) seen.Add(l.Key, f.Add(f.Signs, t, slow, l.Key, l.Value, false));
                    f.Signs = Distinct(f.Signs);
                    return f;
                }
            }
            catch (Exception) { return null; } // 损坏的或者读不懂的字体文件
        }

        /// <summary>先前只读了一部分字符时，读入其余的。</summary>
        public Face Full() { return full ?? (full = Open(file, index, Rank, false) ?? this); }

        static bool Has(string s, string word) { return s.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0; }

        /// <summary>常用汉字比较多，用到时才读。</summary>
        public void ReadHan()
        {
            if (!Han || HanSigns != null) return;
            List<Sign> r = new List<Sign>();
            try
            {
                Encoding gb = Encoding.GetEncoding(936);
                using (FontFile t = new FontFile(file, index))
                    for (int a = 0xA1; t.Outlines && a <= 0xF7; a++)
                        for (int b = 0xA1; b <= 0xFE; b++)
                        {
                            if (a > 0xA3 && a < 0xB0) continue;
                            string s = gb.GetString(new byte[] { (byte)a, (byte)b });
                            int g = s.Length == 1 && s[0] > 0x2E00 ? t.Glyph(s[0]) : 0;
                            if (g > 0) Add(r, t, null, g, s, a < 0xB0 || "一口日田".IndexOf(s[0]) >= 0);
                        }
            }
            catch (Exception) { }
            HanSigns = Distinct(r);
        }

        Sign Add(List<Sign> to, FontFile t, GlyphTypeface slow, int g, string text, bool plain)
        {
            Moments m = Moments.Of(slow == null ? t.Outline(g) : Moments.Parts(slow.GetGlyphOutline((ushort)g, Em, Em), 1 / Em));
            if (m == null) return null;
            Sign s = new Sign { Face = this, Text = text, Advance = t.Advance(g), Shape = m, Plain = plain || m.Sides < 8 };
            if (Rank < 6 && slow == null && (text[0] < 0x100 || text[0] >= 0xFB00 && text[0] <= 0xFB04)) s.Line = new Contour(t.Outline(g), m);
            to.Add(s);
            return s;
        }

        // 按 C11 排序，方便查找。外形完全一样的（例如拉丁字母 A 和希腊字母 Α）只留先读到的，其余的记在 Others 里
        static List<Sign> Distinct(List<Sign> all)
        {
            Dictionary<Sign, int> order = new Dictionary<Sign, int>();
            foreach (Sign s in all) order.Add(s, order.Count);
            all.Sort(delegate(Sign a, Sign b) { return a.Shape.C11 != b.Shape.C11 ? a.Shape.C11.CompareTo(b.Shape.C11) : order[a].CompareTo(order[b]); });
            List<Sign> r = new List<Sign>();
            foreach (Sign s in all)
            {
                bool had = false;
                for (int i = r.Count - 1; i >= 0 && !had && s.Shape.C11 - r[i].Shape.C11 < 1e-4 * s.Shape.C11; i--)
                {
                    Moments a = r[i].Shape, b = s.Shape;
                    if (Math.Abs(a.Area / b.Area - 1) > 0.002 || Math.Abs(a.X - b.X) > 0.002 || Math.Abs(a.Y - b.Y) > 0.002 || Math.Abs(r[i].Advance - s.Advance) > 0.002 || a.Distance(b, 0) > 0.001) continue;
                    had = true;
                    if (order[s] < order[r[i]]) { s.Others += r[i].Text + r[i].Others; r[i] = s; } else r[i].Others += s.Text + s.Others;
                }
                if (!had) r.Add(s);
            }
            r.Sort(delegate(Sign a, Sign b) { return a.Shape.C11.CompareTo(b.Shape.C11); });
            return r;
        }

        // 先读的优先：同一个字形对应几个字时，取前面的
        static readonly int[][] Ranges = {
            new int[] { 0x21, 0x7E }, new int[] { 0xA1, 0x17F }, new int[] { 0x391, 0x3F6 }, new int[] { 0x401, 0x45F }, new int[] { 0x2010, 0x2044 }, new int[] { 0x20AC, 0x20AC }, new int[] { 0x2100, 0x214F },
            new int[] { 0x2190, 0x21FF }, new int[] { 0x2200, 0x22FF }, new int[] { 0x2308, 0x230B }, new int[] { 0x27E8, 0x27E9 }, new int[] { 0xFB00, 0xFB04 }, new int[] { 0x1D400, 0x1D7FF } };

        static bool Weak(int c)
        {
            return c < 0x80 ? "!\"'()*+,-./:;<=>[\\]^_`|~ILTVXYilovxOo01".IndexOf((char)c) >= 0 : c < 0xC0 || "ĺĻļľĿŀŁłıΓΛΙΟΤΥΧινουχІЇЈГЛОТХЦгіїјлотхцґ".IndexOf((char)c) >= 0 || c >= 0x2010 && c < 0x2100 || c >= 0x2190 && c < 0x2400;
        }
    }

    /// <summary>这台电脑上的字体。读过的留着，下次转换不用再读。</summary>
    static class Library
    {
        public static bool Usual(Face f) { return f.Rank < Common.Length; }

        // 图里最常见的字体排在前面；其余的只在认不出来时才读
        static readonly string[] Common = { "arial", "calibri", "times", "cambria", "segoeui", "helvetica", "verdana", "tahoma", "georgia", "cour", "consola", "trebuc", "corbel", "candara", "constan", "aptos", "msyh", "simsun", "simhei", "deng", "simkai", "simfang" };

        static List<string[]> files; // 文件、第几种
        static readonly List<Face> common = new List<Face>(), others = new List<Face>();
        static bool commonRead, othersRead;

        static int Rank(string file)
        {
            string name = Path.GetFileName(file).ToLowerInvariant();
            if (name.StartsWith("arialuni")) return Common.Length - 1; // 和 Arial 几乎一样，优先用 Arial
            for (int i = 0; i < Common.Length; i++) if (name.StartsWith(Common[i])) return i;
            return Common.Length;
        }

        static void List()
        {
            if (files != null) return;
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string folder = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
            foreach (Microsoft.Win32.RegistryKey root in new Microsoft.Win32.RegistryKey[] { Microsoft.Win32.Registry.LocalMachine, Microsoft.Win32.Registry.CurrentUser })
                using (Microsoft.Win32.RegistryKey k = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"))
                    if (k != null) foreach (string n in k.GetValueNames())
                        {
                            string f = k.GetValue(n) as string;
                            if (string.IsNullOrEmpty(f)) continue;
                            f = Path.Combine(folder, f);
                            string x = Path.GetExtension(f).ToLowerInvariant();
                            if (x == ".ttf" || x == ".otf" || x == ".ttc") seen.Add(f);
                        }
            List<string[]> r = new List<string[]>();
            foreach (string f in seen)
            {
                int n = 1;
                if (f.EndsWith("c", StringComparison.OrdinalIgnoreCase))
                    try { n = FontFile.Count(f); } catch (Exception) { continue; }
                for (int i = 0; i < n; i++) r.Add(new string[] { f, i.ToString() });
            }
            files = r;
        }

        /// <summary>常用字体，或者其余的字体。until 之后不再读新的，已经读到的照样可用。</summary>
        public static List<Face> Get(bool rest, Func<bool> late)
        {
            lock (common)
            {
                List();
                List<Face> to = rest ? others : common;
                if (rest ? othersRead : commonRead) return new List<Face>(to);
                List<string[]> now = files.FindAll(delegate(string[] f) { return Rank(f[0]) < Common.Length != rest; });
                HashSet<string> had = new HashSet<string>();
                foreach (Face f in to) had.Add(f.Family + f.Bold + f.Italic);
                bool stopped = false;
                Parallel.ForEach(now, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Math.Min(8, Environment.ProcessorCount - 1)) }, delegate(string[] f, ParallelLoopState state)
                {
                    if (late()) { stopped = true; state.Stop(); return; }
                    Face x = Face.Open(f[0], int.Parse(f[1]), Rank(f[0]), rest);
                    if (x != null) lock (had) if (had.Add(x.Family + x.Bold + x.Italic)) to.Add(x);
                });
                if (!stopped) { if (rest) othersRead = true; else commonRead = true; }
                to.Sort(delegate(Face a, Face b) { return a.Rank != b.Rank ? a.Rank.CompareTo(b.Rank) : string.CompareOrdinal(a.Family, b.Family); });
                return new List<Face>(to);
            }
        }
    }
}
