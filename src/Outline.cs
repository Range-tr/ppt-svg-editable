// SVG 里的几何计算：坐标变换、路径顶点（用来放线条标记）和图形的范围。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace PptSvgEditable
{
    /// <summary>二维仿射变换，和 SVG 的 matrix(a b c d e f) 写法一致。</summary>
    struct Affine
    {
        public double A, B, C, D, E, F;
        public Affine(double a, double b, double c, double d, double e, double f) { A = a; B = b; C = c; D = d; E = e; F = f; }
        public static readonly Affine Identity = new Affine(1, 0, 0, 1, 0, 0);
        public double Det { get { return A * D - B * C; } }

        /// <summary>先做 n，再做 m。</summary>
        public static Affine operator *(Affine m, Affine n)
        {
            return new Affine(m.A * n.A + m.C * n.B, m.B * n.A + m.D * n.B, m.A * n.C + m.C * n.D, m.B * n.C + m.D * n.D,
                m.A * n.E + m.C * n.F + m.E, m.B * n.E + m.D * n.F + m.F);
        }

        public double[] At(double x, double y) { return new double[] { A * x + C * y + E, B * x + D * y + F }; }

        public Affine Inverse()
        {
            double d = Det;
            return new Affine(D / d, -B / d, -C / d, A / d, (C * F - D * E) / d, (B * E - A * F) / d);
        }

        public static Affine Move(double x, double y) { return new Affine(1, 0, 0, 1, x, y); }
        public static Affine Zoom(double x, double y) { return new Affine(x, 0, 0, y, 0, 0); }
        public static Affine Turn(double degrees)
        {
            double r = degrees * Math.PI / 180, c = Math.Cos(r), s = Math.Sin(r);
            return new Affine(c, s, -s, c, 0, 0);
        }

        /// <summary>解析 transform 属性。</summary>
        public static Affine Parse(string text)
        {
            Affine m = Identity;
            if (string.IsNullOrEmpty(text)) return m;
            if (text.StartsWith("matrix(", StringComparison.Ordinal) && text.IndexOf(')') == text.Length - 1) // 最常见的写法，不用正则表达式，快得多
            {
                double[] v = Outline.Numbers(text.Substring(7, text.Length - 8));
                return v.Length == 6 ? new Affine(v[0], v[1], v[2], v[3], v[4], v[5]) : m;
            }
            foreach (Match x in Regex.Matches(text, @"(\w+)\s*\(([^)]*)\)"))
            {
                double[] v = Outline.Numbers(x.Groups[2].Value);
                if (v.Length == 0) continue;
                double second = v.Length > 1 ? v[1] : 0;
                switch (x.Groups[1].Value)
                {
                    case "matrix": if (v.Length == 6) m = m * new Affine(v[0], v[1], v[2], v[3], v[4], v[5]); break;
                    case "translate": m = m * Move(v[0], second); break;
                    case "scale": m = m * Zoom(v[0], v.Length > 1 ? v[1] : v[0]); break;
                    case "rotate": m = v.Length == 3 ? m * Move(v[1], v[2]) * Turn(v[0]) * Move(-v[1], -v[2]) : m * Turn(v[0]); break;
                    case "skewX": m = m * new Affine(1, 0, Math.Tan(v[0] * Math.PI / 180), 1, 0, 0); break;
                    case "skewY": m = m * new Affine(1, Math.Tan(v[0] * Math.PI / 180), 0, 1, 0, 0); break;
                }
            }
            return m;
        }

        public override string ToString()
        {
            return string.Format(CultureInfo.InvariantCulture, "matrix({0:0.########} {1:0.########} {2:0.########} {3:0.########} {4:0.######} {5:0.######})", A, B, C, D, E, F);
        }
    }

    /// <summary>一个图形的轮廓：顶点、顶点处的走向和范围。</summary>
    sealed class Outline
    {
        public sealed class Vertex { public double X, Y; public double? In, Out; } // 走向的角度，单位是度

        public readonly List<Vertex> Vertices = new List<Vertex>();
        double x0 = double.MaxValue, y0 = double.MaxValue, x1 = double.MinValue, y1 = double.MinValue;
        double x, y, sx, sy; // 当前点和子路径的起点
        readonly StringBuilder data = new StringBuilder();

        /// <summary>整理过的路径，只含 M、L、C、Z 和绝对坐标。</summary>
        public string Data { get { return whole ?? (whole = data.ToString()); } }
        string whole; // 读取时路径已经完整

        void Write(char c, params double[] v)
        {
            data.Append(c);
            foreach (double n in v) data.Append(n.ToString("0.########", CultureInfo.InvariantCulture)).Append(' ');
        }

        public bool Empty { get { return x1 < x0; } }
        public double Left { get { return x0; } }
        public double Top { get { return y0; } }
        public double Width { get { return x1 - x0; } }
        public double Height { get { return y1 - y0; } }

        public static double[] Numbers(string s)
        {
            List<double> r = new List<double>();
            if (s != null)
                for (int at = 0, end; (end = Next(s, ref at)) > 0; at = end) r.Add(double.Parse(s.Substring(at, end - at), NumberStyles.Float, CultureInfo.InvariantCulture));
            return r.ToArray();
        }

        /// <summary>从 at 开始找下一个数字，at 改为它的开头，返回它的末尾；没有了返回 0。一张图里有几十万个数字，用正则表达式找太慢。</summary>
        public static int Next(string s, ref int at)
        {
            for (int i = at; i < s.Length; i++)
            {
                int j = i;
                if (s[j] == '+' || s[j] == '-') j++;
                int whole = j;
                while (j < s.Length && s[j] >= '0' && s[j] <= '9') j++;
                bool digits = j > whole;
                if (j < s.Length && s[j] == '.')
                {
                    int part = j + 1;
                    while (part < s.Length && s[part] >= '0' && s[part] <= '9') part++;
                    if (digits || part > j + 1) { j = part; digits = true; }
                }
                if (!digits) continue;
                if (j < s.Length && (s[j] == 'e' || s[j] == 'E'))
                {
                    int k = j + 1;
                    if (k < s.Length && (s[k] == '+' || s[k] == '-')) k++;
                    int power = k;
                    while (k < s.Length && s[k] >= '0' && s[k] <= '9') k++;
                    if (k > power) j = k;
                }
                at = i;
                return j;
            }
            return 0;
        }

        /// <summary>把每个数字换成另一个，其余的字符不动。change 的第二个参数是第几个数字。</summary>
        public static string Change(string s, Func<double, int, string> change)
        {
            StringBuilder b = new StringBuilder(s.Length + 16);
            int from = 0, n = 0;
            for (int at = 0, end; (end = Next(s, ref at)) > 0; at = from = end)
                b.Append(s, from, at - from).Append(change(double.Parse(s.Substring(at, end - at), NumberStyles.Float, CultureInfo.InvariantCulture), n++));
            return b.Append(s, from, s.Length - from).ToString();
        }

        void Grow(double px, double py)
        {
            x0 = Math.Min(x0, px); x1 = Math.Max(x1, px); y0 = Math.Min(y0, py); y1 = Math.Max(y1, py);
        }

        void Start(double px, double py)
        {
            Vertices.Add(new Vertex { X = px, Y = py });
            Grow(px, py); x = sx = px; y = sy = py;
            Write('M', px, py);
        }

        void Line(double px, double py) { Curve(x, y, px, py, px, py); }

        // 三次贝塞尔曲线；直线是它的特例
        void Curve(double ax, double ay, double bx, double by, double px, double py)
        {
            if (Vertices.Count == 0) Start(x, y);
            if (ax == x && ay == y && bx == px && by == py) Write('L', px, py); else Write('C', ax, ay, bx, by, px, py);
            double[] cx = { x, ax, bx, px }, cy = { y, ay, by, py };
            for (int i = 1; i <= 16; i++) // 只求范围，取样足够
            {
                double t = i / 16.0, u = 1 - t;
                Grow(u * u * u * x + 3 * u * u * t * ax + 3 * u * t * t * bx + t * t * t * px, u * u * u * y + 3 * u * u * t * ay + 3 * u * t * t * by + t * t * t * py);
            }
            double? go = null, come = null;
            for (int i = 1; i < 4 && go == null; i++) go = Angle(cx[i] - x, cy[i] - y);
            for (int i = 2; i >= 0 && come == null; i--) come = Angle(px - cx[i], py - cy[i]);
            Vertices[Vertices.Count - 1].Out = go;
            Vertices.Add(new Vertex { X = px, Y = py, In = come });
            x = px; y = py;
        }

        static double? Angle(double dx, double dy)
        {
            if (Math.Abs(dx) < 1e-9 && Math.Abs(dy) < 1e-9) return null;
            return Math.Atan2(dy, dx) * 180 / Math.PI;
        }

        void Arc(double rx, double ry, double turn, bool large, bool sweep, double px, double py)
        {
            rx = Math.Abs(rx); ry = Math.Abs(ry);
            if (rx < 1e-9 || ry < 1e-9 || (px == x && py == y)) { Line(px, py); return; }
            double f = turn * Math.PI / 180, c = Math.Cos(f), s = Math.Sin(f);
            double ax = c * (x - px) / 2 + s * (y - py) / 2, ay = -s * (x - px) / 2 + c * (y - py) / 2;
            double k = ax * ax / (rx * rx) + ay * ay / (ry * ry);
            if (k > 1) { rx *= Math.Sqrt(k); ry *= Math.Sqrt(k); }
            double q = Math.Sqrt(Math.Max(0, (rx * rx * ry * ry - rx * rx * ay * ay - ry * ry * ax * ax) / (rx * rx * ay * ay + ry * ry * ax * ax)));
            if (large == sweep) q = -q;
            double ox = q * rx * ay / ry, oy = -q * ry * ax / rx;
            double cx = c * ox - s * oy + (x + px) / 2, cy = s * ox + c * oy + (y + py) / 2;
            double a = Math.Atan2((ay - oy) / ry, (ax - ox) / rx), b = Math.Atan2((-ay - oy) / ry, (-ax - ox) / rx) - a;
            if (sweep && b < 0) b += 2 * Math.PI; else if (!sweep && b > 0) b -= 2 * Math.PI;
            int n = (int)Math.Ceiling(Math.Abs(b) / (Math.PI / 2) - 1e-9), first = Vertices.Count - 1;
            double d = b / n, h = 4 / 3.0 * Math.Tan(d / 4);
            for (int i = 0; i < n; i++, a += d)
            {
                double u1 = Math.Cos(a) - h * Math.Sin(a), v1 = Math.Sin(a) + h * Math.Cos(a), e = a + d;
                double u2 = Math.Cos(e) + h * Math.Sin(e), v2 = Math.Sin(e) - h * Math.Cos(e), u3 = Math.Cos(e), v3 = Math.Sin(e);
                Curve(cx + c * rx * u1 - s * ry * v1, cy + s * rx * u1 + c * ry * v1, cx + c * rx * u2 - s * ry * v2, cy + s * rx * u2 + c * ry * v2,
                    i == n - 1 ? px : cx + c * rx * u3 - s * ry * v3, i == n - 1 ? py : cy + s * rx * u3 + c * ry * v3);
            }
            if (n > 1) Vertices.RemoveRange(Vertices.Count - n, n - 1); // 圆弧中间分段的点不是顶点
        }

        void Close()
        {
            if (Vertices.Count == 0) return;
            if (Math.Abs(x - sx) > 1e-9 || Math.Abs(y - sy) > 1e-9) Line(sx, sy);
            x = sx; y = sy;
            data.Append('Z');
        }

        static readonly char[] Letters = "MmLlHhVvCcSsQqTtAaZz".ToCharArray();

        [ThreadStatic] static Dictionary<string, Outline> known;

        /// <summary>同样的路径（例如反复引用的字形）只解析一次。</summary>
        public static Outline Path(string d)
        {
            if (d == null || d.Length < 15 || d.Length > 5000) return Read(d);
            Outline o;
            if (known == null || known.Count > 3000) known = new Dictionary<string, Outline>();
            if (!known.TryGetValue(d, out o)) known.Add(d, o = Read(d));
            return o;
        }

        static Outline Read(string d)
        {
            Outline o = new Outline();
            char last = ' ';
            double hx = 0, hy = 0; // 上一段的控制点，S 和 T 用
            d = d ?? "";
            for (int next, begin = d.IndexOfAny(Letters); begin >= 0; begin = next)
            {
                next = d.IndexOfAny(Letters, begin + 1);
                string rest = d.Substring(begin + 1, (next < 0 ? d.Length : next) - begin - 1);
                char c = d[begin], k = char.ToUpperInvariant(c);
                double[] v = k == 'A' ? ArcNumbers(rest) : Numbers(rest);
                if (k == 'Z') { o.Close(); last = 'Z'; continue; }
                int n = k == 'H' || k == 'V' ? 1 : k == 'C' ? 6 : k == 'S' || k == 'Q' ? 4 : k == 'A' ? 7 : 2;
                for (int i = 0; i + n <= v.Length; i += n)
                {
                    double x = o.x, y = o.y, ox = char.IsLower(c) ? x : 0, oy = char.IsLower(c) ? y : 0;
                    double ex = ox + v[i + n - (n > 1 ? 2 : 1)], ey = oy + v[i + n - 1];
                    switch (k)
                    {
                        case 'M': if (i == 0) o.Start(ex, ey); else o.Line(ex, ey); break;
                        case 'L': o.Line(ex, ey); break;
                        case 'H': o.Line(ox + v[i], y); break;
                        case 'V': o.Line(x, oy + v[i]); break;
                        case 'C': hx = ox + v[i + 2]; hy = oy + v[i + 3]; o.Curve(ox + v[i], oy + v[i + 1], hx, hy, ex, ey); break;
                        case 'S':
                            double ax = last == 'C' || last == 'S' ? 2 * x - hx : x, ay = last == 'C' || last == 'S' ? 2 * y - hy : y;
                            hx = ox + v[i]; hy = oy + v[i + 1]; o.Curve(ax, ay, hx, hy, ex, ey); break;
                        case 'Q':
                        case 'T':
                            if (k == 'Q') { hx = ox + v[i]; hy = oy + v[i + 1]; }
                            else { bool smooth = last == 'Q' || last == 'T'; hx = smooth ? 2 * x - hx : x; hy = smooth ? 2 * y - hy : y; }
                            o.Curve(x + (hx - x) * 2 / 3, y + (hy - y) * 2 / 3, ex + (hx - ex) * 2 / 3, ey + (hy - ey) * 2 / 3, ex, ey); break;
                        case 'A': o.Arc(v[i], v[i + 1], v[i + 2], v[i + 3] != 0, v[i + 4] != 0, ex, ey); break;
                    }
                    last = k;
                }
            }
            return o;
        }

        // 圆弧的两个标志位可以和后面的数字连写，例如 "a1 1 0 01.5 2"
        static double[] ArcNumbers(string s)
        {
            List<double> r = new List<double>();
            int at = 0;
            while (at < s.Length)
            {
                Match m = Regex.Match(s.Substring(at), r.Count % 7 == 3 || r.Count % 7 == 4 ? @"^[\s,]*([01])" : @"^[\s,]*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)");
                if (!m.Success) break;
                r.Add(double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)); at += m.Length;
            }
            return r.ToArray();
        }

        public static Outline Polygon(string points, bool close)
        {
            Outline o = new Outline();
            double[] v = Numbers(points);
            for (int i = 0; i + 1 < v.Length; i += 2) if (i == 0) o.Start(v[0], v[1]); else o.Line(v[i], v[i + 1]);
            if (close) o.Close();
            return o;
        }

        public static Outline Box(double x, double y, double w, double h)
        {
            Outline o = new Outline();
            o.Grow(x, y); o.Grow(x + w, y + h);
            return o;
        }
    }
}
