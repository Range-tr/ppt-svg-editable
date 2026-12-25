// 滤镜里较少见的几步：引用别的图形、平铺、噪声、扭曲、卷积、光照，以及各种混合模式。蒙版里的文字也在这里画。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // feImage 引用的图形或图片
        float[] Cited(XmlElement p, int w, int h, Matrix at, Rect shape, bool box)
        {
            string id = Link(p);
            XmlElement e = null;
            if (id != null) { if (!ids.TryGetValue(id, out e)) return new float[w * h * 4]; }
            else
            {
                Rect all = Rect.Transform(new Rect(0, 0, w, h), Inverse(at));
                e = (XmlElement)doc.CreateElement("image", Svg);
                foreach (XmlAttribute a in p.Attributes) if (a.LocalName == "href" || a.Name == "preserveAspectRatio") e.SetAttribute(a.LocalName, a.NamespaceURI, a.Value);
                e.SetAttribute("x", Text(box ? shape.X + Get(p, "x", 0) * shape.Width : Get(p, "x", shape.X))); e.SetAttribute("y", Text(box ? shape.Y + Get(p, "y", 0) * shape.Height : Get(p, "y", shape.Y)));
                e.SetAttribute("width", Text(box ? Get(p, "width", 1) * shape.Width : Get(p, "width", shape.Width))); e.SetAttribute("height", Text(box ? Get(p, "height", 1) * shape.Height : Get(p, "height", shape.Height)));
            }
            Sheet s = Layer(w, h, at, delegate(DrawingContext dc) { Place(dc, e, at, w, h, 20); });
            float[] r = new float[s.Px.Length];
            for (int i = 0; i < r.Length; i++) r[i] = s.Px[i] / 255f;
            return r;
        }

        static float[] Tile(float[] a, XmlElement from, int w, int h, Matrix at, Rect shape, bool box)
        {
            if (from == null || !from.HasAttribute("width") || !from.HasAttribute("height")) return a;
            Rect one = Rect.Transform(box ? new Rect(shape.X + Get(from, "x", 0) * shape.Width, shape.Y + Get(from, "y", 0) * shape.Height, Math.Max(0, Get(from, "width", 0) * shape.Width), Math.Max(0, Get(from, "height", 0) * shape.Height))
                : new Rect(Get(from, "x", shape.X), Get(from, "y", shape.Y), Math.Max(0, Get(from, "width", 0)), Math.Max(0, Get(from, "height", 0))), at);
            float[] r = new float[a.Length];
            if (one.Width < 0.5 || one.Height < 0.5) return r;
            for (int y = 0, i = 0; y < h; y++)
                for (int x = 0; x < w; x++, i += 4)
                {
                    int u = (int)(one.X + ((x + 0.5 - one.X) % one.Width + one.Width) % one.Width), v = (int)(one.Y + ((y + 0.5 - one.Y) % one.Height + one.Height) % one.Height);
                    if (u < 0 || v < 0 || u >= w || v >= h) continue;
                    Array.Copy(a, (v * w + u) * 4, r, i, 4);
                }
            return r;
        }

        // ---------- 噪声，算法和 SVG 规范里的一样，花纹才会相同 ----------

        sealed class Grain
        {
            readonly int[] lattice = new int[514];
            readonly double[,,] g = new double[4, 514, 2];

            static long Next(long seed) { long r = 16807 * (seed % 127773) - 2836 * (seed / 127773); return r <= 0 ? r + 2147483647 : r; }

            public Grain(long seed)
            {
                if (seed <= 0) seed = -(seed % 2147483646) + 1;
                if (seed > 2147483646) seed = 2147483646;
                for (int k = 0; k < 4; k++)
                    for (int i = 0; i < 256; i++)
                    {
                        lattice[i] = i;
                        for (int j = 0; j < 2; j++) g[k, i, j] = (double)(((seed = Next(seed)) % 512) - 256) / 256;
                        double s = Math.Sqrt(g[k, i, 0] * g[k, i, 0] + g[k, i, 1] * g[k, i, 1]);
                        g[k, i, 0] /= s; g[k, i, 1] /= s;
                    }
                for (int i = 255; i > 0; i--) { int k = lattice[i], j = (int)((seed = Next(seed)) % 256); lattice[i] = lattice[j]; lattice[j] = k; }
                for (int i = 0; i < 258; i++)
                {
                    lattice[256 + i] = lattice[i];
                    for (int k = 0; k < 4; k++) for (int j = 0; j < 2; j++) g[k, 256 + i, j] = g[k, i, j];
                }
            }

            double Noise(int c, double x, double y)
            {
                double t = x + 4096, u = y + 4096;
                int x0 = (int)t & 255, x1 = (x0 + 1) & 255, y0 = (int)u & 255, y1 = (y0 + 1) & 255;
                double rx = t - (int)t, ry = u - (int)u, sx = rx * rx * (3 - 2 * rx), sy = ry * ry * (3 - 2 * ry);
                int i = lattice[x0], j = lattice[x1], a = lattice[i + y0], b = lattice[j + y0], d = lattice[i + y1], e = lattice[j + y1];
                double p = rx * g[c, a, 0] + ry * g[c, a, 1], q = (rx - 1) * g[c, b, 0] + ry * g[c, b, 1];
                double m = p + sx * (q - p);
                p = rx * g[c, d, 0] + (ry - 1) * g[c, d, 1]; q = (rx - 1) * g[c, e, 0] + (ry - 1) * g[c, e, 1];
                double n = p + sx * (q - p);
                return m + sy * (n - m);
            }

            public double At(int c, double x, double y, double fx, double fy, int octaves, bool fractal)
            {
                double sum = 0, k = 1;
                x *= fx; y *= fy;
                for (int i = 0; i < octaves; i++, x *= 2, y *= 2, k *= 2) { double n = Noise(c, x, y); sum += (fractal ? n : Math.Abs(n)) / k; }
                return Math.Max(0, Math.Min(1, fractal ? (sum + 1) / 2 : sum));
            }
        }

        static float[] Turbulence(XmlElement p, int w, int h, Matrix at)
        {
            double[] f = Outline.Numbers(p.GetAttribute("baseFrequency"));
            float[] r = new float[w * h * 4];
            Grain grain = new Grain((long)Math.Round(Get(p, "seed", 0)));
            bool fractal = p.GetAttribute("type") == "fractalNoise";
            int octaves = (int)Math.Max(0, Math.Min(9, Get(p, "numOctaves", 1)));
            double fx = f.Length > 0 ? f[0] : 0, fy = f.Length > 1 ? f[1] : fx;
            Matrix back = Inverse(at);
            System.Threading.Tasks.Parallel.For(0, h, delegate(int y)
            {
                for (int x = 0, i = y * w * 4; x < w; x++, i += 4)
                {
                    Point q = back.Transform(new Point(x, y));
                    double alpha = grain.At(3, q.X, q.Y, fx, fy, octaves, fractal);
                    r[i + 3] = (float)alpha;
                    for (int c = 0; c < 3; c++) r[i + 2 - c] = (float)(grain.At(c, q.X, q.Y, fx, fy, octaves, fractal) * alpha);
                }
            });
            return r;
        }

        static float[] Shift(XmlElement p, float[] a, float[] b, int w, int h, double kx, double ky)
        {
            double k = Get(p, "scale", 0);
            int cx = "BGRA".IndexOf((p.GetAttribute("xChannelSelector") + "A")[0]), cy = "BGRA".IndexOf((p.GetAttribute("yChannelSelector") + "A")[0]);
            if (cx < 0) cx = 3;
            if (cy < 0) cy = 3;
            float[] r = new float[a.Length];
            for (int y = 0, i = 0; y < h; y++)
                for (int x = 0; x < w; x++, i += 4)
                {
                    float alpha = b[i + 3];
                    double u = cx == 3 ? alpha : alpha > 0 ? b[i + cx] / alpha : 0, v = cy == 3 ? alpha : alpha > 0 ? b[i + cy] / alpha : 0;
                    int fx = (int)Math.Floor(x + 0.5 + k * kx * (u - 0.5)), fy = (int)Math.Floor(y + 0.5 + k * ky * (v - 0.5));
                    if (fx >= 0 && fy >= 0 && fx < w && fy < h) Array.Copy(a, (fy * w + fx) * 4, r, i, 4);
                }
            return r;
        }

        // 每一格按原图的一个像素算，放大以后效果才一样
        static float[] Convolve(XmlElement p, float[] a, int w, int h, double kx, double ky)
        {
            double[] order = Outline.Numbers(p.GetAttribute("order")), m = Outline.Numbers(p.GetAttribute("kernelMatrix"));
            int ox = order.Length > 0 ? (int)order[0] : 3, oy = order.Length > 1 ? (int)order[1] : ox;
            if (ox < 1 || oy < 1 || m.Length != ox * oy) return a;
            if (ox * oy > 81) throw new Beyond();
            double sum = 0;
            foreach (double v in m) sum += v;
            double by = Get(p, "divisor", 0), bias = Get(p, "bias", 0);
            if (by == 0) by = sum == 0 ? 1 : sum;
            int tx = (int)Get(p, "targetX", ox / 2), ty = (int)Get(p, "targetY", oy / 2), sx = Math.Max(1, (int)Math.Round(kx)), sy = Math.Max(1, (int)Math.Round(ky));
            string edge = p.GetAttribute("edgeMode");
            bool keep = p.GetAttribute("preserveAlpha") == "true";
            float[] r = new float[a.Length];
            System.Threading.Tasks.Parallel.For(0, h, delegate(int y)
            {
                for (int x = 0; x < w; x++)
                {
                    int i = (y * w + x) * 4;
                    double B = 0, G = 0, R = 0, A = 0;
                    for (int v = 0; v < oy; v++)
                        for (int u = 0; u < ox; u++)
                        {
                            int fx = x + (u - tx) * sx, fy = y + (v - ty) * sy;
                            if (edge == "none") { if (fx < 0 || fy < 0 || fx >= w || fy >= h) continue; }
                            else if (edge == "wrap") { fx = (fx % w + w) % w; fy = (fy % h + h) % h; }
                            else { fx = Math.Max(0, Math.Min(w - 1, fx)); fy = Math.Max(0, Math.Min(h - 1, fy)); }
                            double k = m[(oy - 1 - v) * ox + ox - 1 - u];
                            int j = (fy * w + fx) * 4;
                            double q = keep && a[j + 3] > 0 ? k / a[j + 3] : k;
                            B += a[j] * q; G += a[j + 1] * q; R += a[j + 2] * q; A += a[j + 3] * k;
                        }
                    double alpha = keep ? a[i + 3] : Math.Max(0, Math.Min(1, A / by + bias)), top = keep ? 1 : alpha, times = keep ? alpha : 1;
                    r[i + 3] = (float)alpha;
                    r[i] = (float)(Math.Max(0, Math.Min(top, B / by + bias * top)) * times); r[i + 1] = (float)(Math.Max(0, Math.Min(top, G / by + bias * top)) * times); r[i + 2] = (float)(Math.Max(0, Math.Min(top, R / by + bias * top)) * times);
                }
            });
            return r;
        }

        // 把透明度当作高低起伏，算出光照
        float[] Lit(XmlElement p, float[] a, int w, int h, Matrix at, Rect shape, bool box, bool linear)
        {
            XmlElement light = null;
            foreach (XmlNode n in p.ChildNodes) if (n is XmlElement && n.LocalName.EndsWith("Light")) light = (XmlElement)n;
            float[] r = new float[a.Length];
            if (light == null) return r;
            bool shine = p.LocalName == "feSpecularLighting";
            double high = Get(p, "surfaceScale", 1), k = Get(p, shine ? "specularConstant" : "diffuseConstant", 1), power = Get(p, "specularExponent", 1), one = 1;
            double scale = Math.Sqrt(Math.Abs(at.Determinant));
            double pixel = scale;
            if (box) { at = new Matrix(shape.Width, 0, 0, shape.Height, shape.X, shape.Y) * at; scale *= Math.Sqrt((shape.Width * shape.Width + shape.Height * shape.Height) / 2); }
            System.Drawing.Color c = Parse(Own(p, "lighting-color") ?? "white", p, ref one);
            double[] color = { c.B / 255.0, c.G / 255.0, c.R / 255.0 };
            if (linear) for (int i = 0; i < 3; i++) color[i] = color[i] <= 0.04045 ? color[i] / 12.92 : Math.Pow((color[i] + 0.055) / 1.055, 2.4);
            string kind = light.LocalName;
            double turn = Get(light, "azimuth", 0) * Math.PI / 180, up = Get(light, "elevation", 0) * Math.PI / 180;
            Vector3 far = new Vector3(Math.Cos(turn) * Math.Cos(up), Math.Sin(turn) * Math.Cos(up), Math.Sin(up));
            Point spot = at.Transform(new Point(Get(light, "x", 0), Get(light, "y", 0))), aim = at.Transform(new Point(Get(light, "pointsAtX", 0), Get(light, "pointsAtY", 0)));
            Vector3 lamp = new Vector3(spot.X, spot.Y, Get(light, "z", 0) * scale), axis = new Vector3(aim.X, aim.Y, Get(light, "pointsAtZ", 0) * scale).Minus(lamp).Unit();
            double focus = Get(light, "specularExponent", 1), cone = light.HasAttribute("limitingConeAngle") ? Math.Cos(Math.Abs(Get(light, "limitingConeAngle", 90)) * Math.PI / 180) : -1;
            int step = Math.Max(1, (int)Math.Round(pixel)); // 起伏按原图的一个像素算
            System.Threading.Tasks.Parallel.For(0, h, delegate(int y)
            {
                for (int x = 0; x < w; x++)
                {
                    int l = Math.Max(0, x - step), q = Math.Min(w - 1, x + step), t = Math.Max(0, y - step), b = Math.Min(h - 1, y + step), i = (y * w + x) * 4;
                    Func<int, int, double> z = delegate(int u, int v) { return a[(v * w + u) * 4 + 3]; };
                    double nx = z(q, t) + 2 * z(q, y) + z(q, b) - z(l, t) - 2 * z(l, y) - z(l, b), ny = z(l, b) + 2 * z(x, b) + z(q, b) - z(l, t) - 2 * z(x, t) - z(q, t);
                    Vector3 n = new Vector3(-high * nx / 4 * 2 * step / Math.Max(1, q - l), -high * ny / 4 * 2 * step / Math.Max(1, b - t), 1).Unit();
                    Vector3 to = kind == "feDistantLight" ? far : lamp.Minus(new Vector3(x, y, high * z(x, y) * scale)).Unit();
                    double bright = 1;
                    if (kind == "feSpotLight")
                    {
                        double s = -to.Dot(axis);
                        bright = s <= 0 || s < cone ? 0 : Math.Pow(s, focus);
                    }
                    double v2 = shine ? Math.Pow(Math.Max(0, n.Dot(new Vector3(to.X, to.Y, to.Z + 1).Unit())), power) : Math.Max(0, n.Dot(to));
                    double most = 0;
                    for (int j = 0; j < 3; j++) { double v = Math.Max(0, Math.Min(1, k * v2 * bright * color[j])); r[i + j] = (float)v; most = Math.Max(most, v); }
                    r[i + 3] = shine ? (float)most : 1;
                }
            });
            return r;
        }

        struct Vector3
        {
            public readonly double X, Y, Z;
            public Vector3(double x, double y, double z) { X = x; Y = y; Z = z; }
            public double Dot(Vector3 o) { return X * o.X + Y * o.Y + Z * o.Z; }
            public Vector3 Minus(Vector3 o) { return new Vector3(X - o.X, Y - o.Y, Z - o.Z); }
            public Vector3 Unit() { double n = Math.Sqrt(Dot(this)); return n > 0 ? new Vector3(X / n, Y / n, Z / n) : this; }
        }

        // ---------- 混合模式。s 是上面的颜色，d 是下面的 ----------

        static float Mixed(string mode, float s, float d)
        {
            switch (mode)
            {
                case "multiply": return s * d;
                case "screen": return s + d - s * d;
                case "darken": return Math.Min(s, d);
                case "lighten": return Math.Max(s, d);
                case "overlay": return d <= 0.5f ? 2 * s * d : 1 - 2 * (1 - s) * (1 - d);
                case "hard-light": return s <= 0.5f ? 2 * s * d : 1 - 2 * (1 - s) * (1 - d);
                case "color-dodge": return d <= 0 ? 0 : s >= 1 ? 1 : Math.Min(1, d / (1 - s));
                case "color-burn": return d >= 1 ? 1 : s <= 0 ? 0 : 1 - Math.Min(1, (1 - d) / s);
                case "soft-light": return s <= 0.5f ? d - (1 - 2 * s) * d * (1 - d) : d + (2 * s - 1) * ((d <= 0.25f ? ((16 * d - 12) * d + 4) * d : (float)Math.Sqrt(d)) - d);
                case "difference": return Math.Abs(s - d);
                case "exclusion": return s + d - 2 * s * d;
                default: throw new Beyond();
            }
        }

        static double Lum(double[] c) { return 0.11 * c[0] + 0.59 * c[1] + 0.3 * c[2]; }

        static double[] Lit(double[] c, double l)
        {
            double d = l - Lum(c);
            double[] r = { c[0] + d, c[1] + d, c[2] + d };
            double n = Math.Min(r[0], Math.Min(r[1], r[2])), x = Math.Max(r[0], Math.Max(r[1], r[2]));
            for (int i = 0; i < 3; i++)
            {
                if (n < 0) r[i] = l + (r[i] - l) * l / (l - n);
                if (x > 1) r[i] = l + (r[i] - l) * (1 - l) / (x - l);
            }
            return r;
        }

        static double[] Vivid(double[] c, double s)
        {
            double n = Math.Min(c[0], Math.Min(c[1], c[2])), x = Math.Max(c[0], Math.Max(c[1], c[2]));
            return x > n ? new double[] { (c[0] - n) * s / (x - n), (c[1] - n) * s / (x - n), (c[2] - n) * s / (x - n) } : new double[3];
        }

        static double Range(double[] c) { return Math.Max(c[0], Math.Max(c[1], c[2])) - Math.Min(c[0], Math.Min(c[1], c[2])); }

        static double[] Tinted(string mode, double[] s, double[] d)
        {
            switch (mode)
            {
                case "hue": return Lit(Vivid(s, Range(d)), Lum(d));
                case "saturation": return Lit(Vivid(d, Range(s)), Lum(d));
                case "color": return Lit(s, Lum(d));
                default: return Lit(d, Lum(s)); // luminosity
            }
        }

        // 正片叠底之类的混合模式，PowerPoint 没有。图形保留，只在和下面的内容重叠、颜色不一样的地方盖一小张图片
        const string Mingled = "//*[contains(@style,'mix-blend-mode') or @mix-blend-mode]";
        XmlElement until; // 画到这个元素为止
        bool arrived;

        bool Melt(double fine)
        {
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement e in doc.SelectNodes(Mingled)) if (e.NamespaceURI == Svg) all.Add(e);
            System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
            bool any = false;
            foreach (XmlElement e in all)
            {
                string mode = Own(e, "mix-blend-mode");
                if (mode == null || mode == "normal" || !Alive(e)) continue;
                XmlElement over = null;
                try { if (clock.ElapsedMilliseconds < 5000) over = Melted(e, mode, fine); }
                catch (Exception x) { if (x is OutOfMemoryException) break; }
                finally { until = null; arrived = false; }
                SetStyle(e, "mix-blend-mode", "normal"); any = true;
                if (over != null) e.ParentNode.InsertAfter(over, e);
            }
            return any;
        }

        XmlElement Melted(XmlElement e, string mode, double fine)
        {
            Affine own = Affine.Parse(e.GetAttribute("transform")), rel = own;
            XmlElement top = e.ParentNode as XmlElement;
            while (top != null && top.ParentNode is XmlElement)
            {
                string blend = Own(top, "mix-blend-mode");
                if (Number(Own(top, "opacity"), 1) < 1 || Pointed(top, "mask") != null || Pointed(top, "filter") != null || Own(top, "isolation") == "isolate" || blend != null && blend != "normal") break;
                rel = Affine.Parse(top.GetAttribute("transform")) * rel;
                top = (XmlElement)top.ParentNode;
            }
            if (top == null || Math.Abs(rel.Det) < 1e-12 || Math.Abs(own.Det) < 1e-12) return null;
            Affine space = rel;
            for (XmlElement x = top; x != null; x = x.ParentNode as XmlElement) space = Affine.Parse(x.GetAttribute("transform")) * space;
            Rect box = Reach(e, 0), all = Everything(e);
            if (!all.IsEmpty) box.Intersect(all);
            if (box.IsEmpty || box.Width <= 0 || box.Height <= 0) return null;
            double k = Math.Min(Math.Min(fine * Math.Sqrt(Math.Abs(space.Det)), Math.Sqrt(2000000 / (box.Width * box.Height))), Math.Min(4000 / box.Width, 4000 / box.Height));
            int w = Math.Max(1, (int)Math.Round(box.Width * k)), h = Math.Max(1, (int)Math.Round(box.Height * k));
            Matrix at = new Matrix(w / box.Width, 0, 0, h / box.Height, -box.X * w / box.Width, -box.Y * h / box.Height), up = Flat(own.Inverse()) * at, down = Flat(rel.Inverse()) * at;
            Sheet s = Layer(w, h, up, delegate(DrawingContext dc) { Place(dc, e, up, w, h, 0); });
            until = e; arrived = false;
            Sheet d = Layer(w, h, down, delegate(DrawingContext dc) { Sketch(dc, top, down, w, h, 0); });
            float[] a = new float[s.Px.Length], b = new float[s.Px.Length];
            for (int i = 0; i < a.Length; i++) { a[i] = s.Px[i] / 255f; b[i] = d.Px[i] / 255f; }
            float[] r = Blend(mode, a, b), n = Over(a, b);
            Sheet to = new Sheet { W = w, H = h, Px = new byte[r.Length] };
            for (int i = 0; i < r.Length; i += 4)
                if (a[i + 3] > 0.004 && Math.Max(Math.Abs(r[i] - n[i]), Math.Max(Math.Abs(r[i + 1] - n[i + 1]), Math.Abs(r[i + 2] - n[i + 2]))) > 0.012)
                    for (int c = 0; c < 4; c++) to.Px[i + c] = (byte)Math.Max(0, Math.Min(255, r[i + c] * 255 + 0.5f));
            XmlElement picture = Framed(to, box);
            if (picture == null) return null;
            XmlElement g = doc.CreateElement("g", Svg);
            if (e.HasAttribute("transform")) g.SetAttribute("transform", e.GetAttribute("transform"));
            g.AppendChild(picture);
            return g;
        }

        // ---------- 文字的轮廓 ----------

        // 画出文字。用在蒙版和背景里，这些地方的文字本来就不能改
        void Spell(DrawingContext dc, XmlElement text)
        {
            List<object[]> runs = new List<object[]>(); // 文字、元素、x、y（没有写时是 NaN）
            Dictionary<XmlElement, bool> begun = new Dictionary<XmlElement, bool>();
            foreach (XmlNode n in text.SelectNodes(".//text()"))
            {
                XmlElement at = n.ParentNode as XmlElement;
                if (at == null || at.LocalName != "text" && at.LocalName != "tspan" && at.LocalName != "a") continue;
                string v = Regex.Replace(n.Value, @"\s+", " ");
                if (runs.Count == 0 || ((string)runs[runs.Count - 1][0]).EndsWith(" ")) v = v.TrimStart();
                if (v.Length == 0) continue;
                double x = double.NaN, y = double.NaN, dx = 0, dy = 0;
                for (XmlElement p = at; ; p = (XmlElement)p.ParentNode)
                {
                    if (!begun.ContainsKey(p))
                    {
                        begun[p] = true;
                        double[] l = Outline.Numbers(p.GetAttribute("x")), t = Outline.Numbers(p.GetAttribute("y"));
                        if (l.Length > 0 && double.IsNaN(x)) x = l[0];
                        if (t.Length > 0 && double.IsNaN(y)) y = t[0];
                        if (l.Length > 1 || p.HasAttribute("rotate")) throw new Beyond();
                        string a = p.GetAttribute("dx"), b = p.GetAttribute("dy");
                        if (a.Length > 0) dx += a.EndsWith("em") ? Number(a, 0) * Size(p) : Unit(a.Split(' ', ',')[0]);
                        if (b.Length > 0) dy += b.EndsWith("em") ? Number(b, 0) * Size(p) : Unit(b.Split(' ', ',')[0]);
                    }
                    if (p == text) break;
                }
                runs.Add(new object[] { v, at, x, y, dx, dy });
            }
            double px = 0, py = 0;
            for (int i = 0; i < runs.Count; )
            {
                int end = i + 1;
                while (end < runs.Count && double.IsNaN((double)runs[end][2])) end++;
                List<FormattedText> parts = new List<FormattedText>();
                double wide = 0;
                for (int j = i; j < end; j++)
                {
                    XmlElement at = (XmlElement)runs[j][1];
                    string weight = Style(at, "font-weight") ?? "", slant = Style(at, "font-style") ?? "", v = (string)runs[j][0];
                    if (j == end - 1) v = v.TrimEnd();
                    FormattedText f = new FormattedText(v, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface(Family(Installed(Style(at, "font-family") ?? "Times New Roman")), slant == "italic" || slant == "oblique" ? FontStyles.Italic : FontStyles.Normal,
                        weight == "bold" || weight == "bolder" || Number(weight, 400) >= 600 ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal), Math.Max(0.01, Size(at)), Brushes.Black);
                    parts.Add(f); wide += f.WidthIncludingTrailingWhitespace + (double)runs[j][4];
                }
                if (!double.IsNaN((double)runs[i][2])) px = (double)runs[i][2];
                string anchor = Style((XmlElement)runs[i][1], "text-anchor");
                if (anchor == "middle") px -= wide / 2; else if (anchor == "end") px -= wide;
                for (int j = i; j < end; j++)
                {
                    XmlElement at = (XmlElement)runs[j][1];
                    FormattedText f = parts[j - i];
                    if (!double.IsNaN((double)runs[j][3])) py = (double)runs[j][3];
                    px += (double)runs[j][4]; py += (double)runs[j][5];
                    string line = Style(at, "dominant-baseline");
                    double lift = line == "middle" || line == "central" ? 0.3 * Size(at) : line == "hanging" || line == "text-before-edge" ? 0.75 * Size(at) : 0;
                    Brush edge = Ink(at, "stroke");
                    double thick = edge == null ? 0 : Unit(Style(at, "stroke-width") ?? "1");
                    if (Style(at, "visibility") != "hidden") dc.DrawGeometry(Ink(at, "fill"), thick > 0 ? Nib(at, edge, thick) : null, f.BuildGeometry(new Point(px, py + lift - f.Baseline)));
                    px += f.WidthIncludingTrailingWhitespace;
                }
                i = end;
            }
        }
    }
}
