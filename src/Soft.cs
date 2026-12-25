// PowerPoint 转换时不理会半透明的蒙版，也做不出大部分滤镜：论文里的图标会变成黑块，阴影会变硬或者消失。
// 转换前先换成普通的写法：整块一样淡的蒙版换成透明度，内容照样能改；阴影画成一张图片垫在图形下面；其余的合成一张带透明的图片。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        sealed class Beyond : Exception { } // 这里画不了的内容

        // 一层画面。像素是乘过透明度的 B、G、R、A
        sealed class Sheet { public int W, H; public byte[] Px; }

        double grainX, grainY;  // 用到的图片里最细的，每单位多少像素
        bool lettered, vector;  // 内容里有文字；有图形
        HashSet<string> cited;
        readonly Dictionary<string, BitmapSource> photos = new Dictionary<string, BitmapSource>();

        // shown：只处理 PowerPoint 连图片都显示不出来的（滤镜里引用了别的图形）
        // PowerPoint 画不出来的滤镜。不是 3×3 的 feConvolveMatrix 会让整张图都显示不了
        const string Undrawn = "//*[local-name()='feImage' or local-name()='feConvolveMatrix' and @order and normalize-space(@order)!='3' and normalize-space(@order)!='3 3' and normalize-space(@order)!='3,3']";

        void Soften(bool shown)
        {
            if (shown && doc.SelectSingleNode(Undrawn) == null) return;
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement e in doc.SelectNodes("//*[@mask or @filter or contains(@style,'mask') or contains(@style,'filter')]")) if (e.NamespaceURI == Svg) all.Add(e);
            if (all.Count == 0 && (shown || doc.SelectSingleNode(Mingled) == null)) return;
            cited = new HashSet<string>();
            foreach (XmlAttribute a in doc.SelectNodes("//@*[local-name()='href']")) if (a.Value.StartsWith("#")) cited.Add(a.Value.Substring(1));
            XmlElement root = doc.DocumentElement;
            page = new string[] { root.GetAttribute("viewBox"), root.GetAttribute("width"), root.GetAttribute("height"), root.GetAttribute("preserveAspectRatio") }; // Size 要用
            double[] v = Outline.Numbers(root.GetAttribute("viewBox"));
            double w, h;
            Size(out w, out h);
            double fine = 2400 / Math.Max(1e-6, v.Length == 4 ? Math.Max(v[2], v[3]) : Math.Max(w, h));
            Stopwatch clock = Stopwatch.StartNew();
            bool any = Remix(all, fine);
            for (int i = 0; i < all.Count && i < 5000; i++)
            {
                XmlElement e = all[i];
                if (clock.ElapsedMilliseconds > 20000) break;
                if (!Alive(e)) continue;
                XmlElement mask = Pointed(e, "mask"), filter = Pointed(e, "filter");
                if (mask == null && filter == null || shown && (filter == null || filter.SelectSingleNode(Undrawn.Substring(2)) == null)) continue;
                double scale = fine * Zoom(e);
                if (scale <= 0 || double.IsNaN(scale) || double.IsInfinity(scale)) continue;
                try
                {
                    if (filter != null && mask == null && Stack(e, filter, all, scale)) { any = true; continue; }
                    if (filter == null && Stenciled(mask)) continue; // 边缘清楚的，按裁剪处理
                    if (Soft(e, mask, filter, scale)) any = true;
                }
                catch (Exception x) { if (x is OutOfMemoryException) break; } // 画不了的保持原样
            }
            if (!shown && Melt(fine)) any = true;
            photos.Clear();
            if (!any) return;
            if (shown) foreach (XmlElement e in doc.SelectNodes(Undrawn)) // 已经画成图片，定义留着仍然显示不了
            {
                XmlElement f = e.ParentNode as XmlElement;
                if (f == null || f.LocalName != "filter" || f.ParentNode == null || doc.SelectSingleNode("//*[contains(@filter,'" + f.GetAttribute("id").Replace("'", "") + "') or contains(@style,'" + f.GetAttribute("id").Replace("'", "") + "')]") != null) continue;
                f.ParentNode.RemoveChild(f);
            }
            changed = true;
            original = (XmlDocument)doc.CloneNode(true);
            untouched = null;
        }

        // 还在图里，而且不是在蒙版、图案之类的定义里面
        bool Alive(XmlElement e)
        {
            XmlNode n = e;
            for (; n is XmlElement; n = n.ParentNode)
                switch (n.LocalName) { case "mask": case "clipPath": case "pattern": case "marker": case "filter": return false; }
            return n == doc;
        }

        XmlElement Pointed(XmlElement e, string name)
        {
            Match m = Regex.Match(Own(e, name) ?? "", @"^url\(\s*['""]?#([^'"")]+?)['""]?\s*\)");
            XmlElement r;
            return m.Success && ids.TryGetValue(m.Groups[1].Value, out r) && r.LocalName == name ? r : null;
        }

        bool Stenciled(XmlElement mask)
        {
            try { return Area(mask, Affine.Identity, true) != null; } catch (Exception) { return false; }
        }

        // 蒙版里只有不透明的白色和黑色时，算出露出来的部分。返回 false 表示有别的颜色、图片或者半透明的内容
        bool Stencil(XmlElement e, Affine space, bool any, ref Geometry all, int depth)
        {
            if (Definition(e.LocalName) || Own(e, "display") == "none") return true;
            if (depth > 8 || Number(Own(e, "opacity"), 1) < 1 || Pointed(e, "mask") != null) return false;
            XmlElement filter = Pointed(e, "filter"), clip = Clipper(e);
            if (filter != null || clip != null)
            {
                int white = filter == null ? 0 : Whitened(filter);
                if (filter != null && white == 0 || clip != null && !any && white == 0) return false; // 裁剪以后还要分清黑白，太复杂
                XmlElement bare = (XmlElement)e.CloneNode(true);
                foreach (string name in new string[] { "clip-path", "filter" }) SetStyle(bare, name, "none");
                Geometry own = null;
                e.ParentNode.InsertAfter(bare, e);
                try { if (!Stencil(bare, space, any || white > 0, ref own, depth + 1)) return false; } finally { bare.ParentNode.RemoveChild(bare); }
                if (own == null) own = Geometry.Empty;
                if (clip != null) own = Geometry.Combine(own, Region.Move(Hole(clip, e, 0), space * Affine.Parse(e.GetAttribute("transform"))), GeometryCombineMode.Intersect, null, Fine(), ToleranceType.Absolute);
                if (white == 2) own = Geometry.Combine(new RectangleGeometry(new Rect(-1e6, -1e6, 2e6, 2e6)), own, GeometryCombineMode.Exclude, null, Fine(), ToleranceType.Absolute);
                all = all == null ? own : Geometry.Combine(all, own, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
                return true;
            }
            space = space * Affine.Parse(e.GetAttribute("transform"));
            if (e.LocalName == "use")
            {
                XmlElement target = Untouched(Link(e));
                return target != null && Stencil(target, space * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)), any, ref all, depth + 1);
            }
            if (e.LocalName == "g")
            {
                foreach (XmlNode n in e.ChildNodes) if (n is XmlElement && !Stencil((XmlElement)n, space, any, ref all, depth + 1)) return false;
                return true;
            }
            if (!Drawn(e)) return false;
            string d = Edge(e);
            if (d.Length == 0 || Style(e, "visibility") == "hidden") return true;
            Geometry shape = Geometry.Parse((Style(e, "fill-rule") == "evenodd" ? "F0" : "F1") + d);
            foreach (string which in new string[] { "fill", "stroke" })
            {
                string v = Style(e, which) ?? (which == "fill" ? "black" : "none");
                if (v == "none") continue;
                if (v.StartsWith("url")) return false;
                double alpha = Number(Style(e, which + "-opacity"), 1);
                System.Drawing.Color c = Parse(v, e, ref alpha);
                double bright = any ? 1 : (0.2126 * c.R + 0.7152 * c.G + 0.0722 * c.B) / 255;
                if (alpha < 0.02) continue;
                Geometry g = shape;
                if (which == "stroke")
                {
                    if ((Style(e, "stroke-dasharray") ?? "none") != "none") return false;
                    double weight = Unit(Style(e, "stroke-width") ?? "1");
                    if (weight <= 0) continue;
                    g = shape.GetWidenedPathGeometry(Nib(e, Brushes.Black, weight), Fine() / Math.Sqrt(Math.Max(1e-12, Math.Abs(space.Det))), ToleranceType.Absolute);
                }
                g = PathGeometry.CreateFromGeometry(Region.Move(g, space));
                if (bright > 0.98 && alpha > 0.98) all = all == null ? g : Geometry.Combine(all, g, GeometryCombineMode.Union, null, Fine(), ToleranceType.Absolute);
                else if (bright < 0.02 && alpha > 0.5) { if (all != null) all = Geometry.Combine(all, g, GeometryCombineMode.Exclude, null, Fine(), ToleranceType.Absolute); }
                else return false;
            }
            return true;
        }

        // 元素的坐标在整张图里放大了多少
        static double Zoom(XmlElement e)
        {
            Affine space = Affine.Identity;
            for (; e != null; e = e.ParentNode as XmlElement) space = Affine.Parse(e.GetAttribute("transform")) * space;
            return Math.Sqrt(Math.Abs(space.Det));
        }

        // 从 PDF 转来的图把混合模式写成：蒙版外面照抄下层，蒙版里面是上层和下层混合，再把两部分加起来。下层里又可能有这样的一块，一层套一层。
        // 换成下层加上混合出来的那一块，下层只留一份，照样能改
        bool Remix(List<XmlElement> all, double fine)
        {
            Dictionary<string, int> used = new Dictionary<string, int>();
            foreach (XmlAttribute x in doc.SelectNodes("//@*[local-name()='href']")) { int n; used.TryGetValue(x.Value, out n); used[x.Value] = n + 1; }
            HashSet<XmlElement> gone = new HashSet<XmlElement>();
            foreach (XmlElement e in all.ToArray()) // 里面的总是写在前面
            {
                string a, b, s, d;
                XmlElement sum = Pointed(e, "filter");
                if (sum == null || Pointed(e, "mask") != null || Pair(sum, out a, out b) == null || sum.SelectSingleNode("*[last()][@operator='arithmetic' and @k1='0' and @k2='1' and @k3='1' and @k4='0']") == null) continue;
                XmlElement above = ids[a], below = ids[b], inner = Pointed(above, "filter"), show = Pointed(above, "mask"), hide = Pointed(below, "mask"), same = Lone(below);
                if (inner == null || show == null || hide == null || same == null || above.HasAttribute("transform") || below.HasAttribute("transform")) continue;
                XmlElement blend = Pair(inner, out s, out d), one = Lone(show), other = Lone(hide);
                if (blend == null || blend.HasAttribute("operator") && blend.GetAttribute("operator") != "over" || Link(same) != d || one == null || other == null || Link(one) != Link(other) || Pointed(one, "filter") != null) continue;
                XmlElement turn = Pointed(other, "filter");
                if (turn == null || Whitened(turn) != 2 || used["#" + a] != 1 || used["#" + b] != 1 || used["#" + s] != 1 || used["#" + d] != 2) continue;
                XmlElement g = Wrapper(e), part = doc.CreateElement("g", Svg), over = null;
                string mode = blend.GetAttribute("mode");
                try { if (mode != "" && mode != "normal") over = Blended(e, blend, new List<string> { s }, new List<string> { d }, fine * Zoom(e)); }
                catch (Exception x) { if (x is OutOfMemoryException) break; }
                part.SetAttribute("mask", Own(above, "mask"));
                part.AppendChild(over ?? ids[s]);
                g.AppendChild(ids[d]); g.AppendChild(part);
                Swap(e, g);
                foreach (XmlElement x in new XmlElement[] { above, below, sum, inner, ids[s] }) if (x.ParentNode != null && x.ParentNode != part) { x.ParentNode.RemoveChild(x); gone.Add(x); }
                ids[d].RemoveAttribute("id"); ids[s].RemoveAttribute("id");
                all.Add(part);
            }
            return gone.Count > 0;
        }

        // 滤镜是不是只有三步：引用两个图形，再合在一起。返回最后一步
        XmlElement Pair(XmlElement filter, out string above, out string below)
        {
            above = below = null;
            XmlNodeList n = filter.SelectNodes("*");
            if (n.Count != 3 || n[0].LocalName != "feImage" || n[1].LocalName != "feImage" || n[2].LocalName != "feBlend" && n[2].LocalName != "feComposite") return null;
            for (int i = 0; i < 2; i++)
            {
                string id = Link((XmlElement)n[i]), name = ((XmlElement)n[i]).GetAttribute("result");
                if (id == null || name == "" || !ids.ContainsKey(id)) return null;
                if (((XmlElement)n[2]).GetAttribute("in") == name) above = id;
                if (((XmlElement)n[2]).GetAttribute("in2") == name) below = id;
            }
            return above == null || below == null || above == below ? null : (XmlElement)n[2];
        }

        // 里面只引用了一个图形
        static XmlElement Lone(XmlElement e)
        {
            XmlNodeList n = e.SelectNodes("*");
            return n.Count == 1 && n[0].LocalName == "use" && !((XmlElement)n[0]).HasAttribute("transform") ? (XmlElement)n[0] : null;
        }

        // 滤镜只是把几层内容叠在一起（从 PDF 转来的图用它表示混合模式）：直接换成这几层
        bool Stack(XmlElement e, XmlElement filter, List<XmlElement> more, double fine)
        {
            Dictionary<string, List<string>> named = new Dictionary<string, List<string>>();
            List<string> last = new List<string> { "" }; // 空的表示元素自己
            bool image = false;
            XmlElement blend = null; // 除了叠放还要混合颜色的一步
            List<string> above = null, below = null;
            foreach (XmlNode n in filter.ChildNodes)
            {
                XmlElement p = n as XmlElement;
                if (p == null) continue;
                List<string> now = new List<string>();
                switch (p.LocalName)
                {
                    case "feImage":
                        string id = Link(p);
                        if (id == null || !ids.ContainsKey(id)) return false;
                        now.Add(id); image = true;
                        break;
                    case "feBlend": case "feComposite":
                        string way = p.GetAttribute("operator");
                        if (p.LocalName == "feComposite" && way != "" && way != "over" && !(way == "arithmetic" && Get(p, "k1", 0) == 0 && Get(p, "k2", 0) == 1 && Get(p, "k3", 0) == 1 && Get(p, "k4", 0) == 0)) return false;
                        foreach (string side in new string[] { "in2", "in" })
                        {
                            string from = p.GetAttribute(side);
                            List<string> x;
                            if (from == "") now.AddRange(last);
                            else if (from == "SourceGraphic") now.Add("");
                            else if (named.TryGetValue(from, out x)) now.AddRange(x);
                            else return false;
                            if (side == "in2") below = new List<string>(now); else above = now.GetRange(below.Count, now.Count - below.Count);
                        }
                        string mode = p.LocalName == "feBlend" ? p.GetAttribute("mode") : "";
                        if (mode == "" || mode == "normal") break;
                        if (blend != null || p != Final(filter)) return false;
                        blend = p;
                        break;
                    default: return false;
                }
                last = now;
                if (p.HasAttribute("result")) named[p.GetAttribute("result")] = now;
            }
            if (!image) return false;
            XmlElement g = Wrapper(e), over = null;
            if (blend != null)
            {
                over = Blended(e, blend, above, below, fine);
                if (over != null) last = below; // 混合出来的部分画成图片，下面的内容照样能改
            }
            foreach (string id in last)
            {
                XmlElement x = id == "" ? (XmlElement)e.CloneNode(true) : (XmlElement)doc.ImportNode(ids[id], true);
                if (id == "") Strip(x); else foreach (XmlElement y in x.SelectNodes("descendant-or-self::*[@id]")) y.RemoveAttribute("id");
                g.AppendChild(x);
            }
            if (over != null) g.AppendChild(over);
            Swap(e, g);
            foreach (XmlElement x in g.SelectNodes(".//*[@mask or @filter or contains(@style,'mask') or contains(@style,'filter')]")) more.Add(x); // 每一层里面可能还有
            return true;
        }

        // 上面几层和下面几层混合以后，上面的内容所在的部分。上面有文字时返回 null，直接叠放
        XmlElement Blended(XmlElement e, XmlElement blend, List<string> above, List<string> below, double fine)
        {
            grainX = grainY = 0; lettered = vector = false;
            DrawingGroup all = new DrawingGroup();
            using (DrawingContext dc = all.Open()) foreach (string id in above) if (id == "") Sketch(dc, e, Matrix.Identity, 0, 0, 0); else Place(dc, ids[id], Matrix.Identity, 0, 0, 0);
            Rect box = all.Bounds;
            if (lettered || box.IsEmpty) return null;
            Rect page = Everything(e);
            if (!page.IsEmpty) box.Intersect(page);
            if (box.IsEmpty || box.Width <= 0 || box.Height <= 0) return null;
            double k = Math.Min(Math.Min(fine, Math.Sqrt(3000000 / (box.Width * box.Height))), Math.Min(4000 / box.Width, 4000 / box.Height));
            int w = Math.Max(1, (int)Math.Round(box.Width * k)), h = Math.Max(1, (int)Math.Round(box.Height * k));
            Matrix at = new Matrix(w / box.Width, 0, 0, h / box.Height, -box.X * w / box.Width, -box.Y * h / box.Height);
            float[][] two = new float[2][];
            for (int n = 0; n < 2; n++)
            {
                List<string> layers = n == 0 ? above : below;
                Sheet s = Layer(w, h, at, delegate(DrawingContext dc) { foreach (string id in layers) if (id == "") Sketch(dc, e, at, w, h, 0); else Place(dc, ids[id], at, w, h, 0); });
                two[n] = new float[s.Px.Length];
                for (int i = 0; i < s.Px.Length; i++) two[n][i] = s.Px[i] / 255f;
            }
            bool linear = (Style(blend, "color-interpolation-filters") ?? "linearRGB") != "sRGB";
            float[] r = Curve(Blend(blend.GetAttribute("mode"), Curve(two[0], linear, true), Curve(two[1], linear, true)), linear, false);
            Sheet to = new Sheet { W = w, H = h, Px = new byte[r.Length] };
            for (int i = 0; i < r.Length; i += 4) if (two[0][i + 3] > 0.004) for (int c = 0; c < 4; c++) to.Px[i + c] = (byte)Math.Max(0, Math.Min(255, r[i + c] * 255 + 0.5f));
            return Framed(to, box) ?? doc.CreateElement("g", Svg);
        }

        // 滤镜把内容变成白色：1 按原来的透明度，2 透明的和不透明的对调。从 PDF 转来的图用它把形状变成蒙版
        static int Whitened(XmlElement filter)
        {
            XmlElement one = filter.SelectSingleNode("*") as XmlElement;
            if (one == null || one.LocalName != "feColorMatrix" || filter.SelectNodes("*").Count != 1) return 0;
            double[] m = Outline.Numbers(one.GetAttribute("values"));
            if (m.Length != 20) return 0;
            for (int i = 0; i < 15; i++) if (m[i] != (i % 5 == 4 ? 1 : 0)) return 0;
            if (m[15] != 0 || m[16] != 0 || m[17] != 0) return 0;
            return m[18] == 1 && m[19] == 0 ? 1 : m[18] == -1 && m[19] == 1 ? 2 : 0;
        }

        XmlElement Clipper(XmlElement e)
        {
            Match m = Regex.Match(Own(e, "clip-path") ?? "", @"^url\(\s*['""]?#([^'"")]+)");
            XmlElement r;
            return m.Success && ids.TryGetValue(m.Groups[1].Value, out r) && r.LocalName == "clipPath" ? r : null;
        }

        bool Soft(XmlElement e, XmlElement mask, XmlElement filter, double fine)
        {
            grainX = grainY = 0; lettered = vector = false;
            Rect shape = Reach(e, 0);
            if (shape.IsEmpty) return false;
            Rect box = shape;
            bool top = false;
            if (filter != null)
            {
                top = mask == null && Topped(filter);
                if (!top && lettered) return false; // 画成图片，文字就不能改了
                box = Range(filter, "filterUnits", shape);
                Rect all = Everything(e);
                if (!all.IsEmpty) box.Intersect(all);
                if (box.IsEmpty || box.Width <= 0 || box.Height <= 0) return false;
            }
            bool words = lettered, own = vector;
            Matrix units = Matrix.Identity; // 蒙版内容的坐标
            if (mask != null)
            {
                lettered = false;
                Rect whole = Range(mask, "maskUnits", shape);
                if (mask.GetAttribute("maskContentUnits") == "objectBoundingBox") units = new Matrix(shape.Width, 0, 0, shape.Height, shape.X, shape.Y);
                Rect inner = Rect.Transform(Reach(mask, 0), units);
                lettered = words;
                if (inner.IsEmpty) return false;
                box.Intersect(whole); box.Intersect(inner);
                if (box.IsEmpty || box.Width <= 0 || box.Height <= 0) { Swap(e, null); return true; } // 全部遮住了
            }
            double dx = grainX > 0 && !own && filter == null ? grainX : Math.Max(grainX, fine), dy = grainY > 0 && !own && filter == null ? grainY : Math.Max(grainY, fine);
            if (filter != null)
            {
                double[] blur = Outline.Numbers(Soonest(filter));
                if (top && blur.Length > 0 && blur[0] > 0) dx = dy = Math.Min(fine, Math.Max(fine / 8, 5 / (blur[0] * (filter.GetAttribute("primitiveUnits") == "objectBoundingBox" ? Math.Min(shape.Width, shape.Height) : 1)))); // 模糊的阴影不用太细
            }
            double most = filter != null ? 1500000 : 5000000, k = Math.Min(Math.Min(1, Math.Sqrt(most / (box.Width * dx * box.Height * dy))), Math.Min(4000 / (box.Width * dx), 4000 / (box.Height * dy)));
            int w = Math.Max(1, (int)Math.Round(box.Width * dx * k)), h = Math.Max(1, (int)Math.Round(box.Height * dy * k));
            Matrix at = new Matrix(w / box.Width, 0, 0, h / box.Height, -box.X * w / box.Width, -box.Y * h / box.Height);
            Sheet s = Layer(e, at, w, h, 0);
            if (filter != null) Cook(filter, s, at, shape, top);
            if (mask != null)
            {
                units.Append(at);
                byte[] show = Shown(mask, units, w, h, 0);
                int low = 255, high = 0, rim = Math.Min(w, h) > 12 ? 2 : 0;
                for (int y = rim; y < h - rim; y++)
                    for (int x = rim; x < w - rim; x++)
                    {
                        if (s.Px[(y * w + x) * 4 + 3] < 8) continue;
                        int m = show[y * w + x];
                        if (m < low) low = m;
                        if (m > high) high = m;
                    }
                if (high < 2) { Swap(e, null); return true; }
                if (high - low <= 4 && filter == null && (box.Contains(shape) || Near(box, shape))) // 到处一样
                {
                    double fade = (low + high) / 510.0;
                    SetStyle(e, "mask", "none"); e.RemoveAttribute("mask");
                    if (fade < 0.985) SetStyle(e, "opacity", Text(fade * Number(Own(e, "opacity"), 1)));
                    return true;
                }
                if (words) return false;
                for (int i = 0; i < show.Length; i++) for (int c = 0; c < 4; c++) s.Px[i * 4 + c] = (byte)((s.Px[i * 4 + c] * show[i] + 127) / 255);
            }
            XmlElement picture = Framed(s, box), g = Wrapper(e);
            if (picture != null) g.AppendChild(picture);
            if (top) { XmlElement x = (XmlElement)e.CloneNode(true); Strip(x); g.AppendChild(x); }
            Swap(e, g);
            return true;
        }

        static bool Near(Rect a, Rect b)
        {
            double slack = 0.01 * Math.Max(b.Width, b.Height);
            return Math.Abs(a.Left - b.Left) < slack && Math.Abs(a.Top - b.Top) < slack && Math.Abs(a.Right - b.Right) < slack && Math.Abs(a.Bottom - b.Bottom) < slack;
        }

        // 换掉一个元素。它里面被别处引用的内容放进 defs 留着
        void Swap(XmlElement e, XmlElement to)
        {
            XmlElement defs = null;
            foreach (XmlElement x in e.SelectNodes("descendant-or-self::*[@id]"))
            {
                string id = x.GetAttribute("id");
                XmlElement now;
                if (!ids.TryGetValue(id, out now) || now != x) continue;
                if (cited.Contains(id) || Definition(x.LocalName))
                {
                    if (defs == null) defs = doc.CreateElement("defs", Svg);
                    XmlElement copy = (XmlElement)x.CloneNode(true);
                    defs.AppendChild(copy); ids[id] = copy;
                }
            }
            if (defs != null) doc.DocumentElement.InsertBefore(defs, doc.DocumentElement.FirstChild);
            if (to == null) e.ParentNode.RemoveChild(e); else e.ParentNode.ReplaceChild(to, e);
        }

        // 位置、裁剪和透明度放在外面一层
        XmlElement Wrapper(XmlElement e)
        {
            XmlElement g = doc.CreateElement("g", Svg);
            foreach (string name in new string[] { "transform", "clip-path", "opacity" }) { string v = name == "transform" ? e.GetAttribute(name) : Own(e, name); if (!string.IsNullOrEmpty(v)) g.SetAttribute(name, v); }
            return g;
        }

        void Strip(XmlElement x)
        {
            x.RemoveAttribute("transform");
            foreach (string name in new string[] { "clip-path", "opacity", "filter", "mask" }) if (Own(x, name) != null) { SetStyle(x, name, name == "opacity" ? "1" : "none"); }
        }

        XmlElement Framed(Sheet s, Rect box)
        {
            int l = s.W, t = s.H, r = -1, b = -1;
            for (int y = 0; y < s.H; y++)
                for (int x = 0; x < s.W; x++)
                    if (s.Px[(y * s.W + x) * 4 + 3] > 1) { l = Math.Min(l, x); r = Math.Max(r, x); t = Math.Min(t, y); b = Math.Max(b, y); }
            if (r < 0) return null;
            XmlElement e = doc.CreateElement("image", Svg);
            double px = box.Width / s.W, py = box.Height / s.H;
            e.SetAttribute("x", Text(box.X + l * px)); e.SetAttribute("y", Text(box.Y + t * py));
            e.SetAttribute("width", Text((r - l + 1) * px)); e.SetAttribute("height", Text((b - t + 1) * py));
            e.SetAttribute("preserveAspectRatio", "none");
            XmlAttribute href = doc.CreateAttribute("xlink", "href", "http://www.w3.org/1999/xlink");
            href.Value = "data:image/png;base64," + Convert.ToBase64String(Encoded(s, l, t, r, b));
            e.SetAttributeNode(href);
            return e;
        }

        // 其中一块存成 PNG
        static byte[] Encoded(Sheet s, int l, int t, int r, int b)
        {
            byte[] flat = new byte[(r - l + 1) * (b - t + 1) * 4];
            for (int y = t, i = 0; y <= b; y++)
                for (int x = l; x <= r; x++, i += 4)
                {
                    int j = (y * s.W + x) * 4, a = s.Px[j + 3];
                    if (a < 2) continue;
                    if (a < 24) // 快要透明的地方，颜色取整后差得很远（变成纯蓝、纯青），PowerPoint 缩放图片时会冒出彩色的点。用周围的平均
                    {
                        int all = 0, x0 = Math.Max(0, x - 3), x1 = Math.Min(s.W - 1, x + 3), y0 = Math.Max(0, y - 3), y1 = Math.Min(s.H - 1, y + 3);
                        int[] sum = new int[3];
                        for (int v = y0; v <= y1; v++) for (int u = x0; u <= x1; u++) { int k = (v * s.W + u) * 4; all += s.Px[k + 3]; sum[0] += s.Px[k]; sum[1] += s.Px[k + 1]; sum[2] += s.Px[k + 2]; }
                        for (int c = 0; c < 3; c++) flat[i + c] = (byte)Math.Min(255, (sum[c] * 255 + all / 2) / all);
                    }
                    else for (int c = 0; c < 3; c++) flat[i + c] = (byte)Math.Min(255, (s.Px[j + c] * 255 + a / 2) / a);
                    flat[i + 3] = (byte)a;
                }
            PngBitmapEncoder png = new PngBitmapEncoder();
            png.Frames.Add(BitmapFrame.Create(BitmapSource.Create(r - l + 1, b - t + 1, 96, 96, PixelFormats.Bgra32, null, flat, (r - l + 1) * 4)));
            MemoryStream m = new MemoryStream();
            png.Save(m);
            return m.ToArray();
        }

        // ---------- 画 ----------

        static Matrix Flat(Affine a) { return new Matrix(a.A, a.B, a.C, a.D, a.E, a.F); }

        Rect Reach(XmlElement e, int depth)
        {
            DrawingGroup g = new DrawingGroup();
            using (DrawingContext dc = g.Open()) Sketch(dc, e, Matrix.Identity, 0, 0, depth);
            return g.Bounds;
        }

        Sheet Layer(XmlElement e, Matrix now, int w, int h, int depth) { return Layer(w, h, now, delegate(DrawingContext dc) { Sketch(dc, e, now, w, h, depth); }); }

        static Sheet Layer(int w, int h, Matrix now, Action<DrawingContext> draw)
        {
            DrawingVisual v = new DrawingVisual();
            RenderOptions.SetBitmapScalingMode(v, BitmapScalingMode.HighQuality);
            using (DrawingContext dc = v.RenderOpen()) { dc.PushTransform(new MatrixTransform(now)); draw(dc); dc.Pop(); }
            RenderTargetBitmap b = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
            b.Render(v);
            Sheet s = new Sheet { W = w, H = h, Px = new byte[w * h * 4] };
            b.CopyPixels(s.Px, w * 4, 0);
            return s;
        }

        // 蒙版每个像素让多少内容露出来
        byte[] Shown(XmlElement mask, Matrix now, int w, int h, int depth)
        {
            Sheet s = Layer(mask, now, w, h, depth + 1);
            bool alpha = Own(mask, "mask-type") == "alpha";
            byte[] r = new byte[w * h];
            for (int i = 0; i < r.Length; i++) r[i] = alpha ? s.Px[i * 4 + 3] : (byte)(0.0722 * s.Px[i * 4] + 0.7152 * s.Px[i * 4 + 1] + 0.2126 * s.Px[i * 4 + 2] + 0.5);
            return r;
        }

        // 画元素里面的内容，它自己的变换、裁剪和透明度已经在外面处理。w 为 0 时只求范围
        void Sketch(DrawingContext dc, XmlElement e, Matrix now, int w, int h, int depth)
        {
            if (depth > 40) throw new Beyond();
            switch (e.LocalName)
            {
                case "g": case "a": case "svg": case "switch": case "mask":
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) Place(dc, (XmlElement)n, now, w, h, depth + 1);
                    return;
                case "use":
                    XmlElement target = Untouched(Link(e));
                    if (target == null) return;
                    if (target.LocalName == "symbol" || target.LocalName == "svg") throw new Beyond();
                    XmlElement g = doc.CreateElement("g", Svg);
                    foreach (XmlAttribute a in e.Attributes) if (a.Name == "style" || Shown(a.Name)) g.SetAttribute(a.Name, a.Value);
                    foreach (string name in new string[] { "clip-path", "mask", "filter", "opacity" }) if (Own(g, name) != null) SetStyle(g, name, name == "opacity" ? "1" : "none");
                    g.SetAttribute("transform", Affine.Move(Get(e, "x", 0), Get(e, "y", 0)).ToString());
                    g.AppendChild(doc.ImportNode(target, true));
                    e.ParentNode.InsertAfter(g, e); // 放在原处才能继承样式
                    try { Place(dc, g, now, w, h, depth + 1); } finally { g.ParentNode.RemoveChild(g); }
                    return;
                case "image": Photo(dc, e, now, w == 0); return;
                case "text":
                    lettered = true;
                    try { Spell(dc, e); return; } catch (Beyond) { if (w > 0) throw; } // 下面只用来估计范围
                    double size = Size(e);
                    XmlElement at = e;
                    foreach (XmlElement x in e.SelectNodes(".//*[@x]")) if (!e.HasAttribute("x")) { at = x; break; }
                    string anchor = Style(e, "text-anchor");
                    double wide = 0.55 * size * e.InnerText.Trim().Length;
                    dc.DrawRectangle(Brushes.Black, null, new Rect(Get(at, "x", 0) - (anchor == "middle" ? wide / 2 : anchor == "end" ? wide : 0), Get(at, "y", 0) - 0.75 * size, wide, size));
                    return;
                default:
                    if (!Drawn(e) || Style(e, "visibility") == "hidden") return;
                    string d = Edge(e);
                    if (d.Length == 0) return;
                    XmlElement pattern = Target(Style(e, "fill"));
                    if (pattern != null && pattern.LocalName != "pattern") pattern = null;
                    Brush fill = pattern != null ? w == 0 ? Brushes.Black : null : Ink(e, "fill"), line = Ink(e, "stroke");
                    double weight = line == null ? 0 : Unit(Style(e, "stroke-width") ?? "1");
                    vector = true;
                    Geometry edge = Geometry.Parse((Style(e, "fill-rule") == "evenodd" ? "F0" : "F1") + d);
                    if (pattern != null && w > 0)
                    {
                        Outline o = Shape(e);
                        dc.PushClip(edge); dc.PushOpacity(Number(Style(e, "fill-opacity"), 1));
                        Tiles(dc, pattern, new Rect(o.Left, o.Top, o.Width, o.Height), now, w, h, depth + 1);
                        dc.Pop(); dc.Pop();
                    }
                    dc.DrawGeometry(fill, weight > 0 ? Nib(e, line, weight) : null, edge);
                    return;
            }
        }

        void Place(DrawingContext dc, XmlElement e, Matrix now, int w, int h, int depth)
        {
            if (e == until) arrived = true;
            if (arrived || e.NamespaceURI != Svg || Definition(e.LocalName) || Own(e, "display") == "none") return;
            if (e.LocalName == "svg") throw new Beyond();
            Matrix own = Flat(Affine.Parse(e.GetAttribute("transform")));
            now = own * now;
            int pushed = 1;
            dc.PushTransform(new MatrixTransform(own));
            XmlElement clip = Clipper(e), mask = Pointed(e, "mask"), filter = Pointed(e, "filter");
            if (clip != null) { dc.PushClip(Hole(clip, e, depth)); pushed++; }
            double fade = Math.Max(0, Math.Min(1, Number(Own(e, "opacity"), 1)));
            if (fade < 1) { dc.PushOpacity(fade); pushed++; }
            if (w > 0 && (mask != null || filter != null) && now.HasInverse)
            {
                Sheet s = Layer(e, now, w, h, depth + 1);
                Rect shape = mask != null && mask.GetAttribute("maskContentUnits") == "objectBoundingBox" || filter != null ? Reach(e, depth + 1) : Rect.Empty;
                if (filter != null) Cook(filter, s, now, shape, false);
                if (mask != null)
                {
                    Matrix units = mask.GetAttribute("maskContentUnits") == "objectBoundingBox" && !shape.IsEmpty ? new Matrix(shape.Width, 0, 0, shape.Height, shape.X, shape.Y) : Matrix.Identity;
                    byte[] show = Shown(mask, units * now, w, h, depth);
                    for (int i = 0; i < show.Length; i++) for (int c = 0; c < 4; c++) s.Px[i * 4 + c] = (byte)((s.Px[i * 4 + c] * show[i] + 127) / 255);
                }
                Matrix back = now;
                back.Invert();
                dc.PushTransform(new MatrixTransform(back));
                dc.DrawImage(BitmapSource.Create(w, h, 96, 96, PixelFormats.Pbgra32, null, s.Px, w * 4), new Rect(0, 0, w, h));
                dc.Pop();
            }
            else Sketch(dc, e, now, w, h, depth);
            while (pushed-- > 0) dc.Pop();
        }

        // 把图案一格一格铺满 shape
        void Tiles(DrawingContext dc, XmlElement pattern, Rect shape, Matrix now, int w, int h, int depth)
        {
            XmlElement body = pattern;
            for (int i = 0; i < 10 && body != null && body.SelectSingleNode("*") == null; i++) { string id = Link(body); if (id == null || !ids.TryGetValue(id, out body)) body = null; }
            if (body == null || body.LocalName != "pattern") return;
            bool box = Attribute(pattern, "patternUnits") != "userSpaceOnUse";
            double x = Number(Attribute(pattern, "x"), 0, 1), y = Number(Attribute(pattern, "y"), 0, 1), tw = Number(Attribute(pattern, "width"), 0, 1), th = Number(Attribute(pattern, "height"), 0, 1);
            if ((Attribute(pattern, "width") + Attribute(pattern, "height")).Contains("%") && !box) throw new Beyond();
            if (box) { x = shape.X + x * shape.Width; y = shape.Y + y * shape.Height; tw *= shape.Width; th *= shape.Height; }
            if (tw <= 0 || th <= 0) return;
            Matrix turn = Flat(Affine.Parse(Attribute(pattern, "patternTransform"))), inside = new Matrix(1, 0, 0, 1, x, y); // 内容从格子的左上角算起
            if (!turn.HasInverse) return;
            double[] v = Outline.Numbers(Attribute(pattern, "viewBox"));
            if (v.Length == 4 && v[2] > 0 && v[3] > 0) inside = Flat(Affine.Move(x, y) * Fit(v, tw, th, Attribute(pattern, "preserveAspectRatio")));
            else if (Attribute(pattern, "patternContentUnits") == "objectBoundingBox") inside = new Matrix(shape.Width, 0, 0, shape.Height, x, y);
            Rect area = Rect.Transform(shape, Inverse(turn));
            int left = (int)Math.Floor((area.Left - x) / tw), right = (int)Math.Ceiling((area.Right - x) / tw), top = (int)Math.Floor((area.Top - y) / th), bottom = (int)Math.Ceiling((area.Bottom - y) / th);
            if ((double)(right - left) * (bottom - top) > 40000) throw new Beyond();
            dc.PushTransform(new MatrixTransform(turn));
            DrawingGroup tile = new DrawingGroup();
            using (DrawingContext one = tile.Open())
            {
                one.PushClip(new RectangleGeometry(new Rect(x, y, tw, th)));
                one.PushTransform(new MatrixTransform(inside));
                foreach (XmlNode n in body.ChildNodes)
                {
                    XmlElement c = n as XmlElement;
                    if (c == null) continue;
                    if (Pointed(c, "mask") != null || Pointed(c, "filter") != null) throw new Beyond();
                    Place(one, c, inside * turn * now, w, h, depth + 1);
                }
            }
            tile.Freeze();
            for (int j = top; j < bottom; j++)
                for (int i = left; i < right; i++)
                {
                    dc.PushTransform(new TranslateTransform(i * tw, j * th));
                    dc.DrawDrawing(tile);
                    dc.Pop();
                }
            dc.Pop();
        }

        /// <summary>把一个形状外框里的渐变或图案画成图片。画不了时返回 null。</summary>
        /// <param name="area">形状在整张图里的范围。</param>
        byte[] Swatch(XmlElement source, Fill f, Rect shape, Affine space, Rect area)
        {
            try
            {
                double[] v = Outline.Numbers(doc.DocumentElement.GetAttribute("viewBox"));
                double whole = v.Length == 4 ? Math.Max(v[2], v[3]) : Math.Max(area.Width, area.Height), side = Math.Max(area.Width, area.Height);
                double k = f == null ? Math.Min(2000 / side, Math.Max(600 / side, 7200 / whole)) : Math.Min(500, Math.Max(100, 1500 * side / whole)) / side;
                int w = Math.Max(1, (int)Math.Round(area.Width * k)), h = Math.Max(1, (int)Math.Round(area.Height * k));
                Matrix now = Flat(space) * new Matrix(w / area.Width, 0, 0, h / area.Height, -area.X * w / area.Width, -area.Y * h / area.Height);
                Sheet s = Layer(w, h, now, delegate(DrawingContext dc)
                {
                    if (f == null) Tiles(dc, source, shape, now, w, h, 0);
                    else dc.DrawRectangle(Shade(f, Affine.Identity), null, Rect.Inflate(shape, shape.Width / 100, shape.Height / 100));
                });
                return Encoded(s, 0, 0, w - 1, h - 1);
            }
            catch (Exception) { return null; }
        }

        Geometry Hole(XmlElement clip, XmlElement e, int depth)
        {
            Affine at = Affine.Parse(clip.GetAttribute("transform"));
            if (clip.GetAttribute("clipPathUnits") == "objectBoundingBox")
            {
                Rect b = Reach(e, depth + 1);
                if (b.IsEmpty) return Geometry.Empty;
                at = new Affine(b.Width, 0, 0, b.Height, b.X, b.Y) * at;
            }
            GeometryGroup all = new GeometryGroup { FillRule = FillRule.Nonzero };
            foreach (XmlNode n in clip.ChildNodes)
            {
                XmlElement x = n as XmlElement;
                if (x == null || Definition(x.LocalName) || Own(x, "display") == "none") continue;
                Geometry g = Solid(x, at, 0);
                if (g == null) throw new Beyond();
                all.Children.Add(g);
            }
            return all.Children.Count == 1 ? all.Children[0] : all;
        }

        Pen Nib(XmlElement e, Brush ink, double weight)
        {
            Pen p = new Pen(ink, weight);
            string cap = Style(e, "stroke-linecap"), join = Style(e, "stroke-linejoin"), dash = Style(e, "stroke-dasharray");
            p.StartLineCap = p.EndLineCap = p.DashCap = cap == "round" ? PenLineCap.Round : cap == "square" ? PenLineCap.Square : PenLineCap.Flat;
            p.LineJoin = join == "round" ? PenLineJoin.Round : join == "bevel" ? PenLineJoin.Bevel : PenLineJoin.Miter;
            p.MiterLimit = Math.Max(1, Number(Style(e, "stroke-miterlimit"), 4));
            double[] d = dash == null || dash == "none" ? new double[0] : Outline.Numbers(dash);
            double sum = 0;
            foreach (double v in d) sum += v;
            if (sum <= 0) return p;
            DoubleCollection c = new DoubleCollection();
            for (int i = 0; i < (d.Length % 2 == 0 ? 1 : 2); i++) foreach (double v in d) c.Add(v / weight);
            p.DashStyle = new DashStyle(c, Unit(Style(e, "stroke-dashoffset") ?? "0") / weight);
            return p;
        }

        Brush Ink(XmlElement e, string which)
        {
            string v = Style(e, which) ?? (which == "fill" ? "black" : "none");
            if (v == "none") return null;
            double alpha = Math.Max(0, Math.Min(1, Number(Style(e, which + "-opacity"), 1)));
            XmlElement t = Target(v);
            if (t == null)
            {
                if (v.StartsWith("url(")) { v = v.Substring(v.IndexOf(')') + 1).Trim(); if (v == "" || v == "none") return null; }
                System.Drawing.Color c = Parse(v, e, ref alpha);
                return new SolidColorBrush(Color.FromArgb((byte)Math.Round(255 * alpha), c.R, c.G, c.B));
            }
            if (t.LocalName == "pattern") throw new Beyond();
            Fill f = Gradient(t, Shape(e), Affine.Identity);
            if (f == null)
            {
                List<Stop> one = Stops(t);
                if (one.Count == 0) return null;
                Stop s = one[one.Count - 1];
                return new SolidColorBrush(Color.FromArgb((byte)Math.Round(255 * alpha * s.Alpha), s.Color.R, s.Color.G, s.Color.B));
            }
            Brush b = Shade(f, Affine.Identity);
            b.Opacity = alpha;
            return b;
        }

        static GradientBrush Shade(Fill f, Affine space)
        {
            GradientBrush b = f.Radial ? (GradientBrush)new RadialGradientBrush { Center = new Point(f.X2, f.Y2), GradientOrigin = new Point(f.X1, f.Y1), RadiusX = f.R, RadiusY = f.R }
                : new LinearGradientBrush { StartPoint = new Point(f.X1, f.Y1), EndPoint = new Point(f.X2, f.Y2) };
            b.MappingMode = BrushMappingMode.Absolute;
            b.Transform = new MatrixTransform(Flat(space * f.Space));
            b.SpreadMethod = !f.Spread ? GradientSpreadMethod.Pad : f.Mirror ? GradientSpreadMethod.Reflect : GradientSpreadMethod.Repeat;
            foreach (Stop s in f.Stops) b.GradientStops.Add(new GradientStop(Color.FromArgb((byte)Math.Round(255 * s.Alpha), s.Color.R, s.Color.G, s.Color.B), s.At));
            return b;
        }

        void Photo(DrawingContext dc, XmlElement e, Matrix now, bool brief)
        {
            string code;
            if (Data(e, out code) == null) throw new Beyond();
            BitmapSource b;
            if (!photos.TryGetValue(code, out b))
            {
                b = BitmapDecoder.Create(new MemoryStream(Convert.FromBase64String(code)), BitmapCreateOptions.IgnoreColorProfile | BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad).Frames[0];
                photos.Add(code, b = new FormatConvertedBitmap(b, PixelFormats.Pbgra32, null, 0));
            }
            double x = Get(e, "x", 0), y = Get(e, "y", 0), w = Unit(e.GetAttribute("width")), h = Unit(e.GetAttribute("height"));
            if (w <= 0) w = h > 0 ? h * b.PixelWidth / b.PixelHeight : b.PixelWidth;
            if (h <= 0) h = w * b.PixelHeight / b.PixelWidth;
            Affine at = Fit(new double[] { 0, 0, b.PixelWidth, b.PixelHeight }, w, h, e.GetAttribute("preserveAspectRatio").Trim());
            Rect r = Rect.Transform(new Rect(0, 0, b.PixelWidth, b.PixelHeight), Flat(Affine.Move(x, y) * at));
            if (brief)
            {
                grainX = Math.Max(grainX, b.PixelWidth / (r.Width * Math.Sqrt(now.M11 * now.M11 + now.M12 * now.M12)));
                grainY = Math.Max(grainY, b.PixelHeight / (r.Height * Math.Sqrt(now.M21 * now.M21 + now.M22 * now.M22)));
            }
            bool over = r.Width > w * 1.001 || r.Height > h * 1.001;
            if (over) dc.PushClip(new RectangleGeometry(new Rect(x, y, w, h)));
            dc.DrawImage(b, r);
            if (over) dc.Pop();
        }

        // ---------- 滤镜 ----------

        // 蒙版或滤镜起作用的范围
        Rect Range(XmlElement e, string units, Rect shape)
        {
            double x, y, w, h;
            if (e.GetAttribute(units) == "userSpaceOnUse")
            {
                double[] v = Outline.Numbers(doc.DocumentElement.GetAttribute("viewBox"));
                if (v.Length != 4) { v = new double[] { 0, 0, 0, 0 }; Size(out v[2], out v[3]); }
                double all = v[2] > 0 ? v[2] : 1e9, tall = v[3] > 0 ? v[3] : 1e9;
                x = Ranged(e, "x", -0.1, all); y = Ranged(e, "y", -0.1, tall); w = Ranged(e, "width", 1.2, all); h = Ranged(e, "height", 1.2, tall);
            }
            else
            {
                x = shape.X + Number(e.GetAttribute("x"), -0.1, 1) * shape.Width; y = shape.Y + Number(e.GetAttribute("y"), -0.1, 1) * shape.Height;
                w = Number(e.GetAttribute("width"), 1.2, 1) * shape.Width; h = Number(e.GetAttribute("height"), 1.2, 1) * shape.Height;
            }
            return w > 0 && h > 0 ? new Rect(x, y, w, h) : Rect.Empty;
        }

        // 没有写或者写的是百分比时，按画布的大小算
        static double Ranged(XmlElement e, string name, double usual, double size)
        {
            string v = e.GetAttribute(name).Trim();
            return v == "" ? usual * size : v.EndsWith("%") ? Number(v, usual, 1) * size : Get(e, name, 0);
        }

        // 整个画布，在元素自己的坐标里
        Rect Everything(XmlElement e)
        {
            double[] v = Outline.Numbers(doc.DocumentElement.GetAttribute("viewBox"));
            if (v.Length != 4) { double w, h; Size(out w, out h); v = new double[] { 0, 0, w, h }; }
            Affine space = Affine.Identity;
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement) space = Affine.Parse(x.GetAttribute("transform")) * space;
            return Math.Abs(space.Det) < 1e-12 || v[2] <= 0 || v[3] <= 0 ? Rect.Empty : Rect.Transform(new Rect(v[0], v[1], v[2], v[3]), Flat(space.Inverse()));
        }

        static XmlElement Final(XmlElement filter)
        {
            XmlElement last = null;
            foreach (XmlNode n in filter.ChildNodes) if (n is XmlElement && n.LocalName.StartsWith("fe")) last = (XmlElement)n;
            return last;
        }

        // 最后一步是把图形原样盖在最上面：图形可以保留，只需要画下面的阴影
        static bool Topped(XmlElement filter)
        {
            XmlElement last = Final(filter);
            if (last == null) return false;
            if (last.LocalName == "feMerge")
            {
                XmlElement node = null;
                foreach (XmlNode n in last.ChildNodes) if (n is XmlElement) node = (XmlElement)n;
                return node != null && node.GetAttribute("in") == "SourceGraphic";
            }
            string way = last.LocalName == "feBlend" ? last.GetAttribute("mode") : last.LocalName == "feComposite" ? last.GetAttribute("operator") : "none";
            return (way == "" || way == "normal" || way == "over") && last.GetAttribute("in") == "SourceGraphic";
        }

        static string Soonest(XmlElement filter)
        {
            string least = "";
            double min = double.MaxValue;
            foreach (XmlElement b in filter.SelectNodes("*[local-name()='feGaussianBlur']"))
            {
                double[] v = Outline.Numbers(b.GetAttribute("stdDeviation"));
                if (v.Length > 0 && v[0] < min) { min = v[0]; least = b.GetAttribute("stdDeviation"); }
            }
            return least;
        }

        // 按步骤算出滤镜的结果。under：最后盖在上面的图形不画，见 Topped
        void Cook(XmlElement filter, Sheet s, Matrix at, Rect shape, bool under)
        {
            int w = s.W, h = s.H, size = w * h * 4;
            bool box = filter.GetAttribute("primitiveUnits") == "objectBoundingBox";
            double kx = Math.Sqrt(at.M11 * at.M11 + at.M12 * at.M12) * (box ? shape.Width : 1), ky = Math.Sqrt(at.M21 * at.M21 + at.M22 * at.M22) * (box ? shape.Height : 1);
            Dictionary<string, float[]> named = new Dictionary<string, float[]>();
            float[] source = new float[size], last = source;
            for (int i = 0; i < size; i++) source[i] = s.Px[i] / 255f;
            named["SourceGraphic"] = source;
            Dictionary<float[], XmlElement> made = new Dictionary<float[], XmlElement>(); // 每一层是哪一步画的
            XmlElement final = Final(filter);
            foreach (XmlNode n in filter.ChildNodes)
            {
                XmlElement p = n as XmlElement;
                if (p == null || !p.LocalName.StartsWith("fe")) continue;
                bool linear = (Style(p, "color-interpolation-filters") ?? "linearRGB") != "sRGB";
                float[] a = null, b = null, r = new float[size];
                if (p.LocalName != "feFlood" && p.LocalName != "feImage" && p.LocalName != "feMerge") a = Input(p.GetAttribute("in"), named, last, source);
                if (p.HasAttribute("in2")) b = Input(p.GetAttribute("in2"), named, last, source);
                if (under && p == final && p.LocalName != "feMerge") { last = b ?? r; break; }
                switch (p.LocalName)
                {
                    case "feGaussianBlur":
                        double[] v = Outline.Numbers(p.GetAttribute("stdDeviation"));
                        r = Curve(a, linear, true);
                        if (v.Length > 0) Blur(r, w, h, v[0] * kx, (v.Length > 1 ? v[1] : v[0]) * ky);
                        r = Curve(r, linear, false);
                        break;
                    case "feOffset":
                        int dx = (int)Math.Round(Get(p, "dx", 0) * kx), dy = (int)Math.Round(Get(p, "dy", 0) * ky);
                        for (int y = Math.Max(0, dy); y < Math.Min(h, h + dy); y++)
                        {
                            int from = Math.Max(0, dx), count = Math.Min(w, w + dx) - from;
                            if (count > 0) Array.Copy(a, ((y - dy) * w + from - dx) * 4, r, (y * w + from) * 4, count * 4);
                        }
                        break;
                    case "feFlood":
                        double alpha = Number(Own(p, "flood-opacity"), 1);
                        System.Drawing.Color c = Parse(Own(p, "flood-color"), p, ref alpha);
                        for (int i = 0; i < size; i += 4) { r[i] = (float)(c.B / 255.0 * alpha); r[i + 1] = (float)(c.G / 255.0 * alpha); r[i + 2] = (float)(c.R / 255.0 * alpha); r[i + 3] = (float)alpha; }
                        break;
                    case "feMerge":
                        List<float[]> parts = new List<float[]>();
                        foreach (XmlNode m in p.ChildNodes) if (m is XmlElement) parts.Add(Input(((XmlElement)m).GetAttribute("in"), named, last, source));
                        if (under && p == final && parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                        foreach (float[] one in parts) r = Over(one, r);
                        break;
                    case "feComposite": r = Composite(p, Curve(a, linear, true), Curve(b ?? last, linear, true)); r = Curve(r, linear, false); break;
                    case "feBlend": r = Curve(Blend(p.GetAttribute("mode"), Curve(a, linear, true), Curve(b ?? last, linear, true)), linear, false); break;
                    case "feColorMatrix": r = Curve(Mix(p, Curve(a, linear, true)), linear, false); break;
                    case "feComponentTransfer": r = Curve(Transfer(p, Curve(a, linear, true)), linear, false); break;
                    case "feMorphology":
                        double[] far = Outline.Numbers(p.GetAttribute("radius"));
                        r = far.Length == 0 ? a : Grow(a, w, h, (int)Math.Round(far[0] * kx), (int)Math.Round((far.Length > 1 ? far[1] : far[0]) * ky), p.GetAttribute("operator") == "dilate");
                        break;
                    case "feImage": r = Cited(p, w, h, at, shape, box); break;
                    case "feTile": r = Tile(a, named.ContainsKey(p.GetAttribute("in")) && made.ContainsKey(named[p.GetAttribute("in")]) ? made[named[p.GetAttribute("in")]] : made.ContainsKey(last) ? made[last] : null, w, h, at, shape, box); break;
                    case "feTurbulence": r = Curve(Turbulence(p, w, h, at), linear, false); break;
                    case "feDisplacementMap": r = Shift(p, a, Curve(b ?? last, linear, true), w, h, kx, ky); break;
                    case "feConvolveMatrix": r = Curve(Convolve(p, Curve(a, linear, true), w, h, kx, ky), linear, false); break;
                    case "feDiffuseLighting": case "feSpecularLighting": r = Curve(Lit(p, a, w, h, at, shape, box, linear), linear, false); break;
                    default: throw new Beyond();
                }
                XmlElement before;
                made[r] = p.HasAttribute("width") || a == null || !made.TryGetValue(a, out before) ? p : before; // 没有写范围时，和上一步的一样
                if (p.HasAttribute("x") || p.HasAttribute("y") || p.HasAttribute("width") || p.HasAttribute("height")) Bound(p, r, w, h, at, shape, box);
                if (p.HasAttribute("result")) named[p.GetAttribute("result")] = r;
                last = r;
            }
            for (int i = 0; i < size; i++) s.Px[i] = (byte)Math.Max(0, Math.Min(255, last[i] * 255 + 0.5f));
        }

        static float[] Input(string name, Dictionary<string, float[]> named, float[] last, float[] source)
        {
            float[] r;
            if (name == "") return last;
            if (named.TryGetValue(name, out r)) return r;
            if (name == "BackgroundImage" || name == "BackgroundImageFix") return new float[source.Length];
            if (name != "SourceAlpha") return last;
            r = new float[source.Length];
            for (int i = 3; i < r.Length; i += 4) r[i] = source[i];
            return named[name] = r;
        }

        // 只保留这一步规定的范围
        static void Bound(XmlElement p, float[] r, int w, int h, Matrix at, Rect shape, bool box)
        {
            Rect all = Rect.Transform(new Rect(0, 0, w, h), Inverse(at));
            double l = box ? shape.X + Get(p, "x", 0) * shape.Width : Get(p, "x", all.Left), t = box ? shape.Y + Get(p, "y", 0) * shape.Height : Get(p, "y", all.Top);
            if (p.GetAttribute("x").Contains("%") || p.GetAttribute("width").Contains("%") || p.GetAttribute("height").Contains("%")) return;
            double wide = p.HasAttribute("width") ? Get(p, "width", 0) * (box ? shape.Width : 1) : all.Right - l, high = p.HasAttribute("height") ? Get(p, "height", 0) * (box ? shape.Height : 1) : all.Bottom - t;
            if (wide <= 0 || high <= 0) return;
            Rect keep = Rect.Transform(new Rect(l, t, wide, high), at);
            for (int y = 0, i = 0; y < h; y++)
                for (int x = 0; x < w; x++, i += 4)
                    if (x + 0.5 < keep.Left || x + 0.5 > keep.Right || y + 0.5 < keep.Top || y + 0.5 > keep.Bottom) r[i] = r[i + 1] = r[i + 2] = r[i + 3] = 0;
        }

        static Matrix Inverse(Matrix m) { m.Invert(); return m; }

        static float[] curves, uncurves;

        // 滤镜默认在线性的颜色里计算
        static float[] Curve(float[] a, bool linear, bool to)
        {
            float[] r = new float[a.Length];
            if (!linear) { Array.Copy(a, r, a.Length); return r; }
            if (curves == null)
            {
                float[] x = new float[4097], y = new float[4097];
                for (int i = 0; i < x.Length; i++)
                {
                    double v = i / 4096.0;
                    x[i] = (float)(v <= 0.04045 ? v / 12.92 : Math.Pow((v + 0.055) / 1.055, 2.4));
                    y[i] = (float)(v <= 0.0031308 ? v * 12.92 : 1.055 * Math.Pow(v, 1 / 2.4) - 0.055);
                }
                uncurves = y; curves = x;
            }
            float[] use = to ? curves : uncurves;
            for (int i = 0; i < a.Length; i += 4)
            {
                float k = r[i + 3] = a[i + 3];
                if (k <= 0) continue;
                for (int c = 0; c < 3; c++) if (a[i + c] > 0) r[i + c] = use[(int)(Math.Min(1, a[i + c] / k) * 4096)] * k;
            }
            return r;
        }

        static float[] Over(float[] a, float[] b)
        {
            float[] r = new float[a.Length];
            for (int i = 0; i < r.Length; i += 4) { float k = 1 - a[i + 3]; for (int c = 0; c < 4; c++) r[i + c] = a[i + c] + b[i + c] * k; }
            return r;
        }

        static float[] Composite(XmlElement p, float[] a, float[] b)
        {
            string way = p.GetAttribute("operator");
            if (way == "" || way == "over") return Over(a, b);
            double k1 = Get(p, "k1", 0), k2 = Get(p, "k2", 0), k3 = Get(p, "k3", 0), k4 = Get(p, "k4", 0);
            float[] r = new float[a.Length];
            for (int i = 0; i < r.Length; i += 4)
            {
                float x = a[i + 3], y = b[i + 3], ka = 0, kb = 0;
                switch (way) { case "in": ka = y; break; case "out": ka = 1 - y; break; case "atop": ka = y; kb = 1 - x; break; case "xor": ka = 1 - y; kb = 1 - x; break; case "arithmetic": break; default: throw new Beyond(); }
                for (int c = 3; c >= 0; c--)
                {
                    double v = way == "arithmetic" ? k1 * a[i + c] * b[i + c] + k2 * a[i + c] + k3 * b[i + c] + k4 : a[i + c] * ka + b[i + c] * kb;
                    r[i + c] = (float)Math.Max(0, Math.Min(c == 3 ? 1 : r[i + 3], v));
                }
            }
            return r;
        }

        static float[] Blend(string mode, float[] a, float[] b)
        {
            if (mode == "" || mode == "normal") return Over(a, b);
            float[] r = new float[a.Length];
            if (mode == "plus-lighter") { for (int i = 0; i < r.Length; i++) r[i] = Math.Min(1, a[i] + b[i]); return r; }
            bool tint = mode == "hue" || mode == "saturation" || mode == "color" || mode == "luminosity";
            for (int i = 0; i < r.Length; i += 4)
            {
                float x = a[i + 3], y = b[i + 3];
                r[i + 3] = x + y - x * y;
                double[] both = tint && x > 0 && y > 0 ? Tinted(mode, new double[] { a[i] / x, a[i + 1] / x, a[i + 2] / x }, new double[] { b[i] / y, b[i + 1] / y, b[i + 2] / y }) : null;
                for (int c = 0; c < 3; c++)
                {
                    float s = a[i + c], d = b[i + c];
                    r[i + c] = s * (1 - y) + d * (1 - x) + (x <= 0 || y <= 0 ? 0 : x * y * (both != null ? (float)both[c] : Mixed(mode, Math.Min(1, s / x), Math.Min(1, d / y))));
                }
            }
            return r;
        }

        static float[] Mix(XmlElement p, float[] a)
        {
            string type = p.GetAttribute("type");
            double[] m = Outline.Numbers(p.GetAttribute("values"));
            double v = m.Length > 0 ? m[0] : type == "saturate" ? 1 : 0;
            if (type == "saturate") m = new double[] { 0.213 + 0.787 * v, 0.715 - 0.715 * v, 0.072 - 0.072 * v, 0, 0, 0.213 - 0.213 * v, 0.715 + 0.285 * v, 0.072 - 0.072 * v, 0, 0, 0.213 - 0.213 * v, 0.715 - 0.715 * v, 0.072 + 0.928 * v, 0, 0, 0, 0, 0, 1, 0 };
            else if (type == "luminanceToAlpha") m = new double[] { 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0.2125, 0.7154, 0.0721, 0, 0 };
            else if (type == "hueRotate")
            {
                double c = Math.Cos(v * Math.PI / 180), s = Math.Sin(v * Math.PI / 180);
                m = new double[] { 0.213 + c * 0.787 - s * 0.213, 0.715 - c * 0.715 - s * 0.715, 0.072 - c * 0.072 + s * 0.928, 0, 0, 0.213 - c * 0.213 + s * 0.143, 0.715 + c * 0.285 + s * 0.14, 0.072 - c * 0.072 - s * 0.283, 0, 0, 0.213 - c * 0.213 - s * 0.787, 0.715 - c * 0.715 + s * 0.715, 0.072 + c * 0.928 + s * 0.072, 0, 0, 0, 0, 0, 1, 0 };
            }
            else if (m.Length != 20) return a;
            float[] r = new float[a.Length];
            for (int i = 0; i < r.Length; i += 4)
            {
                double k = a[i + 3], u = k > 0 ? 1 / k : 0, R = a[i + 2] * u, G = a[i + 1] * u, B = a[i] * u;
                double alpha = Math.Max(0, Math.Min(1, m[15] * R + m[16] * G + m[17] * B + m[18] * k + m[19]));
                r[i + 3] = (float)alpha;
                for (int c = 0; c < 3; c++) r[i + 2 - c] = (float)(alpha * Math.Max(0, Math.Min(1, m[c * 5] * R + m[c * 5 + 1] * G + m[c * 5 + 2] * B + m[c * 5 + 3] * k + m[c * 5 + 4])));
            }
            return r;
        }

        static float[] Transfer(XmlElement p, float[] a)
        {
            Func<double, double>[] f = new Func<double, double>[4];
            foreach (XmlNode n in p.ChildNodes)
            {
                XmlElement x = n as XmlElement;
                int at = x == null ? -1 : Array.IndexOf(new string[] { "feFuncB", "feFuncG", "feFuncR", "feFuncA" }, x.LocalName);
                if (at < 0) continue;
                double[] t = Outline.Numbers(x.GetAttribute("tableValues"));
                double slope = Get(x, "slope", 1), start = Get(x, "intercept", 0), high = Get(x, "amplitude", 1), power = Get(x, "exponent", 1), off = Get(x, "offset", 0);
                switch (x.GetAttribute("type"))
                {
                    case "linear": f[at] = delegate(double v) { return slope * v + start; }; break;
                    case "gamma": f[at] = delegate(double v) { return high * Math.Pow(v, power) + off; }; break;
                    case "table": if (t.Length > 1) f[at] = delegate(double v) { int i = Math.Min(t.Length - 2, (int)(v * (t.Length - 1))); return t[i] + (v * (t.Length - 1) - i) * (t[i + 1] - t[i]); }; break;
                    case "discrete": if (t.Length > 0) f[at] = delegate(double v) { return t[Math.Min(t.Length - 1, (int)(v * t.Length))]; }; break;
                }
            }
            float[] r = new float[a.Length];
            for (int i = 0; i < r.Length; i += 4)
            {
                double k = a[i + 3], alpha = f[3] == null ? k : Math.Max(0, Math.Min(1, f[3](k)));
                r[i + 3] = (float)alpha;
                for (int c = 0; c < 3; c++) { double v = k > 0 ? a[i + c] / k : 0; r[i + c] = (float)(alpha * (f[c] == null ? v : Math.Max(0, Math.Min(1, f[c](v))))); }
            }
            return r;
        }

        static float[] Grow(float[] a, int w, int h, int rx, int ry, bool more)
        {
            if (rx < 0 || ry < 0 || rx == 0 && ry == 0) return new float[a.Length];
            float[] b = new float[a.Length], r = new float[a.Length];
            rx = Math.Min(rx, 60); ry = Math.Min(ry, 60);
            for (int pass = 0; pass < 2; pass++)
            {
                float[] from = pass == 0 ? a : b, to = pass == 0 ? b : r;
                int far = pass == 0 ? rx : ry, step = pass == 0 ? 4 : w * 4;
                for (int y = 0; y < h; y++)
                    for (int x = 0; x < w; x++)
                        for (int c = 0; c < 4; c++)
                        {
                            int i = (y * w + x) * 4 + c, at = pass == 0 ? x : y, end = pass == 0 ? w : h;
                            float v = from[i];
                            for (int d = -far; d <= far; d++)
                            {
                                float u = at + d < 0 || at + d >= end ? 0 : from[i + d * step];
                                if (more ? u > v : u < v) v = u;
                            }
                            to[i] = v;
                        }
            }
            return r;
        }

        // 高斯模糊：半径大时连做三次平均，结果几乎一样
        static void Blur(float[] a, int w, int h, double sx, double sy)
        {
            float[] line = new float[Math.Max(w, h)], sum = new float[Math.Max(w, h)];
            for (int pass = 0; pass < 2; pass++)
            {
                double s = pass == 0 ? sx : sy;
                if (s < 0.05) continue;
                int count = pass == 0 ? w : h, lines = pass == 0 ? h : w, step = pass == 0 ? 4 : w * 4;
                double[] kernel = null;
                if (s < 2)
                {
                    int far = (int)Math.Ceiling(3 * s);
                    kernel = new double[2 * far + 1];
                    double all = 0;
                    for (int i = -far; i <= far; i++) all += kernel[i + far] = Math.Exp(-i * i / (2 * s * s));
                    for (int i = 0; i < kernel.Length; i++) kernel[i] /= all;
                }
                int d = Math.Max(1, (int)Math.Floor(s * 3 * Math.Sqrt(2 * Math.PI) / 4 + 0.5));
                for (int n = 0; n < lines; n++)
                    for (int c = 0; c < 4; c++)
                    {
                        int start = (pass == 0 ? n * w * 4 : n * 4) + c;
                        bool any = false;
                        for (int i = 0; i < count; i++) if ((line[i] = a[start + i * step]) != 0) any = true;
                        if (!any) continue;
                        if (kernel != null)
                        {
                            int far = kernel.Length / 2;
                            for (int i = 0; i < count; i++)
                            {
                                double v = 0;
                                for (int k = Math.Max(-far, -i); k <= far && i + k < count; k++) v += line[i + k] * kernel[k + far];
                                sum[i] = (float)v;
                            }
                            for (int i = 0; i < count; i++) a[start + i * step] = sum[i];
                            continue;
                        }
                        for (int k = 0; k < 3; k++)
                        {
                            int wide = d % 2 == 1 ? d : k == 2 ? d + 1 : d, left = d % 2 == 1 ? d / 2 : k == 0 ? d / 2 : k == 1 ? d / 2 - 1 : d / 2;
                            double v = 0;
                            for (int i = 0; i < wide - left - 1 && i < count; i++) v += line[i];
                            for (int i = 0; i < count; i++)
                            {
                                int add = i + wide - left - 1, drop = i - left - 1;
                                if (add < count) v += line[add];
                                if (drop >= 0) v -= line[drop];
                                sum[i] = (float)(v / wide);
                            }
                            float[] swap = line; line = sum; sum = swap;
                        }
                        for (int i = 0; i < count; i++) a[start + i * step] = Math.Max(0, line[i]);
                    }
            }
        }
    }
}
