// PowerPoint 转换 SVG 时会丢掉或画错一些内容：径向渐变变成纯色，线性渐变被拉满整个形状，
// 图案填充、线条标记和组的透明度直接消失。这里在转换前读一遍原 SVG，把标记画成普通图形，
// 给每处渐变和图案换上独一无二的颜色作记号；转换后按记号找到对应的形状，补上准确的填充。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        const string Svg = "http://www.w3.org/2000/svg", Draw = "http://schemas.openxmlformats.org/drawingml/2006/main";

        sealed class Stop { public double At, Alpha; public Color Color; }

        sealed class Fill
        {
            public bool Radial, Spread, Mirror;      // Spread：渐变范围以外重复；Mirror：重复时来回翻转
            public Affine Space;                     // 渐变自身的坐标 → 整张图的坐标
            public double X1, Y1, X2, Y2, R;         // 线性：起点和终点；径向：焦点 (X1, Y1)、圆心 (X2, Y2) 和半径
            public List<Stop> Stops = new List<Stop>();
            public XmlDocument Picture;              // 图案填充：单独画出这个图形所在范围的 SVG
            public double Left, Top, Width, Height;  // 图案所在图形的范围（整张图的坐标）
            public Color Plain;                      // 补不上时用的纯色
        }

        readonly XmlDocument doc = new XmlDocument();
        readonly Dictionary<string, XmlElement> ids = new Dictionary<string, XmlElement>();
        readonly List<Rule> rules = new List<Rule>();
        readonly Dictionary<string, Fill> fills = new Dictionary<string, Fill>(); // 键是作记号的颜色，6 位十六进制
        XmlDocument original;
        string[] page; // 改写画布之前的 viewBox、宽、高和对齐方式
        string text;
        int next = 0x3DA701;
        bool changed;

        /// <summary>改写后的 SVG，交给 PowerPoint 转换。</summary>
        public string File { get; private set; }

        /// <summary>没有需要特别处理的内容，或者文件读不懂时返回 null，按原来的方式转换。</summary>
        /// <param name="always">即使没有需要特别处理的内容，也要一份改写过的文件（图片旋转、翻转或裁剪过时）。</param>
        /// <param name="choose">见 Gather。用户取消时抛出 OperationCanceledException。</param>
        public static Paint Prepare(byte[] svg, bool always, Func<int, int, bool?> choose)
        {
            if (svg == null || svg.Length > 20000000) return null;
            try
            {
                Paint p = new Paint();
                p.Load(svg);
                p.Walk(p.doc.DocumentElement, Affine.Identity, 1, null);
                p.Gather(choose);
                p.Frame();
                p.Loosen();
                p.Bake();
                if (!p.changed && !always) return null;
                p.File = p.Save();
                return p;
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception) { return null; } // SVG 的写法五花八门，读不懂就按原来的方式转换
        }

        /// <summary>导入时用：把网页文字、样式表等 PowerPoint 读不懂的写法换成普通写法，图的样子和结构不变。返回新文件；不需要改写或者读不懂时返回 null。</summary>
        public static string Plain(string path)
        {
            try
            {
                if (new FileInfo(path).Length > 20000000) return null;
                Paint p = new Paint();
                p.Load(System.IO.File.ReadAllBytes(path));
                return p.changed ? p.Save() : null;
            }
            catch (Exception) { return null; }
        }

        string Save()
        {
            string to = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg");
            using (XmlTextWriter w = new XmlTextWriter(to, new UTF8Encoding(false))) doc.Save(w);
            return to;
        }

        /// <summary>改写后的画布比原来的宽、高多少倍。放置副本时要乘上，画面才对得准。</summary>
        public double WideX { get; private set; }
        public double WideY { get; private set; }

        // PowerPoint 转换时把画布的宽高取整，有的版本还忽略原点，结果会放大一点或者整体偏移。
        // 这里把画布改成从 0,0 开始、宽高为整数，内容相应平移，就没有误差了。
        void Frame()
        {
            WideX = WideY = 1;
            XmlElement root = doc.DocumentElement;
            page = new string[] { root.GetAttribute("viewBox"), root.GetAttribute("width"), root.GetAttribute("height"), root.GetAttribute("preserveAspectRatio") };
            double[] v = Outline.Numbers(page[0]);
            if (v.Length != 4 || v[2] <= 0 || v[3] <= 0) return;
            double nw, nh;
            Size(out nw, out nh);
            if (Math.Abs(nw * v[3] - nh * v[2]) > 0.01 * nh * v[2]) return; // 画布和图片的比例不一致，四周会留空，保持原样
            double w = Math.Ceiling(v[2] - 0.0001), h = Math.Ceiling(v[3] - 0.0001);
            if (v[0] == 0 && v[1] == 0 && w == v[2] && h == v[3]) return;
            if (v[0] != 0 || v[1] != 0)
            {
                XmlElement g = doc.CreateElement("g", Svg);
                g.SetAttribute("transform", "translate(" + Text(-v[0]) + " " + Text(-v[1]) + ")");
                List<XmlNode> inside = new List<XmlNode>();
                foreach (XmlNode n in root.ChildNodes) if (n is XmlElement && !Definition(n.LocalName)) inside.Add(n);
                foreach (XmlNode n in inside) g.AppendChild(n);
                root.AppendChild(g);
            }
            root.SetAttribute("viewBox", "0 0 " + Text(w) + " " + Text(h));
            root.SetAttribute("width", Text(w)); root.SetAttribute("height", Text(h));
            root.RemoveAttribute("preserveAspectRatio");
            WideX = w / v[2]; WideY = h / v[3];
            changed = true;
        }

        void Load(byte[] svg)
        {
            XmlReaderSettings set = new XmlReaderSettings();
            set.DtdProcessing = DtdProcessing.Parse; set.XmlResolver = null; // Illustrator 会在文件头定义实体；不读取任何外部文件
            set.MaxCharactersFromEntities = 1000000;
            doc.XmlResolver = null; doc.PreserveWhitespace = true;
            using (XmlReader r = XmlReader.Create(new MemoryStream(svg), set)) doc.Load(r);
            if (doc.DocumentType != null) doc.RemoveChild(doc.DocumentType);
            if (doc.DocumentElement.HasAttribute("content")) { doc.DocumentElement.RemoveAttribute("content"); changed = true; } // draw.io 的源文件，太长时 PowerPoint 打不开
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='text'][starts-with(.,'Text is not SVG') or starts-with(.,'Viewer does not support full SVG')]")) { e.ParentNode.RemoveChild(e); changed = true; } // draw.io 的提示语，浏览器里看不到
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='svg' or local-name()='g' or local-name()='defs']")) Without(e, null);
            foreach (XmlElement e in doc.SelectNodes("//*[@id]")) if (!ids.ContainsKey(e.GetAttribute("id"))) ids.Add(e.GetAttribute("id"), e);
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='style']")) ReadStyle(e.InnerText);
            Simplify();
            text = doc.OuterXml.ToUpperInvariant();
            original = (XmlDocument)doc.CloneNode(true);
        }

        // 一次去掉很多子节点，连同它们之间的空白。XmlDocument 逐个删除时，节点越多越慢，几千个点就会卡住
        static void Without(XmlNode parent, HashSet<XmlNode> gone)
        {
            List<XmlNode> keep = new List<XmlNode>();
            for (XmlNode n = parent.FirstChild; n != null; n = parent.FirstChild)
            {
                parent.RemoveChild(n);
                if (!(n is XmlCharacterData) && (gone == null || !gone.Contains(n))) keep.Add(n);
            }
            foreach (XmlNode n in keep) parent.AppendChild(n);
        }

        static void SetStyle(XmlElement e, string name, string value)
        {
            StringBuilder b = new StringBuilder();
            foreach (KeyValuePair<string, string> d in Declarations(e.GetAttribute("style"))) if (d.Key != name) b.Append(d.Key + ":" + d.Value + ";");
            e.SetAttribute("style", b + name + ":" + value);
            e.RemoveAttribute(name); // 旧属性是 PowerPoint 不认识的写法时，会连样式一起忽略
        }

        static double Number(string s, double other, double whole)
        {
            if (string.IsNullOrEmpty(s)) return other;
            double[] v = Outline.Numbers(s);
            if (v.Length == 0) return other;
            return s.TrimEnd().EndsWith("%") ? v[0] / 100 * whole : v[0];
        }

        static double Number(string s, double other) { return Number(s, other, 1); }

        static string Text(double v) { return v.ToString("0.######", CultureInfo.InvariantCulture); }

        Color Parse(string s, XmlElement e, ref double alpha)
        {
            s = (s ?? "black").Trim();
            if (s == "currentColor") s = Style(e, "color") ?? "black";
            if (s == "transparent") { alpha = 0; return Color.Black; }
            if (s.StartsWith("rgb"))
            {
                string[] p = s.Substring(s.IndexOf('(') + 1).TrimEnd(')', ' ').Split(new char[] { ',', ' ', '/' }, StringSplitOptions.RemoveEmptyEntries);
                int[] c = new int[3];
                for (int i = 0; i < 3 && i < p.Length; i++) c[i] = (int)Math.Max(0, Math.Min(255, Math.Round(Number(p[i], 0, 255))));
                if (p.Length > 3) alpha *= Number(p[3], 1);
                return Color.FromArgb(c[0], c[1], c[2]);
            }
            if (s.Length == 5 && s[0] == '#') s = s.Substring(0, 4);
            if (s.Length == 9 && s[0] == '#') s = s.Substring(0, 7);
            if (s.IndexOf('(') > 0) { double own = 1; Color c; if (Function(s, e, ref own, out c)) { alpha *= own; return c; } }
            if (s.EndsWith("grey", StringComparison.OrdinalIgnoreCase)) s = s.Substring(0, s.Length - 2) + "ay";
            try { return ColorTranslator.FromHtml(s); } catch (Exception) { return Color.Black; } // 不认识的颜色名
        }

        // ---------- 转换前：改写 SVG ----------

        static bool Definition(string name)
        {
            switch (name)
            {
                case "defs": case "symbol": case "clipPath": case "mask": case "marker": case "pattern": case "filter":
                case "linearGradient": case "radialGradient": case "style": case "title": case "desc": case "metadata": return true;
            }
            return false;
        }

        void Walk(XmlElement e, Affine space, double fade, Region region)
        {
            if (e.NamespaceURI != Svg || Definition(e.LocalName) || Own(e, "display") == "none") return;
            bool root = e == doc.DocumentElement;
            Affine above = space;
            space = space * Affine.Parse(e.GetAttribute("transform"));
            double own = Math.Max(0, Math.Min(1, Number(Own(e, "opacity"), 1)));
            if (e.LocalName == "use")
            {
                int reach = Reach(e, space, Limit(e, space, region));
                if (reach < 0) { e.ParentNode.RemoveChild(e); changed = true; return; }
                if (Expand(ref e, reach == 0)) own = Math.Max(0, Math.Min(1, Number(Own(e, "opacity"), 1)));
                else if (e.HasAttribute("transform")) // PowerPoint 转换时忽略 use 自己的变换（Matplotlib 用路径写的字会叠在一起），移到外层
                {
                    XmlElement g = doc.CreateElement("g", Svg);
                    g.SetAttribute("transform", e.GetAttribute("transform")); e.RemoveAttribute("transform");
                    e.ParentNode.ReplaceChild(g, e); g.AppendChild(e); changed = true;
                }
            }
            if (e.LocalName == "svg" && !root)
            {
                double[] port = Port(e);
                XmlElement g = Flat(e, Unit(e.GetAttribute("x")), Unit(e.GetAttribute("y")), e.HasAttribute("width") ? Unit(e.GetAttribute("width")) : port[0], e.HasAttribute("height") ? Unit(e.GetAttribute("height")) : port[1]);
                if (e.HasAttribute("transform")) g.SetAttribute("transform", e.GetAttribute("transform") + " " + g.GetAttribute("transform"));
                e.ParentNode.ReplaceChild(g, e); changed = true;
                Walk(g, above, fade, region);
                return;
            }
            region = Limit(e, space, region);
            switch (e.LocalName)
            {
                case "svg": case "g": case "a": case "switch":
                    if (own < 1) { SetStyle(e, "opacity", "1"); changed = true; }
                    List<XmlElement> children = new List<XmlElement>();
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) children.Add((XmlElement)n);
                    foreach (XmlElement c in children) Walk(c, space, fade * own, region);
                    return;
                case "text":
                    if (Outside(e, space, region)) { e.ParentNode.RemoveChild(e); changed = true; return; }
                    Remember(e);
                    Solid(e, "fill");
                    if (fade * own < 1) // 文字的 opacity 会被忽略，fill-opacity 有效
                    {
                        SetStyle(e, "opacity", "1");
                        SetStyle(e, "fill-opacity", Text(fade * own * Number(Style(e, "fill-opacity"), 1)));
                        changed = true;
                    }
                    return;
                case "path": case "rect": case "circle": case "ellipse": case "line": case "polyline": case "polygon":
                    if (fade < 1) SetStyle(e, "opacity", Text(fade * own));
                    Outline shape = Shape(e);
                    if (shape.Empty) return;
                    if ((Style(e, "stroke") ?? "none") != "none" && (Unit(Style(e, "stroke-width") ?? "1") <= 0 || Number(Style(e, "stroke-opacity"), 1) <= 0)) { SetStyle(e, "stroke", "none"); changed = true; } // 宽度为 0 的线会变成细线
                    Clear(e, "fill"); Clear(e, "stroke");
                    Solid(e, "fill"); Solid(e, "stroke");
                    Code(e, "fill", shape, space);
                    Code(e, "stroke", shape, space);
                    Markers(e, shape);
                    if (Trim(e, shape, space, region)) Finish(e, space);
                    return;
                case "image":
                    if (!Window(e, space, region)) return;
                    if (fade * own < 1 && Faint(e, fade * own)) { SetStyle(e, "opacity", "1"); changed = true; }
                    else if (fade < 1) SetStyle(e, "opacity", Text(fade * own));
                    return;
                default:
                    if (fade < 1) SetStyle(e, "opacity", Text(fade * own));
                    return;
            }
        }

        // 完全透明的颜色会被 PowerPoint 画成黑色
        void Clear(XmlElement e, string name)
        {
            string v = Style(e, name);
            if (v == null || v == "none" || v.StartsWith("url") || v.StartsWith("#") && v.Length != 5 && v.Length != 9) return;
            double alpha = 1;
            Parse(v, e, ref alpha);
            if (alpha <= 0) { SetStyle(e, name, "none"); changed = true; }
        }

        // viewBox 放进 w×h 的画布，默认等比例居中
        static Affine Fit(double[] v, double w, double h, string ratio)
        {
            double kx = w / v[2], ky = h / v[3];
            if (ratio == "none") return Affine.Zoom(kx, ky) * Affine.Move(-v[0], -v[1]);
            double k = ratio.Contains("slice") ? Math.Max(kx, ky) : Math.Min(kx, ky);
            double ax = ratio.StartsWith("xMin") ? 0 : ratio.StartsWith("xMax") ? 1 : 0.5, ay = ratio.Contains("YMin") ? 0 : ratio.Contains("YMax") ? 1 : 0.5;
            return Affine.Move((w - v[2] * k) * ax, (h - v[3] * k) * ay) * Affine.Zoom(k, k) * Affine.Move(-v[0], -v[1]);
        }

        // 引用的内容里有渐变、图案或标记时，把 use 换成实际内容，每一处才能各自计算
        int expanded;
        long spread; // 展开增加的字数
        Dictionary<string, XmlElement> untouched;

        // 被引用的元素可能已经改写过（渐变换成了记号、边缘裁掉了），所以一律从没有动过的原件里取
        XmlElement Untouched(string id)
        {
            if (untouched == null)
            {
                untouched = new Dictionary<string, XmlElement>();
                foreach (XmlElement e in original.SelectNodes("//*[@id]")) if (!untouched.ContainsKey(e.GetAttribute("id"))) untouched.Add(e.GetAttribute("id"), e);
            }
            XmlElement r;
            return id != null && untouched.TryGetValue(id, out r) ? r : null;
        }

        sealed class Extent { public long Length; public bool Rich, Nested; }
        readonly Dictionary<string, Extent> extents = new Dictionary<string, Extent>();

        // 引用的内容（连同它再引用的）有多长，里面有没有需要各自计算的东西。循环引用时返回 null
        Extent Measure(string id, HashSet<string> open)
        {
            Extent x;
            if (extents.TryGetValue(id, out x)) return x;
            XmlElement t = Untouched(id);
            if (t == null) return extents[id] = new Extent();
            if (!open.Add(id)) return null;
            string all = t.OuterXml;
            x = new Extent { Length = all.Length, Rich = t.HasAttribute("class") || Regex.IsMatch(all, @"url\(|opacity|marker-|dasharray") };
            for (XmlNode p = t; p is XmlElement && !Definition(p.LocalName); p = p.ParentNode) if (p == original.DocumentElement) x.Rich = true; // 它自己也画在图上，会被改写
            foreach (XmlElement u in t.SelectNodes("descendant-or-self::*[local-name()='use']"))
            {
                string next = Link(u);
                if (next == null) continue;
                Extent y = Measure(next, open);
                if (y == null) return null;
                x.Nested = true; x.Length += y.Length; x.Rich |= y.Rich;
            }
            open.Remove(id);
            return extents[id] = x;
        }

        bool Expand(ref XmlElement e, bool force)
        {
            string id = Link(e);
            XmlElement target = Untouched(id);
            if (target == null) return false;
            Extent extent = Measure(id, new HashSet<string>());
            if (extent == null || spread + extent.Length > 8000000) return false;
            bool canvas = target.LocalName == "symbol" || target.LocalName == "svg"; // PowerPoint 会忽略它们的画布和大小
            bool needed = force || canvas || extent.Rich || extent.Nested || Target(Style(e, "fill")) != null || Target(Style(e, "stroke")) != null;
            if (!needed) return false;
            if (++expanded > 20000) return false;
            spread += extent.Length;
            XmlElement g = doc.CreateElement("g", Svg);
            foreach (XmlAttribute a in e.Attributes)
                if (a.LocalName != "href" && a.Name != "x" && a.Name != "y" && a.Name != "width" && a.Name != "height") g.SetAttribute(a.LocalName, a.NamespaceURI, a.Value);
            XmlElement at = doc.CreateElement("g", Svg);
            at.SetAttribute("transform", Affine.Move(Number(e.GetAttribute("x"), 0), Number(e.GetAttribute("y"), 0)).ToString());
            double[] port = canvas ? Port(e) : null;
            XmlElement copy = canvas ? Flat(target, 0, 0, Across(e, target, "width", port[0]), Across(e, target, "height", port[1])) : (XmlElement)doc.ImportNode(target, true);
            foreach (XmlElement x in copy.SelectNodes("descendant-or-self::*[@id]")) x.RemoveAttribute("id");
            at.AppendChild(copy); g.AppendChild(at);
            e.ParentNode.ReplaceChild(g, e);
            e = g; changed = true;
            return true;
        }

        // use 的宽高优先，其次是被引用的元素自己的，最后是整个画布
        static double Across(XmlElement use, XmlElement target, string name, double port)
        {
            string v = use.HasAttribute(name) ? use.GetAttribute(name) : target.GetAttribute(name);
            return v.Length == 0 || v == "auto" ? port : v.EndsWith("%") ? Number(v, port, port) : Unit(v);
        }

        static string Link(XmlElement e)
        {
            foreach (XmlAttribute a in e.Attributes) if (a.LocalName == "href" && a.Value.StartsWith("#")) return a.Value.Substring(1);
            return null;
        }

        // url(#id) 指向的渐变或图案
        XmlElement Target(string paint)
        {
            Match m = Regex.Match(paint ?? "", @"^url\(\s*['""]?#([^'"")]+?)['""]?\s*\)");
            XmlElement e;
            if (!m.Success || !ids.TryGetValue(m.Groups[1].Value, out e)) return null;
            return e.LocalName == "linearGradient" || e.LocalName == "radialGradient" || e.LocalName == "pattern" ? e : null;
        }

        static double Get(XmlElement e, string name, double other) { return Number(e.GetAttribute(name), other); }

        static Outline Shape(XmlElement e)
        {
            double x = Get(e, "x", 0), y = Get(e, "y", 0), w = Get(e, "width", 0), h = Get(e, "height", 0), cx = Get(e, "cx", 0), cy = Get(e, "cy", 0);
            switch (e.LocalName)
            {
                case "path": return Outline.Path(e.GetAttribute("d"));
                case "polyline": return Outline.Polygon(e.GetAttribute("points"), false);
                case "polygon": return Outline.Polygon(e.GetAttribute("points"), true);
                case "line": return Outline.Polygon(Text(Get(e, "x1", 0)) + "," + Text(Get(e, "y1", 0)) + " " + Text(Get(e, "x2", 0)) + "," + Text(Get(e, "y2", 0)), false);
                case "circle": w = h = 2 * Get(e, "r", 0); x = cx - w / 2; y = cy - h / 2; break;
                case "ellipse": w = 2 * Get(e, "rx", 0); h = 2 * Get(e, "ry", 0); x = cx - w / 2; y = cy - h / 2; break;
            }
            return w > 0 && h > 0 ? Outline.Box(x, y, w, h) : new Outline();
        }

        readonly Stroke outliner = new Stroke();

        // 横竖缩放不同的线条，笔画会有粗有细，而 PowerPoint 的线条只能一样粗。这时把笔画的轮廓算出来，当作填充的形状。
        void Uneven(XmlElement e, Affine space)
        {
            string stroke = Style(e, "stroke");
            double weight = Number(Style(e, "stroke-width"), 1);
            if (stroke == null || stroke == "none" || weight <= 0 || Style(e, "vector-effect") == "non-scaling-stroke") return;
            double p = (space.A + space.D) / 2, q = (space.B - space.C) / 2, r = (space.A - space.D) / 2, s = (space.B + space.C) / 2;
            double sum = Math.Sqrt(p * p + q * q), gap = Math.Sqrt(r * r + s * s);
            if (Math.Abs(sum - gap) < 1e-9 || sum + gap < 1.05 * Math.Abs(sum - gap)) return; // 最大和最小的放大倍数差不多
            string line = outliner.Try(Shape(e).Vertices.Count, Edge(e), weight, Style(e, "stroke-linecap"), Style(e, "stroke-linejoin"), Number(Style(e, "stroke-miterlimit"), 4),
                Outline.Numbers(Style(e, "stroke-dasharray")), Number(Style(e, "stroke-dashoffset"), 0), 0.02 / (sum + gap));
            if (line == null) return;
            XmlElement x = doc.CreateElement("path", Svg);
            x.SetAttribute("d", line);
            if (e.HasAttribute("transform")) x.SetAttribute("transform", e.GetAttribute("transform"));
            x.SetAttribute("style", "fill:" + stroke + ";fill-rule:nonzero;fill-opacity:" + (Style(e, "stroke-opacity") ?? "1") + ";stroke:none;opacity:" + (Own(e, "opacity") ?? "1"));
            e.ParentNode.InsertAfter(x, e);
            if (Style(e, "fill") == "none") e.ParentNode.RemoveChild(e); else SetStyle(e, "stroke", "none");
            changed = true;
        }

        // 图形的边线，写成路径
        internal static string Edge(XmlElement e)
        {
            if (e.LocalName != "rect" && e.LocalName != "circle" && e.LocalName != "ellipse") return Shape(e).Data;
            Outline b = Shape(e);
            double w = b.Width, h = b.Height, rx = Get(e, "rx", -1), ry = Get(e, "ry", -1);
            if (e.LocalName != "rect") { rx = w / 2; ry = h / 2; }
            if (rx < 0) rx = Math.Max(0, ry);
            if (ry < 0) ry = rx;
            rx = Math.Min(rx, w / 2); ry = Math.Min(ry, h / 2);
            if (rx <= 0 || ry <= 0) return Outline.Path("M" + Text(b.Left) + " " + Text(b.Top) + "h" + Text(w) + "v" + Text(h) + "h" + Text(-w) + "z").Data;
            string arc = "a" + Text(rx) + " " + Text(ry) + " 0 0 1 ";
            return Outline.Path("M" + Text(b.Left + rx) + " " + Text(b.Top) + "h" + Text(w - 2 * rx) + arc + Text(rx) + " " + Text(ry) + "v" + Text(h - 2 * ry) + arc + Text(-rx) + " " + Text(ry)
                + "h" + Text(2 * rx - w) + arc + Text(-rx) + " " + Text(-ry) + "v" + Text(2 * ry - h) + arc + Text(rx) + " " + Text(-ry) + "z").Data;
        }

        // 颜色里自带的透明度（rgba、#rrggbbaa）会被忽略，拆成颜色和透明度两项
        void Solid(XmlElement e, string which)
        {
            string s = Style(e, which) ?? "";
            if (!s.StartsWith("rgb") && !(s.StartsWith("#") && (s.Length == 5 || s.Length == 9))) return;
            double alpha = 1;
            if (s[0] == '#') alpha = s.Length == 9 ? int.Parse(s.Substring(7), NumberStyles.HexNumber) / 255.0 : int.Parse(s.Substring(4), NumberStyles.HexNumber) / 15.0;
            Color c = Parse(s, e, ref alpha);
            if (alpha >= 1) return;
            SetStyle(e, which, "#" + (c.ToArgb() & 0xFFFFFF).ToString("X6"));
            SetStyle(e, which + "-opacity", Text(alpha * Number(Style(e, which + "-opacity"), 1)));
            changed = true;
        }

        void Code(XmlElement e, string which, Outline shape, Affine space)
        {
            XmlElement source = Target(Style(e, which));
            if (source == null) return;
            Fill f = source.LocalName == "pattern" ? (which == "fill" ? Pattern(source, shape, space) : null) : Gradient(source, shape, space);
            if (f == null) return;
            while (text.Contains(next.ToString("X6"))) next += 0x000103;
            string code = next.ToString("X6");
            next += 0x000103;
            fills.Add(code, f);
            SetStyle(e, which, "#" + code);
            changed = true;
        }

        // 渐变可以引用另一个渐变，缺少的属性从被引用的那个取
        string Attribute(XmlElement e, string name)
        {
            for (int i = 0; e != null && i < 20; i++)
            {
                if (e.HasAttribute(name)) return e.GetAttribute(name);
                string id = Link(e);
                if (id == null || !ids.TryGetValue(id, out e)) return "";
            }
            return "";
        }

        List<Stop> Stops(XmlElement e)
        {
            List<Stop> r = new List<Stop>();
            for (int i = 0; e != null && i < 20 && r.Count == 0; i++)
            {
                double at = 0;
                foreach (XmlNode n in e.ChildNodes)
                {
                    XmlElement s = n as XmlElement;
                    if (s == null || s.LocalName != "stop") continue;
                    Stop p = new Stop();
                    p.At = at = Math.Max(at, Math.Max(0, Math.Min(1, Number(s.GetAttribute("offset"), 0)))); // 位置不能倒退
                    p.Alpha = Math.Max(0, Math.Min(1, Number(Own(s, "stop-opacity"), 1)));
                    p.Color = Parse(Own(s, "stop-color"), s, ref p.Alpha);
                    r.Add(p);
                }
                string id = Link(e);
                if (id == null || !ids.TryGetValue(id, out e)) e = null;
            }
            return r;
        }

        Color Average(List<Stop> stops)
        {
            if (stops.Count == 0) return Color.Gray;
            double r = 0, g = 0, b = 0, w = 0;
            foreach (Stop s in stops) { double a = s.Alpha + 0.001; r += s.Color.R * a; g += s.Color.G * a; b += s.Color.B * a; w += a; }
            return Color.FromArgb((int)(r / w), (int)(g / w), (int)(b / w));
        }

        Fill Gradient(XmlElement e, Outline shape, Affine space)
        {
            Fill f = new Fill();
            f.Stops = Stops(e);
            if (f.Stops.Count == 0) return null;
            f.Plain = Average(f.Stops);
            string spread = Attribute(e, "spreadMethod");
            f.Spread = spread == "reflect" || spread == "repeat"; f.Mirror = spread == "reflect";
            f.Space = space;
            double whole = 1; // userSpaceOnUse 里的百分比相对画布
            if (Attribute(e, "gradientUnits") == "userSpaceOnUse")
            {
                double[] v = Outline.Numbers(doc.DocumentElement.GetAttribute("viewBox"));
                if (v.Length == 4) whole = v[2];
            }
            else
            {
                if (shape.Width <= 0 || shape.Height <= 0) return null; // 规范规定此时渐变不起作用
                f.Space = f.Space * new Affine(shape.Width, 0, 0, shape.Height, shape.Left, shape.Top);
            }
            f.Space = f.Space * Affine.Parse(Attribute(e, "gradientTransform"));
            if (Math.Abs(f.Space.Det) < 1e-12) return null;
            f.Radial = e.LocalName == "radialGradient";
            if (f.Radial)
            {
                f.X2 = Number(Attribute(e, "cx"), 0.5 * whole, whole); f.Y2 = Number(Attribute(e, "cy"), 0.5 * whole, whole); f.R = Number(Attribute(e, "r"), 0.5 * whole, whole);
                f.X1 = Number(Attribute(e, "fx"), f.X2, whole); f.Y1 = Number(Attribute(e, "fy"), f.Y2, whole);
                return f.R > 0 ? f : null;
            }
            f.X1 = Number(Attribute(e, "x1"), 0, whole); f.Y1 = Number(Attribute(e, "y1"), 0, whole);
            f.X2 = Number(Attribute(e, "x2"), whole, whole); f.Y2 = Number(Attribute(e, "y2"), 0, whole);
            return f.X1 != f.X2 || f.Y1 != f.Y2 ? f : null;
        }

        // 图案没有对应的 PowerPoint 填充，画成一张图片填进形状里
        Fill Pattern(XmlElement e, Outline shape, Affine space)
        {
            if (shape.Width <= 0 || shape.Height <= 0) return null;
            Fill f = new Fill();
            f.Plain = Color.Gray;
            foreach (XmlElement x in e.SelectNodes(".//*[@fill]"))
            {
                double a = 1;
                string c = x.GetAttribute("fill");
                if (c != "none" && !c.StartsWith("url")) { f.Plain = Parse(c, x, ref a); break; }
            }
            double l = double.MaxValue, t = double.MaxValue, r = double.MinValue, b = double.MinValue;
            for (int i = 0; i < 4; i++)
            {
                double[] p = space.At(shape.Left + (i % 2) * shape.Width, shape.Top + (i / 2) * shape.Height);
                l = Math.Min(l, p[0]); r = Math.Max(r, p[0]); t = Math.Min(t, p[1]); b = Math.Max(b, p[1]);
            }
            f.Left = l; f.Top = t; f.Width = r - l; f.Height = b - t;
            f.Picture = (XmlDocument)original.CloneNode(true);
            XmlElement root = f.Picture.DocumentElement;
            Prune(root);
            root.RemoveAttribute("style"); root.RemoveAttribute("transform"); root.RemoveAttribute("preserveAspectRatio");
            root.SetAttribute("viewBox", Text(l) + " " + Text(t) + " " + Text(f.Width) + " " + Text(f.Height));
            root.SetAttribute("width", Text(f.Width)); root.SetAttribute("height", Text(f.Height));
            XmlElement g = f.Picture.CreateElement("g", Svg), box = f.Picture.CreateElement("rect", Svg);
            g.SetAttribute("transform", space.ToString());
            box.SetAttribute("x", Text(shape.Left)); box.SetAttribute("y", Text(shape.Top));
            box.SetAttribute("width", Text(shape.Width)); box.SetAttribute("height", Text(shape.Height));
            box.SetAttribute("style", "stroke:none;fill:url(#" + e.GetAttribute("id") + ")");
            g.AppendChild(box); root.AppendChild(g);
            return f;
        }

        // 只留下定义，去掉所有图形
        static void Prune(XmlElement e)
        {
            for (int i = e.ChildNodes.Count - 1; i >= 0; i--)
            {
                XmlElement c = e.ChildNodes[i] as XmlElement;
                if (c == null) continue;
                if (c.LocalName == "g" || c.LocalName == "svg" || c.LocalName == "switch" || c.LocalName == "a") Prune(c);
                else if (!Definition(c.LocalName)) e.RemoveChild(c);
            }
        }

        // ---------- 线条标记 ----------

        void Markers(XmlElement e, Outline shape)
        {
            if (e.LocalName != "path" && e.LocalName != "line" && e.LocalName != "polyline" && e.LocalName != "polygon") return;
            List<Outline.Vertex> v = shape.Vertices;
            string all = Style(e, "marker"); // marker 是三个属性的简写
            XmlElement start = MarkerOf(Style(e, "marker-start") ?? all), mid = MarkerOf(Style(e, "marker-mid") ?? all), end = MarkerOf(Style(e, "marker-end") ?? all);
            if (v.Count < 2 || (start == null && mid == null && end == null) || v.Count > 500) return;
            double weight = Number(Style(e, "stroke-width"), 1);
            XmlNode after = e;
            for (int i = 0; i < v.Count; i++)
            {
                XmlElement m = i == 0 ? start : i == v.Count - 1 ? end : mid;
                if (m == null) continue;
                double a = (v[i].In ?? v[i].Out ?? 0), b = (v[i].Out ?? v[i].In ?? 0);
                if (b - a > 180) b -= 360; else if (a - b > 180) b += 360; // 取夹角的平分线
                double turn = (a + b) / 2;
                string orient = m.GetAttribute("orient");
                if (!orient.StartsWith("auto")) turn = Number(orient, 0); else if (i == 0 && orient == "auto-start-reverse") turn += 180;
                double w = Get(m, "markerWidth", 3), h = Get(m, "markerHeight", 3);
                double[] box = Outline.Numbers(m.GetAttribute("viewBox"));
                Affine fit = box.Length == 4 && box[2] > 0 && box[3] > 0 ? Fit(box, w, h, m.GetAttribute("preserveAspectRatio")) : Affine.Identity;
                double[] at = fit.At(Get(m, "refX", 0), Get(m, "refY", 0));
                double k = Fixed(m) ? 1 : weight;
                Affine place = Affine.Parse(e.GetAttribute("transform")) * Affine.Move(v[i].X, v[i].Y) * Affine.Turn(turn) * Affine.Zoom(k, k) * Affine.Move(-at[0], -at[1]) * fit;
                XmlElement g = doc.CreateElement("g", Svg);
                g.SetAttribute("transform", place.ToString());
                // 标记不继承线条的样式，但上层的组会影响它，所以写上默认值
                g.SetAttribute("style", "fill:" + (Style(m, "fill") ?? "black") + ";stroke:" + (Style(m, "stroke") ?? "none") + ";stroke-width:" + (Style(m, "stroke-width") ?? "1") + ";stroke-dasharray:none;opacity:" + (Own(e, "opacity") ?? "1"));
                foreach (XmlNode n in m.ChildNodes) g.AppendChild(n.CloneNode(true));
                foreach (XmlElement x in g.SelectNodes(".//*"))
                {
                    x.RemoveAttribute("id");
                    foreach (string which in new string[] { "fill", "stroke" })
                    {
                        string from = (Own(x, which) ?? "").Replace("context-", ""); // 跟随线条的颜色
                        if (from != "fill" && from != "stroke") continue;
                        string color = Style(e, from) ?? (from == "fill" ? "black" : "none");
                        SetStyle(x, which, color.StartsWith("url") && Target(color) != null ? ColorTranslator.ToHtml(Average(Stops(Target(color)))) : color);
                    }
                }
                after = e.ParentNode.InsertAfter(g, after);
                changed = true;
                Fade(g); // 组的透明度同样要分给里面的每个图形
            }
            foreach (string name in new string[] { "marker", "marker-start", "marker-mid", "marker-end" }) if (Style(e, name) != null) SetStyle(e, name, "none");
        }

        // 标记大小是否固定，不随线宽变化。PowerPoint 存入 SVG 时会改写：默认的 strokeWidth 被写出来，userSpaceOnUse 反而省略了
        bool Fixed(XmlElement marker)
        {
            string units = marker.GetAttribute("markerUnits");
            if (units.Length > 0) return units == "userSpaceOnUse";
            return marker.GetAttribute("overflow") == "hidden" && doc.DocumentElement.GetAttribute("overflow") == "hidden";
        }

        XmlElement MarkerOf(string value)
        {
            Match m = Regex.Match(value ?? "", @"^url\(\s*['""]?#([^'"")]+?)['""]?\s*\)");
            XmlElement e;
            return m.Success && ids.TryGetValue(m.Groups[1].Value, out e) && e.LocalName == "marker" ? e : null;
        }

        void Fade(XmlElement g)
        {
            double own = Number(Own(g, "opacity"), 1);
            if (own >= 1) return;
            SetStyle(g, "opacity", "1");
            foreach (XmlElement x in g.SelectNodes(".//*")) if (x.LocalName != "g") SetStyle(x, "opacity", Text(own * Number(Own(x, "opacity"), 1)));
        }

        // ---------- 转换后：补上填充 ----------

        /// <summary>整张图的坐标 → 页面上的坐标。图片放在 (l, t)，大小 w×h。</summary>
        Affine Page(float l, float t, float w, float h)
        {
            double[] v = Outline.Numbers(page[0]);
            double nw, nh;
            bool box = Size(out nw, out nh);
            return Affine.Move(l, t) * Affine.Zoom(w / nw, h / nh) * (box ? Fit(v, nw, nh, page[3]) : Affine.Identity);
        }

        // 图片本来的宽高；没有写明时按 viewBox 推算。返回是否有 viewBox
        bool Size(out double nw, out double nh)
        {
            double[] v = Outline.Numbers(page[0]);
            string sw = page[1], sh = page[2];
            bool box = v.Length == 4 && v[2] > 0 && v[3] > 0;
            nw = sw.EndsWith("%") ? 0 : Number(sw, 0); nh = sh.EndsWith("%") ? 0 : Number(sh, 0);
            if (nw <= 0) nw = box ? (nh > 0 ? nh * v[2] / v[3] : v[2]) : 300;
            if (nh <= 0) nh = box ? nw * v[3] / v[2] : 150;
            return box;
        }

        /// <summary>给转换出来的形状补上渐变和图案。</summary>
        public void Apply(PPT.Application app, PPT.Slide slide, List<PPT.Shape> shapes, float l, float t, float w, float h)
        {
            if (fills.Count == 0) return;
            Dictionary<string, PPT.Shape> made = new Dictionary<string, PPT.Shape>();
            foreach (PPT.Shape s in shapes) made[s.Id.ToString(CultureInfo.InvariantCulture)] = s;
            try
            {
                List<PPT.Shape> targets = new List<PPT.Shape>();
                List<XmlElement> looks = new List<XmlElement>();
                List<Fill> pictures = new List<Fill>();
                Affine page = Page(l, t, w, h);
                foreach (XmlElement sp in Package.SlideXml(slide).SelectNodes("//*[local-name()='sp' or local-name()='cxnSp']"))
                {
                    XmlElement name = (XmlElement)sp.SelectSingleNode("*/*[local-name()='cNvPr']"), pr = (XmlElement)sp.SelectSingleNode("*[local-name()='spPr']");
                    PPT.Shape s;
                    if (name == null || pr == null || !made.TryGetValue(name.GetAttribute("id"), out s)) continue;
                    bool any = false;
                    foreach (XmlElement c in pr.SelectNodes("*[local-name()='solidFill']/*[local-name()='srgbClr'] | *[local-name()='ln']/*[local-name()='solidFill']/*[local-name()='srgbClr']"))
                    {
                        Fill f;
                        if (!fills.TryGetValue(c.GetAttribute("val").ToUpperInvariant(), out f)) continue;
                        XmlElement a = (XmlElement)c.SelectSingleNode("*[local-name()='alpha']");
                        double alpha = a == null ? 1 : Number(a.GetAttribute("val"), 100000) / 100000;
                        XmlElement old = (XmlElement)c.ParentNode;
                        XmlElement look = f.Picture == null ? Gradient(f, page, pr, alpha, sp.OwnerDocument) : PictureFill(pictures.Count, alpha, sp.OwnerDocument);
                        if (f.Picture != null) pictures.Add(f);
                        old.ParentNode.ReplaceChild(look, old);
                        any = true;
                    }
                    if (any) { targets.Add(s); looks.Add(sp); }
                }
                if (targets.Count == 0) return;
                List<string> files = new List<string>();
                PPT.Presentation p = null;
                try
                {
                    foreach (Fill f in pictures) files.Add(Draws(app, f, page));
                    p = Package.Template(app, looks, files);
                    for (int i = 0; i < targets.Count; i++) { p.Slides[1].Shapes[i + 1].PickUp(); targets[i].Apply(); }
                }
                finally
                {
                    if (p != null) { p.Saved = Office.MsoTriState.msoTrue; p.Close(); }
                    foreach (string f in files) Package.TryDelete(f);
                }
            }
            finally { Tidy(shapes); }
        }

        // 万一有没补上的，换成接近的纯色，不能把作记号的颜色留在图里
        void Tidy(List<PPT.Shape> shapes)
        {
            Dictionary<int, Color> plain = new Dictionary<int, Color>();
            foreach (KeyValuePair<string, Fill> f in fills)
            {
                int c = int.Parse(f.Key, NumberStyles.HexNumber);
                plain[(c >> 16) | (c & 0xFF00) | ((c & 255) << 16)] = f.Value.Plain;
            }
            foreach (PPT.Shape s in shapes)
            {
                if (s.Type != Office.MsoShapeType.msoFreeform && s.Type != Office.MsoShapeType.msoAutoShape && s.Type != Office.MsoShapeType.msoLine) continue;
                Color c;
                if (s.Fill.Visible == Office.MsoTriState.msoTrue && s.Fill.Type == Office.MsoFillType.msoFillSolid && plain.TryGetValue(s.Fill.ForeColor.RGB, out c)) s.Fill.ForeColor.RGB = ColorTranslator.ToOle(c);
                if (s.Line.Visible == Office.MsoTriState.msoTrue && plain.TryGetValue(s.Line.ForeColor.RGB, out c)) s.Line.ForeColor.RGB = ColorTranslator.ToOle(c);
            }
        }

        static XmlElement Add(XmlElement to, string name, params string[] attributes)
        {
            XmlElement e = to.OwnerDocument.CreateElement("a", name, Draw);
            for (int i = 0; i + 1 < attributes.Length; i += 2) e.SetAttribute(attributes[i], attributes[i + 1]);
            to.AppendChild(e);
            return e;
        }

        static string Share(double v) { return ((long)Math.Round(Math.Max(-20000, Math.Min(20000, v)) * 100000)).ToString(CultureInfo.InvariantCulture); }

        XmlElement PictureFill(int index, double alpha, XmlDocument d)
        {
            XmlElement f = d.CreateElement("a", "blipFill", Draw);
            f.SetAttribute("rotWithShape", "1");
            XmlElement blip = Add(f, "blip");
            blip.SetAttribute("index", index.ToString(CultureInfo.InvariantCulture)); // 由 Package.Template 换成真正的图片
            if (alpha < 0.9999) Add(blip, "alphaModFix", "amt", Share(alpha));
            Add(Add(f, "stretch"), "fillRect");
            return f;
        }

        XmlElement Gradient(Fill f, Affine page, XmlElement pr, double alpha, XmlDocument d)
        {
            // 形状可能旋转或翻转过，渐变要换算到它自己的坐标：原点在外框左上角，单位是磅
            XmlElement x = (XmlElement)pr.SelectSingleNode("*[local-name()='xfrm']");
            XmlElement off = (XmlElement)x.SelectSingleNode("*[local-name()='off']"), ext = (XmlElement)x.SelectSingleNode("*[local-name()='ext']");
            double w = Number(ext.GetAttribute("cx"), 0) / 12700, h = Number(ext.GetAttribute("cy"), 0) / 12700;
            double left = Number(off.GetAttribute("x"), 0) / 12700, top = Number(off.GetAttribute("y"), 0) / 12700;
            w = Math.Max(w, 0.01); h = Math.Max(h, 0.01);
            Affine own = Affine.Move(left + w / 2, top + h / 2) * Affine.Turn(Number(x.GetAttribute("rot"), 0) / 60000)
                * Affine.Zoom(Flag(x, "flipH") ? -1 : 1, Flag(x, "flipV") ? -1 : 1) * Affine.Move(-w / 2, -h / 2);
            Affine m = own.Inverse() * page * f.Space; // 渐变坐标 → 形状自己的坐标

            XmlElement g = d.CreateElement("a", "gradFill", Draw);
            g.SetAttribute("rotWithShape", "1");
            XmlElement list = Add(g, "gsLst");
            if (!f.Radial)
            {
                // t(x, y) = a·x + b·y + c：起点为 0，终点为 1；等色线与 (a, b) 垂直，斜切过的渐变也准确
                Affine back = m.Inverse();
                double dx = f.X2 - f.X1, dy = f.Y2 - f.Y1, n = dx * dx + dy * dy;
                double a = (back.A * dx + back.B * dy) / n, b = (back.C * dx + back.D * dy) / n, c = ((back.E - f.X1) * dx + (back.F - f.Y1) * dy) / n;
                double middle = a * w / 2 + b * h / 2 + c, half = (Math.Abs(a) * w + Math.Abs(b) * h) / 2;
                Write(list, f, middle - half, middle + half, alpha);
                Add(g, "lin", "ang", ((long)Math.Round(((Math.Atan2(b, a) * 180 / Math.PI + 360) % 360) * 60000) % 21600000).ToString(CultureInfo.InvariantCulture), "scaled", "0");
                return g;
            }
            // PowerPoint 的路径渐变是正圆：0% 在 fillToRect 的中心，100% 在 tileRect 的外接圆上，两者都相对形状的外框。椭圆取平均半径
            double[] focus = m.At(f.X1, f.Y1), centre = m.At(f.X2, f.Y2);
            double r = f.R * Math.Sqrt(Math.Abs(m.Det)), outer = r, cx = 0, cy = 0;
            for (int i = 0; i < 12; i++) // tileRect 要盖住整个形状；圆心随半径一起外推
            {
                double k = outer / r;
                cx = focus[0] + (centre[0] - focus[0]) * k; cy = focus[1] + (centre[1] - focus[1]) * k;
                double need = Math.Max(Math.Max(cx, w - cx), Math.Max(cy, h - cy)) * Math.Sqrt(2) * 1.001;
                if (need <= outer) break;
                outer = need;
            }
            Write(list, f, 0, outer / r, alpha);
            double q = outer / Math.Sqrt(2);
            XmlElement path = Add(g, "path", "path", "circle");
            double px = focus[0] / w, py = focus[1] / h;
            Add(path, "fillToRect", "l", Share(px), "t", Share(py), "r", Share(1 - px), "b", Share(1 - py));
            Add(g, "tileRect", "l", Share((cx - q) / w), "t", Share((cy - q) / h), "r", Share(1 - (cx + q) / w), "b", Share(1 - (cy + q) / h));
            return g;
        }

        static bool Flag(XmlElement e, string name) { string v = e.GetAttribute(name); return v == "1" || v == "true"; }

        static Stop At(Fill f, double t)
        {
            List<Stop> s = f.Stops;
            if (t <= s[0].At) return s[0];
            for (int i = 1; i < s.Count; i++)
                if (t <= s[i].At)
                {
                    double k = s[i].At > s[i - 1].At ? (t - s[i - 1].At) / (s[i].At - s[i - 1].At) : 1;
                    Stop r = new Stop();
                    r.Alpha = s[i - 1].Alpha + (s[i].Alpha - s[i - 1].Alpha) * k;
                    r.Color = Color.FromArgb(Mix(s[i - 1].Color.R, s[i].Color.R, k), Mix(s[i - 1].Color.G, s[i].Color.G, k), Mix(s[i - 1].Color.B, s[i].Color.B, k));
                    return r;
                }
            return s[s.Count - 1];
        }

        static int Mix(int a, int b, double k) { return (int)Math.Round(a + (b - a) * k); }

        // 写出形状范围 lo..hi 内的渐变色标。范围以外的部分按 SVG 的规则延伸或重复。
        static void Write(XmlElement list, Fill f, double lo, double hi, double alpha)
        {
            List<double[]> at = new List<double[]>(); // 位置，以及取颜色的位置
            List<Stop> colors = new List<Stop>();
            bool wrap = f.Spread && (lo < -0.001 || hi > 1.001) && hi - lo < 40;
            int first = wrap ? (int)Math.Floor(lo) : 0, last = wrap ? (int)Math.Ceiling(hi) - 1 : 0;
            for (int n = first; n <= last; n++)
            {
                bool back = f.Mirror && (n & 1) != 0;
                List<double> own = new List<double>();
                own.Add(0); foreach (Stop s in f.Stops) own.Add(s.At); own.Add(1);
                if (back) own.Reverse();
                for (int i = 0; i < own.Count; i++)
                {
                    // 同一位置有两个色标表示颜色突变，两个都要保留
                    int stop = back ? own.Count - 2 - i : i - 1;
                    at.Add(new double[] { n + (back ? 1 - own[i] : own[i]) });
                    colors.Add(stop < 0 ? f.Stops[0] : stop >= f.Stops.Count ? f.Stops[f.Stops.Count - 1] : f.Stops[stop]);
                }
            }
            double range = Math.Max(hi - lo, 1e-9);
            List<double> pos = new List<double>();
            List<Stop> use = new List<Stop>();
            Put(pos, use, 0, Sample(at, colors, lo));
            for (int i = 0; i < at.Count; i++) if (at[i][0] > lo && at[i][0] < hi) Put(pos, use, (at[i][0] - lo) / range, colors[i]);
            Put(pos, use, 1, Sample(at, colors, hi));
            // PowerPoint 混合颜色的算法和 SVG 不同，颜色相差大的地方补几个中间色；最多 10 个，在 PowerPoint 里才好改
            while (pos.Count < 10)
            {
                int best = -1;
                double most = 24;
                for (int i = 1; i < pos.Count; i++)
                {
                    Color a = use[i - 1].Color, b = use[i].Color;
                    double d = Math.Max(Math.Abs(a.R - b.R), Math.Max(Math.Abs(a.G - b.G), Math.Abs(a.B - b.B)));
                    if (pos[i] - pos[i - 1] > 0.02 && d > most) { most = d; best = i; }
                }
                if (best < 0) break;
                Stop m = new Stop(), p = use[best - 1], q = use[best];
                m.Alpha = (p.Alpha + q.Alpha) / 2;
                m.Color = Color.FromArgb(Mix(p.Color.R, q.Color.R, 0.5), Mix(p.Color.G, q.Color.G, 0.5), Mix(p.Color.B, q.Color.B, 0.5));
                pos.Insert(best, (pos[best - 1] + pos[best]) / 2); use.Insert(best, m);
            }
            for (int i = 0; i < pos.Count; i++)
            {
                XmlElement c = Add(Add(list, "gs", "pos", Share(pos[i])), "srgbClr", "val", (use[i].Color.ToArgb() & 0xFFFFFF).ToString("X6"));
                if (use[i].Alpha * alpha < 0.9999) Add(c, "alpha", "val", Share(use[i].Alpha * alpha));
            }
        }

        static void Put(List<double> pos, List<Stop> use, double p, Stop s)
        {
            int n = pos.Count;
            if (n > 0 && Math.Abs(pos[n - 1] - p) < 1e-6 && use[n - 1].Color.ToArgb() == s.Color.ToArgb() && use[n - 1].Alpha == s.Alpha) return;
            pos.Add(p); use.Add(s);
        }

        static Stop Sample(List<double[]> at, List<Stop> colors, double t)
        {
            Fill f = new Fill();
            for (int i = 0; i < at.Count; i++) { Stop s = new Stop(); s.At = at[i][0]; s.Color = colors[i].Color; s.Alpha = colors[i].Alpha; f.Stops.Add(s); }
            return At(f, t);
        }

        // 用 PowerPoint 自己画出图案，保存成图片
        static string Draws(PPT.Application app, Fill f, Affine page)
        {
            string svg = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg"), png = Path.ChangeExtension(svg, ".png");
            double k = Math.Sqrt(Math.Abs(page.Det));
            double zoom = Math.Max(1, Math.Min(6, 1500 / (Math.Max(f.Width, f.Height) * k))); // 每磅约 8 个像素，最大约 2000 像素
            PPT.Presentation p = app.Presentations.Add(Office.MsoTriState.msoFalse);
            try
            {
                using (XmlTextWriter w = new XmlTextWriter(svg, new UTF8Encoding(false))) f.Picture.Save(w);
                PPT.Shape s = p.Slides.Add(1, PPT.PpSlideLayout.ppLayoutBlank).Shapes.AddPicture(svg, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue, 0, 0, (float)(f.Width * k * zoom), (float)(f.Height * k * zoom));
                ((object)s).GetType().InvokeMember("Export", System.Reflection.BindingFlags.InvokeMethod, null, s, new object[] { png, 2 });
                return png;
            }
            finally { p.Saved = Office.MsoTriState.msoTrue; p.Close(); Package.TryDelete(svg); }
        }
    }
}
