// 读入时把 PowerPoint 显示不了、或者会让它丢掉内容的写法，换成它认识的：
// 嵌在图片里的 SVG 小图标、沿曲线排列的文字、和图片比例不一致的画布、重复的闭合命令、负的宽高。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        int depth; // 图片里的 SVG 又嵌了 SVG
        string folder; // 从文件导入时，文件所在的文件夹

        // Illustrator、Inkscape 可以只写图片的文件名。同一个文件夹里找得到时放进来
        void Beside()
        {
            if (folder == null) return;
            long total = 0;
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='image']"))
                foreach (XmlAttribute a in e.Attributes)
                {
                    if (a.LocalName != "href" || a.Value.Length == 0 || a.Value.Length > 1000 || a.Value[0] == '#' || a.Value.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        string name = a.Value;
                        if (name.StartsWith("file:", StringComparison.OrdinalIgnoreCase)) name = new Uri(name).LocalPath;
                        else if (Regex.IsMatch(name, "^[a-zA-Z][a-zA-Z+.-]+:|^//")) continue; // 网址
                        else if (!System.IO.File.Exists(Path.Combine(folder, name))) name = Uri.UnescapeDataString(name);
                        string file = Path.GetFullPath(Path.Combine(folder, name));
                        if (!file.StartsWith(folder.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase) || !System.IO.File.Exists(file)) file = Path.Combine(folder, Path.GetFileName(name)); // 文件夹搬动过
                        string kind = Path.GetExtension(file).TrimStart('.').ToLowerInvariant();
                        switch (kind) { case "png": case "gif": case "bmp": case "jpeg": break; case "jpg": kind = "jpeg"; break; case "svg": kind = "svg+xml"; break; default: continue; }
                        if (!System.IO.File.Exists(file) || (total += new FileInfo(file).Length) > 40000000) continue;
                        a.Value = "data:image/" + kind + ";base64," + Convert.ToBase64String(System.IO.File.ReadAllBytes(file)); changed = true;
                    }
                    catch (Exception) { } // 不是能用的文件名
                }
        }

        // <image href="data:image/svg+xml,…">（draw.io、D2 的图标）里面的图形直接放进来，才能显示，也才能编辑
        void Inline()
        {
            if (depth > 3) return;
            Dictionary<string, Paint> read = new Dictionary<string, Paint>();
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='image']"))
            {
                XmlAttribute href = null;
                foreach (XmlAttribute a in e.Attributes) if (a.LocalName == "href" && a.Value.TrimStart().StartsWith("data:image/svg", StringComparison.OrdinalIgnoreCase)) href = a;
                if (href == null) continue;
                Paint p;
                if (!read.TryGetValue(href.Value, out p)) read[href.Value] = p = Inside(href.Value.Trim());
                if (p == null) continue;
                XmlElement from = p.doc.DocumentElement, to = doc.CreateElement("svg", Svg);
                double nw, nh;
                bool box = p.Size(out nw, out nh);
                foreach (XmlNode n in from.ChildNodes) to.AppendChild(doc.ImportNode(n, true));
                foreach (XmlAttribute a in from.Attributes) if (a.NamespaceURI.Length == 0 && (Shown(a.Name) || a.Name == "style")) to.SetAttribute(a.Name, a.Value);
                string mark = "pse" + next++ + "-";
                foreach (XmlElement x in to.SelectNodes(".//*"))
                    foreach (XmlAttribute a in x.Attributes)
                        if (a.Name == "id") a.Value = mark + a.Value;
                        else if (a.LocalName == "href" && a.Value.StartsWith("#")) a.Value = "#" + mark + a.Value.Substring(1);
                        else if (a.Value.IndexOf("url(") >= 0) a.Value = Regex.Replace(a.Value, @"url\(\s*(['""]?)#", "url($1#" + mark);
                to.SetAttribute("viewBox", box ? from.GetAttribute("viewBox") : "0 0 " + Text(nw) + " " + Text(nh));
                foreach (string name in new string[] { "x", "y", "width", "height", "preserveAspectRatio", "transform", "clip-path", "mask", "filter", "opacity", "display", "visibility" })
                    if (e.HasAttribute(name)) to.SetAttribute(name, e.GetAttribute(name));
                foreach (string name in new string[] { "width", "height" })
                    if (!to.HasAttribute(name) || to.GetAttribute(name) == "auto")
                    {
                        string other = e.GetAttribute(name == "width" ? "height" : "width");
                        double k = other.Length == 0 || other == "auto" || other.EndsWith("%") ? 1 : Unit(other) / (name == "width" ? nh : nw);
                        to.SetAttribute(name, Text((name == "width" ? nw : nh) * k));
                    }
                to.SetAttribute("overflow", "hidden");
                e.ParentNode.ReplaceChild(to, e); changed = true;
            }
        }

        Paint Inside(string uri)
        {
            try
            {
                int comma = uri.IndexOf(',');
                string head = uri.Substring(0, comma), body = uri.Substring(comma + 1);
                byte[] b = head.EndsWith(";base64", StringComparison.OrdinalIgnoreCase) ? Convert.FromBase64String(Uri.UnescapeDataString(body)) : Encoding.UTF8.GetBytes(Uri.UnescapeDataString(body));
                Paint p = new Paint();
                p.depth = depth + 1;
                p.Load(b);
                XmlElement root = p.doc.DocumentElement;
                p.page = new string[] { root.GetAttribute("viewBox"), root.GetAttribute("width"), root.GetAttribute("height"), root.GetAttribute("preserveAspectRatio") };
                return p;
            }
            catch (Exception) { return null; } // 不是能读的 SVG
        }

        // 画布和图片的比例不一致时，浏览器会等比例缩放并留空，PowerPoint 转换时却会拉伸变形。
        // 把画布改成和图片一样的比例，两边就一致了
        void Canvas()
        {
            XmlElement root = doc.DocumentElement;
            page = new string[] { root.GetAttribute("viewBox"), root.GetAttribute("width"), root.GetAttribute("height"), root.GetAttribute("preserveAspectRatio") };
            double nw, nh;
            double[] v = Outline.Numbers(page[0]);
            if (!Size(out nw, out nh) || page[1].EndsWith("%") || page[2].EndsWith("%") || Math.Abs(nw * v[3] - nh * v[2]) < 0.002 * nh * v[2]) return;
            Affine m = Fit(v, nw, nh, page[3]);
            if (page[3] == "none")
            {
                XmlElement g = doc.CreateElement("g", Svg);
                g.SetAttribute("transform", m.ToString());
                List<XmlNode> inside = new List<XmlNode>();
                foreach (XmlNode n in root.ChildNodes) if (n is XmlElement && !Definition(n.LocalName)) inside.Add(n);
                foreach (XmlNode n in inside) g.AppendChild(n);
                root.AppendChild(g);
                root.SetAttribute("viewBox", "0 0 " + Text(nw) + " " + Text(nh));
            }
            else
            {
                double[] a = m.Inverse().At(0, 0), b = m.Inverse().At(nw, nh);
                root.SetAttribute("viewBox", Text(a[0]) + " " + Text(a[1]) + " " + Text(b[0] - a[0]) + " " + Text(b[1] - a[1]));
            }
            root.RemoveAttribute("preserveAspectRatio");
            changed = true;
        }

        // 写在样式里的 transform（网页里常见），以及 transform-origin。PowerPoint 都不认识，换成普通的 transform
        void Turned(XmlElement e)
        {
            Dictionary<string, string> set = e.HasAttribute("style") ? Declarations(e.GetAttribute("style")) : null;
            string css = null, origin = e.HasAttribute("transform-origin") ? e.GetAttribute("transform-origin") : null, box = e.HasAttribute("transform-box") ? e.GetAttribute("transform-box") : "view-box", v;
            if (set != null) { set.TryGetValue("transform", out css); if (set.TryGetValue("transform-origin", out v)) origin = v; if (set.TryGetValue("transform-box", out v)) box = v; }
            if (css == null && (origin == null || !e.HasAttribute("transform"))) return;
            Rect area = new Rect(0, 0, 0, 0);
            if (origin != null && Regex.IsMatch(origin, "%|center|left|right|top|bottom") || css != null && css.IndexOf('%') >= 0)
            {
                double[] port = Port(e);
                area = new Rect(0, 0, port[0], port[1]);
                if (box == "fill-box" || box == "content-box" || box == "stroke-box" || box == "border-box")
                    try { area = Reach(e, 0); if (area.IsEmpty) return; } catch (Exception) { return; }
            }
            Affine m = Affine.Identity;
            if (css == null) m = Affine.Parse(e.GetAttribute("transform"));
            else if (css != "none")
                foreach (Match f in Regex.Matches(css, @"([a-zA-Z0-9]+)\(([^)]*)\)"))
                {
                    string[] a = f.Groups[2].Value.Split(new char[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    if (a.Length == 0) continue;
                    double x = Length(a[0], area.Width), y = a.Length > 1 ? Length(a[1], area.Height) : 0;
                    switch (f.Groups[1].Value.ToLowerInvariant())
                    {
                        case "translate": case "translate3d": m = m * Affine.Move(x, y); break;
                        case "translatex": m = m * Affine.Move(x, 0); break;
                        case "translatey": m = m * Affine.Move(0, Length(a[0], area.Height)); break;
                        case "scale": case "scale3d": m = m * Affine.Zoom(Number(a[0], 1), Number(a[a.Length > 1 ? 1 : 0], 1)); break;
                        case "scalex": m = m * Affine.Zoom(Number(a[0], 1), 1); break;
                        case "scaley": m = m * Affine.Zoom(1, Number(a[0], 1)); break;
                        case "rotate": case "rotatez": m = m * Affine.Turn(Degrees(a[0])); break;
                        case "skewx": m = m * new Affine(1, 0, Math.Tan(Degrees(a[0]) * Math.PI / 180), 1, 0, 0); break;
                        case "skewy": m = m * new Affine(1, Math.Tan(Degrees(a[0]) * Math.PI / 180), 0, 1, 0, 0); break;
                        case "skew": m = m * new Affine(1, a.Length > 1 ? Math.Tan(Degrees(a[1]) * Math.PI / 180) : 0, Math.Tan(Degrees(a[0]) * Math.PI / 180), 1, 0, 0); break;
                        case "matrix": if (a.Length == 6) m = m * new Affine(Number(a[0], 1), Number(a[1], 0), Number(a[2], 0), Number(a[3], 1), Number(a[4], 0), Number(a[5], 0)); break;
                        case "matrix3d": if (a.Length == 16) m = m * new Affine(Number(a[0], 1), Number(a[1], 0), Number(a[4], 0), Number(a[5], 1), Number(a[12], 0), Number(a[13], 0)); break;
                    }
                }
            if (origin != null)
            {
                string[] o = origin.Split(new char[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                if (o.Length > 1 && (o[0] == "top" || o[0] == "bottom" || o[1] == "left" || o[1] == "right")) { string t = o[0]; o[0] = o[1]; o[1] = t; }
                if (o.Length == 1) o = o[0] == "top" || o[0] == "bottom" ? new string[] { "center", o[0] } : new string[] { o[0], "center" };
                if (o.Length > 1)
                {
                    double x = area.X + (o[0] == "left" ? 0 : o[0] == "right" ? area.Width : o[0] == "center" ? area.Width / 2 : Length(o[0], area.Width));
                    double y = area.Y + (o[1] == "top" ? 0 : o[1] == "bottom" ? area.Height : o[1] == "center" ? area.Height / 2 : Length(o[1], area.Height));
                    m = Affine.Move(x, y) * m * Affine.Move(-x, -y);
                }
            }
            else if (css != null && box == "fill-box") m = Affine.Move(area.X, area.Y) * m * Affine.Move(-area.X, -area.Y);
            e.SetAttribute("transform", m.ToString());
            e.RemoveAttribute("transform-origin");
            if (set != null)
            {
                foreach (string name in new string[] { "transform", "transform-origin", "transform-box" }) set.Remove(name);
                StringBuilder b = new StringBuilder();
                foreach (KeyValuePair<string, string> d in set) b.Append(d.Key + ":" + d.Value + ";");
                e.SetAttribute("style", b.ToString());
            }
            changed = true;
        }

        static double Length(string v, double whole) { return v.EndsWith("%") ? Number(v, 0) * whole : Unit(v); }

        static double Degrees(string v)
        {
            double n = Number(v, 0);
            return v.EndsWith("grad") ? n * 0.9 : v.EndsWith("rad") ? n * 180 / Math.PI : v.EndsWith("turn") ? n * 360 : n;
        }

        // 靠斜切变换做出来的斜体字，PowerPoint 会忽略斜切。换成真正的斜体
        void Slanted(XmlElement text)
        {
            Affine m = Affine.Parse(text.GetAttribute("transform")), n;
            double lean;
            if (!Upright(text, m, 0.12, out n, out lean) || lean > 0 || lean < -0.5) return;
            text.SetAttribute("transform", n.ToString());
            Lean(text);
            changed = true;
        }

        void Lean(XmlElement text)
        {
            foreach (XmlElement e in text.SelectNodes("descendant-or-self::*")) if (e == text || Own(e, "font-style") != null) SetStyle(e, "font-style", "italic");
        }

        // 立体图示里贴着侧面的字也是斜的，但 PowerPoint 转换后的文字不能倾斜。让它沿着原来的基线排列，space 是文字在整张图里的变换
        void Straight(XmlElement text, ref Affine space)
        {
            Affine n;
            double lean;
            if (!Upright(text, space, 0.02, out n, out lean)) return;
            text.SetAttribute("transform", (Affine.Parse(text.GetAttribute("transform")) * space.Inverse() * n).ToString());
            if (lean < -0.12 && lean >= -0.5) Lean(text);
            space = n; changed = true;
        }

        // 去掉变换 m 里的倾斜，基线的位置和方向不变
        static bool Upright(XmlElement text, Affine m, double least, out Affine n, out double lean)
        {
            n = m; lean = 0;
            double x = Math.Sqrt(m.A * m.A + m.B * m.B);
            if (x < 1e-9 || Math.Abs(m.Det) < 1e-12) return false;
            lean = (m.A * m.C + m.B * m.D) / m.Det; // 往右斜是负的
            if (Math.Abs(lean) < least) return false;
            double y = double.NaN;
            foreach (XmlElement e in text.SelectNodes("descendant-or-self::*"))
            {
                if (e.HasAttribute("dy")) return false;
                foreach (double v in Outline.Numbers(e.GetAttribute("y"))) if (double.IsNaN(y)) y = v; else if (Math.Abs(v - y) > 1e-6) return false;
            }
            if (double.IsNaN(y)) y = 0;
            double high = m.Det / x;
            n = new Affine(m.A, m.B, -m.B / x * high, m.A / x * high, 0, 0);
            double[] from = m.At(0, y), to = n.At(0, y);
            n.E = from[0] - to[0]; n.F = from[1] - to[1];
            return true;
        }

        static readonly Regex Closed = new Regex(@"[zZ](?:[\s,]*[zZ])+");

        // 连写的闭合命令和负的宽高，会让 PowerPoint 丢掉后面的全部内容
        void Broken(XmlElement e)
        {
            if (e.LocalName == "path")
            {
                string d = e.GetAttribute("d");
                if (Closed.IsMatch(d)) { e.SetAttribute("d", Closed.Replace(d, "Z")); changed = true; }
                return;
            }
            if (e.LocalName != "rect" && e.LocalName != "circle" && e.LocalName != "ellipse" && e.LocalName != "image" && e.LocalName != "use") return;
            if (e.LocalName == "use" && Link(e) == null) { e.ParentNode.RemoveChild(e); changed = true; return; } // 引用别的文件，看不见，PowerPoint 还会因此拒绝转换
            foreach (string name in new string[] { "width", "height", "r", "rx", "ry" })
            {
                string v = e.GetAttribute(name);
                if (v.Length == 0 || v[0] != '-' && v[0] != ' ' || Number(v, 0) >= 0) continue;
                if (e.LocalName == "rect" && name[0] == 'r') e.RemoveAttribute(name); else e.ParentNode.RemoveChild(e);
                changed = true;
                return;
            }
        }

        // 沿路径排列的文字，PowerPoint 完全不显示。按路径把每个字放到位并转好角度；路径是直线时整句放在一起
        void Along(XmlElement text)
        {
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement x in text.SelectNodes(".//*[local-name()='textPath']")) all.Add(x);
            XmlElement last = text;
            foreach (XmlElement t in all)
            {
                string d = t.GetAttribute("path");
                XmlElement way = null;
                string id = Link(t);
                if (d.Length == 0 && (id == null || !ids.TryGetValue(id, out way))) { t.ParentNode.RemoveChild(t); changed = true; continue; }
                PathGeometry g;
                try { g = Geometry.Parse(way == null ? Outline.Path(d).Data : Shape(way).Data).GetFlattenedPathGeometry(0.0005, ToleranceType.Relative); }
                catch (FormatException) { continue; }
                if (way != null && way.HasAttribute("transform")) { g = g.Clone(); g.Transform = new MatrixTransform(Flat(Affine.Parse(way.GetAttribute("transform")))); g = g.GetFlattenedPathGeometry(0.0005, ToleranceType.Relative); }
                // 折线上的点和到起点的长度
                List<double[]> line = new List<double[]>();
                double whole = 0;
                foreach (PathFigure f in g.Figures)
                {
                    System.Windows.Point from = f.StartPoint;
                    List<System.Windows.Point> p = new List<System.Windows.Point>();
                    foreach (PathSegment s in f.Segments)
                    {
                        PolyLineSegment many = s as PolyLineSegment;
                        LineSegment one = s as LineSegment;
                        if (many != null) p.AddRange(many.Points); else if (one != null) p.Add(one.Point);
                    }
                    if (f.IsClosed) p.Add(f.StartPoint);
                    foreach (System.Windows.Point to in p)
                    {
                        double n = (to - from).Length;
                        if (n > 0) line.Add(new double[] { whole, n, from.X, from.Y, (to.X - from.X) / n, (to.Y - from.Y) / n });
                        whole += n; from = to;
                    }
                }
                // 每个字，以及它所在的元素
                List<string> signs = new List<string>();
                List<XmlElement> owner = new List<XmlElement>();
                foreach (XmlNode n in t.SelectNodes(".//text()"))
                {
                    XmlElement at = n.ParentNode as XmlElement;
                    if (at == null || at.LocalName == "title" || at.LocalName == "desc") continue;
                    string v = Regex.Replace(n.Value, @"\s+", " ");
                    if (signs.Count == 0 || signs[signs.Count - 1] == " ") v = v.TrimStart();
                    for (int i = 0; i < v.Length; i++)
                    {
                        string c = char.IsSurrogatePair(v, i) ? v.Substring(i++, 2) : v[i].ToString();
                        signs.Add(c); owner.Add(at);
                    }
                }
                while (signs.Count > 0 && signs[signs.Count - 1] == " ") { signs.RemoveAt(signs.Count - 1); owner.RemoveAt(owner.Count - 1); }
                if (signs.Count == 0 || line.Count == 0) { t.ParentNode.RemoveChild(t); changed = true; continue; }
                double[] wide = new double[signs.Count];
                double sum = 0;
                for (int i = 0; i < signs.Count; i++)
                {
                    XmlElement at = owner[i];
                    string weight = Style(at, "font-weight") ?? "", slant = Style(at, "font-style") ?? "";
                    int look = (weight == "bold" || weight == "bolder" || Number(weight, 400) >= 600 ? 1 : 0) + (slant == "italic" || slant == "oblique" ? 2 : 0);
                    string gap = Style(at, "letter-spacing") ?? "normal";
                    wide[i] = Advance(Installed(Style(at, "font-family") ?? "Times New Roman"), look, signs[i]) * Size(at) + (gap == "normal" ? 0 : gap.EndsWith("em") ? Number(gap, 0) * Size(at) : Unit(gap));
                    sum += wide[i];
                }
                string start = t.GetAttribute("startOffset"), anchor = Style(t, "text-anchor") ?? "start";
                double now = start.EndsWith("%") ? Number(start, 0) * whole : Unit(start.Length == 0 ? "0" : start), lift = 0;
                for (XmlElement x = owner[0]; ; x = (XmlElement)x.ParentNode)
                {
                    string dy = x.GetAttribute("dy"), dx = x.GetAttribute("dx");
                    if (dy.Length > 0) lift += dy.EndsWith("em") ? Number(dy, 0) * Size(x) : Unit(dy.Split(' ', ',')[0]);
                    if (dx.Length > 0) now += dx.EndsWith("em") ? Number(dx, 0) * Size(x) : Unit(dx.Split(' ', ',')[0]);
                    if (x == text) break;
                }
                string base_ = Style(t, "dominant-baseline") ?? "auto";
                if (base_ == "middle" || base_ == "central") lift += 0.3 * Size(t); else if (base_ == "hanging" || base_ == "text-before-edge") lift += 0.75 * Size(t);
                if (anchor == "middle") now -= sum / 2; else if (anchor == "end") now -= sum;

                XmlElement group = doc.CreateElement("g", Svg);
                foreach (XmlAttribute a in text.Attributes)
                    if (a.NamespaceURI.Length == 0 && (Shown(a.Name) || a.Name == "style" || a.Name == "transform" || a.Name == "id" && all.Count == 1) && a.Name != "text-anchor" && a.Name != "dominant-baseline") group.SetAttribute(a.Name, a.Value);
                bool straight = true;
                foreach (double[] s in line) if (Math.Abs(s[4] * line[0][5] - s[5] * line[0][4]) > 0.01 || s[4] * line[0][4] + s[5] * line[0][5] < 0) straight = false;
                for (int i = 0; i < signs.Count; )
                {
                    int many = 1;
                    double w = wide[i];
                    if (straight) while (i + many < signs.Count && owner[i + many] == owner[i]) w += wide[i + many++];
                    double[] p = Spot(line, whole, straight ? now + Math.Min(w, 0.01) : now + w / 2);
                    if (p != null && (many > 1 || signs[i] != " "))
                    {
                        XmlElement c = doc.CreateElement("text", Svg);
                        string at = "";
                        for (int j = i; j < i + many; j++) at += signs[j];
                        c.AppendChild(doc.CreateTextNode(at));
                        // 中间每一层（textPath、tspan）的样式都带上，离文字近的优先
                        Dictionary<string, string> set = new Dictionary<string, string>();
                        for (XmlElement x = owner[i]; x != text; x = (XmlElement)x.ParentNode)
                        {
                            foreach (KeyValuePair<string, string> s in Declarations(x.GetAttribute("style"))) if (!set.ContainsKey(s.Key)) set[s.Key] = s.Value;
                            foreach (XmlAttribute a in x.Attributes) if (a.NamespaceURI.Length == 0 && Shown(a.Name) && !set.ContainsKey(a.Name)) set[a.Name] = a.Value;
                        }
                        set.Remove("dominant-baseline"); set["text-anchor"] = "start"; set["letter-spacing"] = many > 1 && set.ContainsKey("letter-spacing") ? set["letter-spacing"] : "0";
                        StringBuilder b = new StringBuilder();
                        foreach (KeyValuePair<string, string> s in set) b.Append(s.Key + ":" + s.Value + ";");
                        c.SetAttribute("style", b.ToString());
                        double back = straight ? Math.Min(w, 0.01) : w / 2;
                        c.SetAttribute("transform", (new Affine(p[2], p[3], -p[3], p[2], p[0], p[1]) * Affine.Move(-back, lift)).ToString());
                        c.SetAttribute("x", "0"); c.SetAttribute("y", "0");
                        group.AppendChild(c);
                    }
                    now += w; i += many;
                }
                t.ParentNode.RemoveChild(t);
                last.ParentNode.InsertAfter(group, last); last = group;
                changed = true;
            }
            if (text.InnerText.Trim().Length == 0) text.ParentNode.RemoveChild(text);
        }

        // 路径上离起点 at 处的位置和方向。超出路径的字不显示
        static double[] Spot(List<double[]> line, double whole, double at)
        {
            if (at < -1e-6 * whole || at > whole * (1 + 1e-6)) return null;
            int i = 0;
            while (i + 1 < line.Count && line[i + 1][0] <= at) i++;
            double[] s = line[i];
            double k = at - s[0];
            return new double[] { s[2] + s[4] * k, s[3] + s[5] * k, s[4], s[5] };
        }
    }
}
