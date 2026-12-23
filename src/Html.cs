// draw.io、Mermaid 等软件把文字存成网页片段（foreignObject），PowerPoint 不认识，只能显示备用的图片，或者整段丢掉。
// 这里按浏览器的规则把文字排好，换成普通的 SVG 文字，拆分后就能直接修改。只处理文字，表格、公式和图片保留备用的画面。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using FontFamily = System.Windows.Media.FontFamily;
using FormattedText = System.Windows.Media.FormattedText;
using Typeface = System.Windows.Media.Typeface;

#pragma warning disable 618 // 旧系统上的 .NET 没有新的写法

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // 格式相同的一段文字
        sealed class Piece
        {
            public string Text, Family, Color, Line, Back; // Line：下划线、删除线；Back：底色
            public double Size, Raise, Width;        // Raise：上标、下标移动的距离
            public bool Bold, Italic, Break;         // Break：在这里换行
            public Piece Copy(string text) { Piece r = (Piece)MemberwiseClone(); r.Text = text; return r; }
        }

        // 排好的一行字或一个底色块
        sealed class Placed { public double X, Y, W, H; public List<Piece> Runs; public string Back, Border; public double Thick; public int Anchor; }

        static readonly Dictionary<string, FontFamily> families = new Dictionary<string, FontFamily>();

        // 字体列表里第一个装了的字体
        static string Installed(string list)
        {
            foreach (string one in (list ?? "").Split(','))
            {
                string n = one.Trim().Trim('"', '\'').Trim();
                switch (n.ToLowerInvariant())
                {
                    case "": continue;
                    case "helvetica": case "sans-serif": case "system-ui": case "-apple-system": case "ui-sans-serif": case "blinkmacsystemfont": return "Arial";
                    case "times": case "serif": case "ui-serif": return "Times New Roman";
                    case "monospace": case "ui-monospace": return "Consolas";
                    case "courier": return "Courier New";
                }
                lock (families)
                {
                    FontFamily f;
                    if (!families.TryGetValue(n, out f))
                    {
                        try { using (System.Drawing.FontFamily g = new System.Drawing.FontFamily(n)) f = new FontFamily(n); } catch (ArgumentException) { f = null; }
                        families[n] = f;
                    }
                    if (f != null) return n;
                }
            }
            return "Arial";
        }

        // 列表里第一个字体没有装时，PowerPoint 不会像浏览器那样用后面的，而是换成默认字体
        static string Usable(string list)
        {
            if (list.IndexOf(',') < 0) return list;
            string first = list.Split(',')[0].Trim().Trim('"', '\'').Trim(), found = Installed(list);
            if (first.Equals("Helvetica", StringComparison.OrdinalIgnoreCase) || first.Equals(found, StringComparison.OrdinalIgnoreCase)) return list; // Windows 自己会把 Helvetica 换成 Arial
            foreach (string one in list.Split(',')) if (one.Trim().Trim('"', '\'').Trim().Equals(found, StringComparison.OrdinalIgnoreCase)) return "'" + found + "'";
            return found == "Arial" && list.IndexOf("sans-serif", StringComparison.OrdinalIgnoreCase) < 0 ? list : "'" + found + "'";
        }

        static FontFamily Family(string name)
        {
            lock (families)
            {
                FontFamily f;
                if (!families.TryGetValue(name, out f) || f == null) families[name] = f = new FontFamily(name);
                return f;
            }
        }

        static readonly Dictionary<string, double[]> metrics = new Dictionary<string, double[]>();

        // 基线以上、以下的高度和行间距，以字号为单位
        static double[] Metrics(string name)
        {
            lock (metrics)
            {
                double[] m;
                if (metrics.TryGetValue(name, out m)) return m;
                using (System.Drawing.FontFamily f = new System.Drawing.FontFamily(name))
                {
                    FontStyle s = FontStyle.Regular;
                    foreach (FontStyle one in new FontStyle[] { FontStyle.Regular, FontStyle.Bold, FontStyle.Italic }) if (f.IsStyleAvailable(one)) { s = one; break; }
                    double em = f.GetEmHeight(s), up = f.GetCellAscent(s) / em, down = f.GetCellDescent(s) / em;
                    return metrics[name] = new double[] { up, down, Math.Max(0, f.GetLineSpacing(s) / em - up - down) };
                }
            }
        }

        static double Measure(Piece r)
        {
            FormattedText t = new FormattedText(r.Text, CultureInfo.InvariantCulture, System.Windows.FlowDirection.LeftToRight,
                new Typeface(Family(r.Family), r.Italic ? System.Windows.FontStyles.Italic : System.Windows.FontStyles.Normal, r.Bold ? System.Windows.FontWeights.Bold : System.Windows.FontWeights.Normal, System.Windows.FontStretches.Normal),
                r.Size, System.Windows.Media.Brushes.Black);
            return t.WidthIncludingTrailingWhitespace;
        }

        static double Heading(XmlElement e)
        {
            if (e.NamespaceURI != Html) return 0;
            switch (e.LocalName) { case "h1": return 2; case "h2": return 1.5; case "h3": return 1.17; case "h5": case "sub": case "sup": case "small": return 0.83; case "h6": return 0.67; }
            return 0;
        }

        // 替换一个 foreignObject。fallback 表示它在 switch 里、另有备用的内容；这时遇到处理不了的内容返回 false，不做改动。
        bool Web(XmlElement fo, bool fallback)
        {
            foreach (XmlElement x in fo.SelectNodes(".//*"))
                switch (x.LocalName)
                {
                    case "img": case "svg": case "table": case "canvas": case "video": case "math": case "input": case "textarea": case "iframe": case "mjx-container":
                        if (fallback) return false;
                        break;
                }
            double[] port = Port(fo);
            double x0 = Number(fo.GetAttribute("x"), 0, port[0]), y0 = Number(fo.GetAttribute("y"), 0, port[1]), w = Number(fo.GetAttribute("width"), port[0], port[0]), h = Number(fo.GetAttribute("height"), port[1], port[1]);
            List<Placed> made = new List<Placed>();
            double used;
            Flow(fo, x0, y0, w, h, made, out used);
            XmlElement g = doc.CreateElement("g", Svg);
            if (fo.HasAttribute("transform")) g.SetAttribute("transform", fo.GetAttribute("transform"));
            foreach (Placed p in made) Emit(g, p);
            fo.ParentNode.ReplaceChild(g, fo);
            changed = true;
            return true;
        }

        // 所在画布的宽高，百分比以它为准
        static double[] Port(XmlElement e)
        {
            for (XmlElement x = e.ParentNode as XmlElement; x != null; x = x.ParentNode as XmlElement)
            {
                if (x.LocalName != "svg" && x.LocalName != "symbol") continue;
                double[] v = Outline.Numbers(x.GetAttribute("viewBox"));
                if (v.Length == 4) return new double[] { v[2], v[3] };
                if (x.HasAttribute("width") && x.HasAttribute("height") && !x.GetAttribute("width").EndsWith("%")) return new double[] { Unit(x.GetAttribute("width")), Unit(x.GetAttribute("height")) };
            }
            return new double[] { 300, 150 };
        }

        void Emit(XmlElement g, Placed p)
        {
            if (p.Runs == null)
            {
                XmlElement box = doc.CreateElement("rect", Svg);
                box.SetAttribute("x", Text(p.X)); box.SetAttribute("y", Text(p.Y)); box.SetAttribute("width", Text(p.W)); box.SetAttribute("height", Text(p.H));
                box.SetAttribute("style", "fill:" + (p.Back ?? "none") + ";stroke:" + (p.Border ?? "none") + ";stroke-width:" + Text(p.Thick) + ";stroke-dasharray:none;opacity:1");
                g.AppendChild(box);
                return;
            }
            // 上标、下标单独成段，其余的一行是一段文字
            double x = p.X;
            for (int i = 0; i < p.Runs.Count; )
            {
                int j = i;
                double wide = 0;
                while (j < p.Runs.Count && p.Runs[j].Raise == p.Runs[i].Raise) wide += p.Runs[j++].Width;
                bool all = j - i == p.Runs.Count;
                XmlElement t = doc.CreateElement("text", Svg);
                t.SetAttribute("x", Text(all && p.Anchor == 1 ? x + wide / 2 : all && p.Anchor == 2 ? x + wide : x));
                t.SetAttribute("y", Text(p.Y - p.Runs[i].Raise));
                t.SetAttribute("style", "text-anchor:" + (all && p.Anchor == 1 ? "middle" : all && p.Anchor == 2 ? "end" : "start") + ";stroke:none;letter-spacing:0;" + Look(p.Runs[i]));
                if (j - i == 1) t.AppendChild(doc.CreateTextNode(p.Runs[i].Text));
                else for (int n = i; n < j; n++)
                {
                    XmlElement s = doc.CreateElement("tspan", Svg);
                    s.SetAttribute("style", Look(p.Runs[n]));
                    s.AppendChild(doc.CreateTextNode(p.Runs[n].Text));
                    t.AppendChild(s);
                }
                XmlAttribute space = doc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace");
                space.Value = "preserve"; t.SetAttributeNode(space);
                g.AppendChild(t);
                x += wide; i = j;
            }
        }

        static string Look(Piece r)
        {
            return "fill:" + r.Color + ";font-family:'" + r.Family + "';font-size:" + Text(r.Size) + "px;font-weight:" + (r.Bold ? "bold" : "normal") + ";font-style:" + (r.Italic ? "italic" : "normal") + (r.Line != null ? ";text-decoration:" + r.Line : "");
        }

        // ---------- 排版 ----------

        string Css(XmlElement e, string name) { string v = Own(e, name); return v != null && v.IndexOf("var(") >= 0 ? Resolve(v, e) : v; }

        double Length(XmlElement e, string name, double whole, double other)
        {
            string v = Css(e, name);
            if (v == null || v == "auto" || v == "none" || v == "normal" || v.EndsWith("content")) return other;
            if (v.EndsWith("%")) return Number(v, other, whole);
            return v.EndsWith("em") ? Number(v, 0) * (v.EndsWith("rem") ? 16 : Size(e)) : Unit(v);
        }

        // 四边之一：padding-top、margin-left 等，也认识 padding: 1px 2px 这样的简写
        double Side(XmlElement e, string kind, int side, double whole, double other)
        {
            string v = Css(e, kind + "-" + new string[] { "top", "right", "bottom", "left" }[side]);
            if (v == null)
            {
                string all = Css(e, kind);
                if (all == null) return other;
                string[] p = all.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                if (p.Length == 0) return other;
                v = p.Length == 1 ? p[0] : p.Length == 2 ? p[side % 2] : p.Length == 3 ? p[side == 3 ? 1 : side] : p[side];
            }
            if (v == "auto") return 0;
            return v.EndsWith("%") ? Number(v, 0, whole) : v.EndsWith("em") ? Number(v, 0) * (v.EndsWith("rem") ? 16 : Size(e)) : Unit(v);
        }

        string Display(XmlElement e)
        {
            string v = Css(e, "display");
            if (v != null) return v;
            switch (e.LocalName)
            {
                case "script": case "style": case "head": case "title": case "template": case "annotation": return "none";
                case "div": case "p": case "h1": case "h2": case "h3": case "h4": case "h5": case "h6": case "ul": case "ol": case "li": case "body": case "html": case "pre": case "blockquote": case "center":
                case "section": case "article": case "header": case "footer": case "table": case "tbody": case "tr": case "td": case "th": case "hr": return "block";
            }
            return "inline";
        }

        double Before(XmlElement e, bool top, double w)
        {
            double other = 0, s = Size(e);
            switch (e.LocalName)
            {
                case "p": case "ul": case "ol": case "h3": other = s; break;
                case "h1": other = 0.67 * s; break;
                case "h2": other = 0.83 * s; break;
                case "h4": other = 1.33 * s; break;
                case "h5": other = 1.67 * s; break;
                case "h6": other = 2.33 * s; break;
            }
            return Side(e, "margin", top ? 0 : 2, w, other);
        }

        // 把 e 的内容排在 (x, y) 起、宽 w 的区域里，返回高度；used 是内容实际的最大宽度
        double Flow(XmlElement e, double x, double y, double w, double h, List<Placed> made, out double used)
        {
            used = 0;
            string show = Display(e);
            if (show.EndsWith("flex") || show.EndsWith("grid")) return Flex(e, x, y, w, h, made, out used);
            double at = y, gap = 0;
            List<Piece> line = new List<Piece>();
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                string d = c == null ? "inline" : Display(c);
                if (d == "none") continue;
                bool alone = d == "inline-block" && Single(e, c);
                if (d.StartsWith("inline") && !alone && !(c != null && Holds(c))) { if (c != null) Inline(c, line); else if (n is XmlText || n is XmlCDataSection || n is XmlWhitespace || n is XmlSignificantWhitespace) Add(line, e, n.Value); continue; }
                double u;
                at += Lines(e, line, x, at, w, made, out u); used = Math.Max(used, u); if (u > 0) gap = 0;
                line.Clear();
                double before = Before(c, true, w);
                at += Math.Max(before, gap); gap = Before(c, false, w);
                at += Block(c, x, at, w, made, out u, d != "block" && d != "list-item" && d != "inline", Align(e)); used = Math.Max(used, u);
            }
            double last;
            at += Lines(e, line, x, at, w, made, out last); used = Math.Max(used, last);
            return at + (last > 0 ? 0 : gap) - y;
        }

        // 行内元素里又有成块的内容，例如 <span><p>…</p></span>
        bool Holds(XmlElement e)
        {
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                if (c == null) continue;
                string d = Display(c);
                if (d != "none" && (!d.StartsWith("inline") || Holds(c))) return true;
            }
            return false;
        }

        // 除了空白，e 里只有 c 一项内容
        static bool Single(XmlElement e, XmlElement c)
        {
            foreach (XmlNode n in e.ChildNodes) if (n != c && (n is XmlElement || (n.Value ?? "").Trim().Length > 0)) return false;
            return true;
        }

        int Align(XmlElement e)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                string v = Css(x, "text-align") ?? (x.NamespaceURI == Html ? (x.LocalName == "center" ? "center" : x.HasAttribute("align") ? x.GetAttribute("align") : null) : null);
                if (v == null || v == "inherit") continue;
                return v.EndsWith("center") ? 1 : v.EndsWith("right") || v == "end" ? 2 : 0;
            }
            return 0;
        }

        // 一个块：外边距（左右）、边框、内边距和内容。shrink 表示宽度按内容收缩，再按 align 对齐
        double Block(XmlElement c, double x, double y, double w, List<Placed> made, out double used, bool shrink, int align)
        {
            double ml = Side(c, "margin", 3, w, 0), mr = Side(c, "margin", 1, w, 0), pt = Side(c, "padding", 0, w, 0), pr = Side(c, "padding", 1, w, 0), pb = Side(c, "padding", 2, w, 0), pl = Side(c, "padding", 3, w, c.LocalName == "ul" || c.LocalName == "ol" ? 40 : 0);
            double thick;
            bool line = Display(c) == "inline"; // 只因为里面有成块的内容才到这里，自己没有框
            string border = Frame(c, out thick), back = Back(c);
            if (line) border = back = null;
            double edge = border == null ? 0 : thick, extra = pl + pr + 2 * edge;
            bool outer = Css(c, "box-sizing") == "border-box";
            double inner = Length(c, "width", w, double.NaN), most = Length(c, "max-width", w, double.PositiveInfinity), tall = Length(c, "height", 0, double.NaN);
            if (outer) { inner -= extra; most -= extra; tall -= pt + pb + 2 * edge; }
            double u;
            bool set = !double.IsNaN(inner);
            if (!set)
            {
                inner = Math.Max(0, w - ml - mr - extra);
                if (shrink) { Flow(c, 0, 0, inner <= 0 ? 1e6 : inner, 0, new List<Placed>(), out u); inner = Math.Ceiling(u * 64) / 64; }
            }
            inner = Math.Max(0, Math.Min(inner, most));
            double left = x + ml;
            if (shrink && align > 0) left = x + (w - inner - extra - ml - mr) * (align == 1 ? 0.5 : 1) + ml;
            else if (set && Css(c, "margin-left") == "auto" && Css(c, "margin-right") == "auto") left = x + (w - inner - extra) / 2;
            int mark = made.Count;
            double high = Flow(c, left + edge + pl, y + edge + pt, inner, double.IsNaN(tall) ? 0 : tall, made, out u);
            if (!double.IsNaN(tall)) high = tall;
            high = Math.Max(high, Length(c, "min-height", 0, 0));
            if (c.LocalName == "li") Bullet(c, left + edge + pl, made, mark);
            high += pt + pb + 2 * edge;
            if (back != null || border != null) made.Insert(mark, new Placed { X = left + edge / 2, Y = y + edge / 2, W = inner + extra - edge, H = high - edge, Back = back, Border = border, Thick = thick });
            used = ml + mr + extra + (set ? inner : Math.Min(u, inner > 0 ? Math.Max(inner, u) : u));
            return high;
        }

        string Back(XmlElement e)
        {
            string v = Css(e, "background-color") ?? Css(e, "background");
            return v == null || v == "none" || v == "initial" || v.StartsWith("url") || v.Contains("gradient(") ? null : Solid(v, e);
        }

        void Bullet(XmlElement li, double x, List<Placed> made, int from)
        {
            XmlElement list = li.ParentNode as XmlElement;
            string kind = Css(li, "list-style-type") ?? (list == null ? null : Css(list, "list-style-type"));
            if (kind == "none" || from >= made.Count || made[from].Runs == null) return;
            int n = 1;
            for (XmlNode p = li.PreviousSibling; p != null; p = p.PreviousSibling) if (p.LocalName == "li") n++;
            Piece r = made[from].Runs[0].Copy(list != null && list.LocalName == "ol" ? n + "." : "•");
            r.Width = Measure(r);
            made.Add(new Placed { X = x - r.Width - r.Size * 0.4, Y = made[from].Y, Runs = new List<Piece> { r } });
        }

        string Frame(XmlElement e, out double thick)
        {
            thick = 0;
            string v = Css(e, "border");
            if (v == null || v == "none") return null;
            Match m = Regex.Match(v, @"(^|\s)([\d.]+)(px)?(?=\s|$)");
            if (!m.Success || v.Contains("none") || v.Contains("hidden")) return null;
            thick = Number(m.Groups[2].Value, 1);
            string color = Regex.Replace(v.Remove(m.Index, m.Length), @"\b(solid|dashed|dotted|double)\b", "").Trim();
            return thick > 0 ? Solid(color.Length > 0 ? color : "currentColor", e) : null;
        }

        // 颜色换成普通写法；透明的返回 null
        string Solid(string v, XmlElement e)
        {
            v = Paints(v, e);
            double alpha = 1;
            Color c = Parse(v, e, ref alpha);
            return alpha <= 0.001 ? null : Write(c, alpha);
        }

        // 弹性布局：一排或一列，按 justify-content 和 align-items 对齐
        double Flex(XmlElement e, double x, double y, double w, double h, List<Placed> made, out double used)
        {
            bool column = (Css(e, "flex-direction") ?? "row").StartsWith("column");
            string main = Regex.Replace(Css(e, "justify-content") ?? "", @"\b(un)?safe\s+", ""), cross = Regex.Replace(Css(e, "align-items") ?? "", @"\b(un)?safe\s+", "");
            List<XmlElement> items = new List<XmlElement>();
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                if (c == null && (n.Value ?? "").Trim().Length > 0) { c = doc.CreateElement("div", Html); e.ReplaceChild(c, n); c.AppendChild(n); return Flex(e, x, y, w, h, made, out used); }
                if (c != null && Display(c) != "none") items.Add(c);
            }
            double[] wide = new double[items.Count], high = new double[items.Count];
            double sumW = 0, sumH = 0, maxW = 0, maxH = 0;
            for (int i = 0; i < items.Count; i++)
            {
                double all = w > 0 ? w : 1e6;
                high[i] = Block(items[i], 0, 0, all, new List<Placed>(), out wide[i], true, 0) + Before(items[i], true, w) + Before(items[i], false, w);
                sumW += wide[i]; sumH += high[i]; maxW = Math.Max(maxW, wide[i]); maxH = Math.Max(maxH, high[i]);
            }
            double total = Math.Max(h, column ? sumH : (h > 0 ? h : maxH));
            if (h > 0) total = h;
            double at = column ? Place(main, total - sumH) : Place(main, w - sumW);
            for (int i = 0; i < items.Count; i++)
            {
                double left = column ? Place(cross, w - wide[i]) : at, top = column ? at : Place(cross, total - high[i]), u;
                bool stretch = column && (cross == "" || cross == "stretch" || cross == "normal");
                Block(items[i], x + left, y + top + Before(items[i], true, w), stretch ? w : Math.Max(wide[i], 0.01), made, out u, !stretch, 0);
                at += column ? high[i] : wide[i];
            }
            used = column ? maxW : sumW;
            return total;
        }

        static double Place(string how, double room)
        {
            return how == "center" || how == "space-around" || how == "space-evenly" ? room / 2 : how == "flex-end" || how == "end" || how == "right" ? room : 0;
        }

        // ---------- 行内文字 ----------

        void Inline(XmlElement e, List<Piece> line)
        {
            if (e.LocalName == "br") { Piece r = Format(e); r.Text = ""; r.Break = true; line.Add(r); return; }
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                if (c != null) { if (Display(c) != "none") Inline(c, line); }
                else if (n is XmlText || n is XmlCDataSection || n is XmlWhitespace || n is XmlSignificantWhitespace) Add(line, e, n.Value);
            }
        }

        string Space(XmlElement e)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                string v = Css(x, "white-space");
                if (v != null && v != "inherit") return v;
                if (x.LocalName == "pre" && x.NamespaceURI == Html) return "pre";
            }
            return "normal";
        }

        void Add(List<Piece> line, XmlElement e, string text)
        {
            Piece f = Format(e);
            string mode = Space(e);
            if (f.Size <= 0 || text.Length == 0) return;
            if (!mode.StartsWith("pre") && mode != "break-spaces") text = Regex.Replace(text, @"[ \t\r\n]+", " ");
            else if (mode == "pre-line") text = Regex.Replace(text, @"[ \t]+", " ");
            string[] rows = text.Replace("\r", "").Split('\n');
            for (int i = 0; i < rows.Length; i++)
            {
                if (i > 0) { Piece b = f.Copy(""); b.Break = true; line.Add(b); }
                if (rows[i].Length > 0) line.Add(f.Copy(rows[i].Replace('\t', ' ')));
            }
        }

        // 一段文字的格式，沿着上级逐层查找
        Piece Format(XmlElement e)
        {
            Piece r = new Piece();
            r.Size = Size(e);
            string family = null, color = null, weight = null, italic = null, back = null;
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                bool web = x.NamespaceURI == Html, font = web && x.LocalName == "font";
                string name = web ? x.LocalName : "";
                family = family ?? Css(x, "font-family") ?? (font && x.HasAttribute("face") ? x.GetAttribute("face") : name == "code" || name == "pre" || name == "kbd" ? "Consolas" : null);
                color = color ?? (web || x.LocalName == "foreignObject" || color == null ? Css(x, "color") : null) ?? (font && x.HasAttribute("color") ? x.GetAttribute("color") : null);
                weight = weight ?? Css(x, "font-weight") ?? (name == "b" || name == "strong" || name == "th" || Regex.IsMatch(name, "^h[1-6]$") ? "bold" : null);
                italic = italic ?? Css(x, "font-style") ?? (name == "i" || name == "em" || name == "cite" || name == "var" ? "italic" : null);
                string line = Css(x, "text-decoration") ?? Css(x, "text-decoration-line") ?? (name == "u" || name == "ins" ? "underline" : name == "s" || name == "del" || name == "strike" ? "line-through" : null);
                if (r.Line == null && line != null && web) r.Line = line.Contains("underline") ? "underline" : line.Contains("line-through") ? "line-through" : null;
                string shift = web ? Css(x, "vertical-align") ?? (name == "sub" || name == "sup" ? (name == "sup" ? "super" : "sub") : null) : null;
                if (r.Raise == 0 && shift == "super") r.Raise = Above(x) / 3; else if (r.Raise == 0 && shift == "sub") r.Raise = -Above(x) / 5;
                if (back == null && web && Display(x) == "inline" && !Holds(x)) back = Back(x);
            }
            if (e.LocalName == "foreignObject") r.Raise = 0;
            r.Family = Installed(family); r.Back = back;
            r.Color = Solid(color ?? "black", e) ?? "rgba(0,0,0,0)";
            r.Bold = weight != null && (weight.StartsWith("bold") || Number(weight, 400) >= 600);
            r.Italic = italic != null && italic != "normal";
            return r;
        }

        static bool Wide(char c) { return c >= '\u2E80' && c <= '\u9FFF' || c >= '\uAC00' && c <= '\uD7AF' || c >= '\uFF00' && c <= '\uFF60'; } // 中日韩文字之间可以换行

        // 折行并放好每一行，返回总高度
        double Lines(XmlElement e, List<Piece> runs, double x, double y, double w, List<Placed> made, out double used)
        {
            used = 0;
            string mode = Space(e);
            bool wrap = mode != "nowrap" && mode != "pre", tail = mode == "break-spaces", keep = mode.StartsWith("pre") || tail; // tail：行尾的空格也占宽度
            List<List<Piece>> rows = new List<List<Piece>>();
            List<Piece> row = new List<Piece>();
            double at = 0;
            bool any = false;
            foreach (Piece r in runs) if (r.Break || r.Text.Trim().Length > 0 || (keep && r.Text.Length > 0)) any = true;
            if (!any) return 0;
            foreach (Piece r in runs)
            {
                if (r.Break) { rows.Add(row); row = new List<Piece>(); row.Add(r.Copy("")); at = 0; continue; }
                List<string> words = new List<string>(Words(r.Text));
                for (int i = 0; i < words.Count; i++)
                {
                    string t = words[i];
                    bool first = true;
                    foreach (Piece q in row) if (q.Text.Length > 0) first = false;
                    if (!keep && t == " " && (first || Ends(row))) continue;
                    Piece piece = r.Copy(t);
                    piece.Width = Measure(piece);
                    if (wrap && !first && t.Trim().Length > 0 && at + piece.Width + (tail && i + 1 < words.Count && words[i + 1] == " " ? Measure(r.Copy(" ")) : 0) > w + 0.05) { rows.Add(row); row = new List<Piece>(); at = 0; }
                    row.Add(piece); at += piece.Width;
                }
            }
            rows.Add(row);
            if (rows.Count > 1 && Empty(rows[rows.Count - 1])) rows.RemoveAt(rows.Count - 1); // 末尾的 <br> 不另起一行
            int align = Align(e);
            double top = y;
            Piece basic = Format(e);
            foreach (List<Piece> one in rows)
            {
                double room = 0;
                if (tail) foreach (Piece r in one) room += r.Width;
                while ((!keep || tail) && one.Count > 0 && one[one.Count - 1].Text == " ") one.RemoveAt(one.Count - 1);
                List<Piece> joined = new List<Piece>();
                double wide = 0, up = 0, down = 0;
                List<Piece> sizes = new List<Piece>(one);
                if (basic.Size > 0) sizes.Add(basic); // 每一行至少和段落自己的字号一样高
                foreach (Piece r in sizes)
                {
                    double[] f = Metrics(r.Family); // 浏览器把上下高度取成整数
                    double asc = Math.Round(f[0] * r.Size), full = asc + Math.Round(f[1] * r.Size), high = Height(e, r.Size, full + f[2] * r.Size);
                    up = Math.Max(up, asc + (high - full) / 2 + r.Raise); down = Math.Max(down, high - asc - (high - full) / 2 - r.Raise);
                }
                foreach (Piece r in one)
                {
                    if (r.Text.Length == 0) continue;
                    wide += r.Width;
                    Piece p = joined.Count > 0 ? joined[joined.Count - 1] : null;
                    if (p != null && p.Raise == r.Raise && p.Back == r.Back && Look(p) == Look(r)) { p.Text += r.Text; p.Width += r.Width; } else joined.Add(r);
                }
                used = Math.Max(used, Math.Max(wide, room));
                double from = x + (align == 0 ? 0 : (w - wide) * (align == 1 ? 0.5 : 1));
                foreach (Piece r in joined)
                {
                    double[] f = Metrics(r.Family);
                    if (r.Back != null) made.Add(new Placed { X = from, Y = top + up - r.Raise - Math.Round(f[0] * r.Size), W = r.Width, H = Math.Round(f[0] * r.Size) + Math.Round(f[1] * r.Size), Back = r.Back });
                    from += r.Width;
                }
                if (joined.Count > 0) made.Add(new Placed { X = x + (align == 0 ? 0 : (w - wide) * (align == 1 ? 0.5 : 1)), Y = top + up, Runs = joined, Anchor = align });
                top += up + down;
            }
            return top - y;
        }

        static bool Ends(List<Piece> row) { return row[row.Count - 1].Text.EndsWith(" "); }

        static bool Empty(List<Piece> row) { foreach (Piece r in row) if (r.Text.Trim().Length > 0) return false; return true; }

        static IEnumerable<string> Words(string s)
        {
            int from = 0;
            for (int i = 0; i < s.Length; i++)
                if (s[i] == ' ' || Wide(s[i])) { if (i > from) yield return s.Substring(from, i - from); yield return s.Substring(i, 1); from = i + 1; }
            if (from < s.Length) yield return s.Substring(from);
        }

        double Height(XmlElement e, double size, double normal)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                string v = Css(x, "line-height");
                if (v == null || v == "inherit") continue;
                if (v == "normal") break;
                if (v.EndsWith("%")) return Number(v, 1, 1) * Size(x);
                if (v.EndsWith("em")) return Number(v, 1) * Size(x);
                return Regex.IsMatch(v, @"[a-z]$") ? Unit(v) : Number(v, 1.2) * size;
            }
            return normal;
        }
    }
}
