// 各种软件导出的 SVG 里有不少只有浏览器才认识的写法：样式表里的复杂选择器、CSS 变量、hsl 颜色、网页文本等，
// PowerPoint 遇到时会画成黑色或者直接丢掉。这里在转换前统一换成最普通的写法。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Typeface = System.Windows.Media.Typeface;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        const string Html = "http://www.w3.org/1999/xhtml";
        const int Strong = 1000000; // !important 的样式最优先

        // ---------- 样式表 ----------

        // 选择器的一段，例如 g.node#a[data-x="1"]
        sealed class Part
        {
            public string Tag, Id;
            public bool Root, Child; // Child：前面是“>”，必须是直接上级
            public readonly List<string> Classes = new List<string>();
            public readonly List<string[]> Attributes = new List<string[]>(); // 名称、比较方式、值

            public static Part Parse(string s, ref int weight)
            {
                Part p = new Part();
                int at = 0;
                foreach (Match m in Regex.Matches(s, @"\G(?:(\*)|([.#])((?:[\w-]|\\.|[^\x00-\x7F])+)|\[\s*([\w:-]+)\s*(?:([~|^$*]?=)\s*(?:""([^""]*)""|'([^']*)'|([^\]\s]+)))?\s*\]|:(root)(?![\w-])|((?:[\w-]|[^\x00-\x7F])+))"))
                {
                    at = m.Index + m.Length;
                    if (m.Groups[2].Value == "#") { p.Id = m.Groups[3].Value.Replace("\\", ""); weight += 10000; }
                    else if (m.Groups[2].Value == ".") { p.Classes.Add(m.Groups[3].Value.Replace("\\", "")); weight += 100; }
                    else if (m.Groups[4].Success) { p.Attributes.Add(new string[] { m.Groups[4].Value, m.Groups[5].Value, m.Groups[6].Value + m.Groups[7].Value + m.Groups[8].Value }); weight += 100; }
                    else if (m.Groups[9].Success) { p.Root = true; weight += 100; }
                    else if (m.Groups[10].Success) { p.Tag = m.Groups[10].Value; weight++; }
                }
                return at == s.Length && at > 0 ? p : null; // 有看不懂的部分，例如 :hover，整条不用
            }

            public bool Fits(XmlElement e)
            {
                if (Tag != null && Tag != e.LocalName) return false;
                if (Id != null && Id != e.GetAttribute("id")) return false;
                if (Root && e != e.OwnerDocument.DocumentElement) return false;
                if (Classes.Count > 0)
                {
                    string all = e.GetAttribute("class");
                    if (all.Length == 0) return false;
                    string[] have = all.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string c in Classes) if (Array.IndexOf(have, c) < 0) return false;
                }
                foreach (string[] a in Attributes)
                {
                    if (!e.HasAttribute(a[0])) return false;
                    string v = e.GetAttribute(a[0]);
                    switch (a[1])
                    {
                        case "=": if (v != a[2]) return false; break;
                        case "^=": if (a[2].Length == 0 || !v.StartsWith(a[2], StringComparison.Ordinal)) return false; break;
                        case "$=": if (a[2].Length == 0 || !v.EndsWith(a[2], StringComparison.Ordinal)) return false; break;
                        case "*=": if (a[2].Length == 0 || !v.Contains(a[2])) return false; break;
                        case "~=": if (Array.IndexOf(v.Split(' '), a[2]) < 0) return false; break;
                        case "|=": if (v != a[2] && !v.StartsWith(a[2] + "-", StringComparison.Ordinal)) return false; break;
                    }
                }
                return true;
            }
        }

        sealed class Rule { public List<Part> Path; public int Weight; public Dictionary<string, string> Values; }

        void ReadStyle(string css)
        {
            css = Regex.Replace(css, @"/\*.*?\*/", "", RegexOptions.Singleline);
            css = Regex.Replace(css, @"@[\w-]+[^{;]*(?:;|\{(?:[^{}]|\{[^{}]*\})*\})", ""); // @media、@keyframes 等不处理
            foreach (Match m in Regex.Matches(css, @"([^{}]+)\{([^{}]*)\}"))
            {
                Dictionary<string, string> values = new Dictionary<string, string>(), strong = new Dictionary<string, string>();
                foreach (KeyValuePair<string, string> d in Declarations(m.Groups[2].Value, true))
                    if (d.Value.EndsWith("!important")) strong[d.Key] = d.Value.Substring(0, d.Value.Length - 10).Trim(); else values[d.Key] = d.Value;
                foreach (string one in m.Groups[1].Value.Split(','))
                {
                    List<Part> path = new List<Part>();
                    int weight = 0;
                    bool child = false, good = true;
                    foreach (string s in Regex.Replace(one, @"\s*>\s*", " > ").Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (s == ">") { child = true; continue; }
                        Part p = Part.Parse(s, ref weight);
                        if (p == null) { good = false; break; }
                        p.Child = child; child = false; path.Add(p);
                    }
                    if (!good || path.Count == 0) continue;
                    if (values.Count > 0) rules.Add(new Rule { Path = path, Weight = weight, Values = values });
                    if (strong.Count > 0) rules.Add(new Rule { Path = path, Weight = weight + Strong, Values = strong });
                }
            }
        }

        static Dictionary<string, string> Declarations(string css) { return Declarations(css, false); }

        static Dictionary<string, string> Declarations(string css, bool important)
        {
            Dictionary<string, string> r = new Dictionary<string, string>();
            if (css.IndexOf("/*") >= 0) css = Regex.Replace(css, @"/\*.*?\*/", "", RegexOptions.Singleline);
            foreach (string d in css.Split(';'))
            {
                int i = d.IndexOf(':');
                if (i <= 0) continue;
                string name = d.Substring(0, i).Trim(), value = d.Substring(i + 1).Trim();
                if (value.IndexOf('!') >= 0) value = Regex.Replace(value, @"\s*!\s*important\s*$", important ? "!important" : "");
                r[name.StartsWith("--") ? name : name.ToLowerInvariant()] = value;
                if (name == "font" && value.IndexOf('!') < 0 && value.IndexOf("var(") < 0) Shorthand(r, value);
            }
            return r;
        }

        static bool Fits(XmlElement e, Rule r) { return Fits(e, r.Path, r.Path.Count - 1); }

        static bool Fits(XmlElement e, List<Part> path, int i)
        {
            if (!path[i].Fits(e)) return false;
            if (i == 0) return true;
            for (XmlElement up = e.ParentNode as XmlElement; up != null; up = up.ParentNode as XmlElement)
            {
                if (Fits(up, path, i - 1)) return true;
                if (path[i].Child) return false;
            }
            return false;
        }

        // 元素自己的样式：style 属性优先，其次是样式表，最后是普通属性
        readonly Dictionary<string, Dictionary<string, string>> inlines = new Dictionary<string, Dictionary<string, string>>();

        // 同一个样式会反复用到，解析一次就记住。结果不能改动
        Dictionary<string, string> Inline(string css)
        {
            Dictionary<string, string> r;
            if (inlines.TryGetValue(css, out r)) return r;
            if (inlines.Count > 5000) inlines.Clear();
            inlines.Add(css, r = Declarations(css));
            return r;
        }

        string Own(XmlElement e, string name)
        {
            string v, inline = null, best = null;
            if (e.HasAttribute("style")) Inline(e.GetAttribute("style")).TryGetValue(name, out inline);
            if (inline != null && rules.Count == 0) return inline;
            int weight = -1;
            foreach (Rule r in rules)
                if (r.Weight >= weight && r.Values.TryGetValue(name, out v) && Fits(e, r)) { best = v; weight = r.Weight; }
            if (inline != null && weight < Strong) return inline;
            if (best != null) return best;
            return e.HasAttribute(name) ? e.GetAttribute(name).Trim() : null;
        }

        // 加上从上层继承的样式
        string Style(XmlElement e, string name)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                string v = Own(x, name);
                if (v != null && v != "inherit") return v;
            }
            return null;
        }

        // ---------- 换成普通的写法 ----------

        void Simplify()
        {
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement e in doc.SelectNodes("//*")) all.Add(e);
            foreach (XmlElement e in all) if (e.NamespaceURI == Svg && e.ParentNode != null) Broken(e);
            foreach (XmlElement e in all) if (e.LocalName == "switch" && e.NamespaceURI == Svg) Choose(e);
            foreach (XmlElement e in all) if (e.LocalName == "foreignObject" && e.ParentNode != null) Web(e, false);
            Reveal();
            // 样式表里的样式写到每个元素上。PowerPoint 只认识最简单的选择器
            List<Dictionary<string, string>> own = new List<Dictionary<string, string>>();
            if (rules.Count > 0)
            {
                rules.Sort(delegate(Rule a, Rule b) { return a.Weight.CompareTo(b.Weight); });
                foreach (XmlElement e in all)
                {
                    if (e.NamespaceURI != Svg || e.ParentNode == null) continue;
                    Dictionary<string, string> set = null, inline = null;
                    foreach (Rule r in rules)
                    {
                        if (!Fits(e, r)) continue;
                        if (set == null) { set = new Dictionary<string, string>(); inline = Declarations(e.GetAttribute("style")); }
                        foreach (KeyValuePair<string, string> d in r.Values) if (r.Weight >= Strong || !inline.ContainsKey(d.Key)) set[d.Key] = d.Value;
                    }
                    if (set == null) continue;
                    foreach (KeyValuePair<string, string> d in inline) if (!set.ContainsKey(d.Key)) set[d.Key] = d.Value;
                    StringBuilder b = new StringBuilder();
                    foreach (KeyValuePair<string, string> d in set) b.Append(d.Key + ":" + d.Value + ";");
                    e.SetAttribute("style", b.ToString());
                    foreach (string name in set.Keys) if (Shown(name)) e.RemoveAttribute(name);
                }
                foreach (XmlElement e in all) if (e.LocalName == "style" && e.NamespaceURI == Svg && e.ParentNode != null) e.ParentNode.RemoveChild(e);
                rules.Clear(); changed = true;
            }
            foreach (XmlElement e in all) if (e.NamespaceURI == Svg && Own(e, "unicode-bidi") != null) { SetStyle(e, "unicode-bidi", "normal"); changed = true; } // bidi-override 会让 PowerPoint 连文件都存不了
            foreach (XmlElement e in all) if (e.NamespaceURI == Svg && e.ParentNode != null) { Values(e); Turned(e); }
            foreach (XmlElement e in all) if (e.HasAttribute("pathLength") && e.NamespaceURI == Svg && e.ParentNode != null) Measured(e);
            Rename(all);
            foreach (XmlElement e in all)
                if (e.NamespaceURI == Svg && e != doc.DocumentElement && e.ParentNode != null && Share(e) && !Unitless(e) && !Later(e)) { double[] port = Port(e); Percents(e, port[0], port[1]); }
            Shadows();
            foreach (XmlElement e in all) if (e.LocalName == "text" && e.NamespaceURI == Svg && e.ParentNode != null && e.SelectSingleNode(".//*[local-name()='textPath']") != null) Along(e);
            Canvas();
            Invisible();
            foreach (XmlElement e in all) if ((e.LocalName == "text" || e.LocalName == "tspan") && e.NamespaceURI == Svg && e.ParentNode != null) Outlined(e);
            foreach (XmlElement e in all) if (e.LocalName == "text" && e.NamespaceURI == Svg && e.ParentNode != null) Spaces(e);
            foreach (XmlElement e in all) if (e.LocalName == "text" && e.NamespaceURI == Svg && e.ParentNode != null) Vertical(e);
            foreach (XmlElement e in all) if (e.LocalName == "text" && e.NamespaceURI == Svg && e.ParentNode != null) Level(e);
            foreach (XmlElement e in all) if (e.LocalName == "text" && e.NamespaceURI == Svg && e.ParentNode != null) Slanted(e);
            foreach (XmlElement e in all) if (e.HasAttribute("textLength") && e.NamespaceURI == Svg && e.ParentNode != null) Fitted(e);
            foreach (XmlElement e in all) if (e.LocalName == "image" && e.NamespaceURI == Svg && e.ParentNode != null) Sharp(e);
        }

        // LibreOffice 演示文稿导出的每一页都是隐藏的，要靠脚本才显示。不运行脚本时显示第一页
        void Reveal()
        {
            XmlElement first = null;
            foreach (XmlElement g in doc.SelectNodes("//*[@class='SlideGroup']/*"))
            {
                if (g.GetAttribute("visibility") != "hidden") return;
                if (first == null) first = g;
            }
            const string drawn = "[local-name()='path' or local-name()='text' or local-name()='rect' or local-name()='polygon' or local-name()='image' or local-name()='use'][not(ancestor::*[local-name()='defs' or local-name()='clipPath' or local-name()='mask' or local-name()='pattern' or local-name()='marker' or local-name()='symbol'])]";
            if (first == null && doc.SelectSingleNode("//*[@visibility='hidden']") != null && doc.SelectSingleNode("//*" + drawn + "[not(ancestor-or-self::*[@visibility='hidden'])]") == null)
                foreach (XmlElement g in doc.SelectNodes("//*[@visibility='hidden']")) // 存进演示文稿后 class 没有了，整张图都看不见
                    if (g.SelectSingleNode(".//*" + drawn) != null) { first = g; break; }
            if (first != null) { first.SetAttribute("visibility", "visible"); changed = true; }
        }

        // filter: drop-shadow(…) blur(…) 这种网页写法，换成等价的滤镜
        void Functions()
        {
            Dictionary<string, string> made = new Dictionary<string, string>();
            foreach (XmlElement e in doc.SelectNodes("//*[@filter or contains(@style,'filter')]"))
            {
                string v = e.NamespaceURI == Svg ? Own(e, "filter") : null;
                if (v == null || v.IndexOf('(') < 0 || v.StartsWith("url")) continue;
                string id;
                if (!made.TryGetValue(v, out id))
                {
                    XmlElement f = doc.CreateElement("filter", Svg);
                    foreach (Match m in Regex.Matches(v, @"([a-z-]+)\(((?:[^()]|\([^()]*\))*)\)")) One(f, m.Groups[1].Value, m.Groups[2].Value.Trim(), e);
                    id = null;
                    if (f.HasChildNodes)
                    {
                        id = "pse" + next++;
                        f.SetAttribute("id", id); f.SetAttribute("color-interpolation-filters", "sRGB");
                        f.SetAttribute("x", "-50%"); f.SetAttribute("y", "-50%"); f.SetAttribute("width", "200%"); f.SetAttribute("height", "200%");
                        XmlElement defs = doc.CreateElement("defs", Svg);
                        defs.AppendChild(f); doc.DocumentElement.PrependChild(defs); ids[id] = f;
                    }
                    made[v] = id;
                }
                SetStyle(e, "filter", id == null ? "none" : "url(#" + id + ")"); changed = true;
            }
        }

        void One(XmlElement f, string name, string a, XmlElement e)
        {
            double x = a.Length == 0 ? 1 : Number(a, 1, 1);
            XmlElement s;
            switch (name)
            {
                case "blur": s = Stage(f, "feGaussianBlur", "stdDeviation", Text(a.Length == 0 ? 0 : Unit(a))); break;
                case "saturate": s = Stage(f, "feColorMatrix", "type", "saturate", "values", Text(x)); break;
                case "grayscale": s = Stage(f, "feColorMatrix", "type", "saturate", "values", Text(1 - Math.Min(1, x))); break;
                case "hue-rotate": s = Stage(f, "feColorMatrix", "type", "hueRotate", "values", Text(a.Length == 0 ? 0 : Degrees(a))); break;
                case "sepia":
                    double k = 1 - Math.Min(1, x);
                    double[] m = { 0.393 + 0.607 * k, 0.769 - 0.769 * k, 0.189 - 0.189 * k, 0.349 - 0.349 * k, 0.686 + 0.314 * k, 0.168 - 0.168 * k, 0.272 - 0.272 * k, 0.534 - 0.534 * k, 0.131 + 0.869 * k };
                    StringBuilder b = new StringBuilder();
                    for (int i = 0; i < 9; i++) b.Append(Text(m[i])).Append(i % 3 == 2 ? " 0 0 " : " ");
                    s = Stage(f, "feColorMatrix", "type", "matrix", "values", b + "0 0 0 1 0"); break;
                case "brightness": case "contrast": case "invert": case "opacity":
                    s = Stage(f, "feComponentTransfer");
                    foreach (string c in name == "opacity" ? new string[] { "A" } : new string[] { "R", "G", "B" })
                        if (name == "invert") Stage(s, "feFunc" + c, "type", "table", "tableValues", Text(Math.Min(1, x)) + " " + Text(1 - Math.Min(1, x)));
                        else Stage(s, "feFunc" + c, "type", "linear", "slope", Text(x), "intercept", Text(name == "contrast" ? 0.5 - 0.5 * x : 0));
                    break;
                case "drop-shadow":
                    List<string> far = new List<string>();
                    string color = null;
                    foreach (Match t in Regex.Matches(a, @"[a-zA-Z-]+\((?:[^()]|\([^()]*\))*\)|[^\s]+"))
                        if (Regex.IsMatch(t.Value, @"^[-+.\d]")) far.Add(Text(Unit(t.Value))); else color = t.Value;
                    if (far.Count < 2 || far.Count > 3) return;
                    double alpha = 1;
                    Color ink = Parse(Paints(color ?? "currentColor", e), e, ref alpha);
                    s = Stage(f, "feDropShadow", "dx", far[0], "dy", far[1], "stdDeviation", far.Count > 2 ? far[2] : "0", "flood-color", Write(ink, 1), "flood-opacity", Text(alpha)); break;
            }
        }

        XmlElement Stage(XmlElement up, string name, params string[] set)
        {
            XmlElement e = doc.CreateElement(name, Svg);
            for (int i = 0; i < set.Length; i += 2) e.SetAttribute(set[i], set[i + 1]);
            up.AppendChild(e);
            return e;
        }

        // PowerPoint 不认识 feDropShadow 这种阴影，引用的滤镜不存在时也会把整个图形弄丢
        void Shadows()
        {
            Functions();
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='feDropShadow']"))
            {
                XmlElement before = e.PreviousSibling as XmlElement;
                string from = e.GetAttribute("in"), id = "pse" + next++;
                if (from == "" && before == null) from = "SourceGraphic";
                else if (from == "") { from = before.GetAttribute("result"); if (from == "") before.SetAttribute("result", from = id + "a"); }
                Step(e, "feGaussianBlur", "in", from, "stdDeviation", e.HasAttribute("stdDeviation") ? e.GetAttribute("stdDeviation") : "2");
                Step(e, "feOffset", "dx", e.HasAttribute("dx") ? e.GetAttribute("dx") : "2", "dy", e.HasAttribute("dy") ? e.GetAttribute("dy") : "2", "result", id + "b");
                Step(e, "feFlood", "flood-color", Own(e, "flood-color") ?? "black", "flood-opacity", Own(e, "flood-opacity") ?? "1");
                Step(e, "feComposite", "in2", id + "b", "operator", "in", "result", id + "c");
                XmlElement merge = Step(e, "feMerge", "result", e.HasAttribute("result") ? e.GetAttribute("result") : id + "d");
                foreach (string layer in new string[] { id + "c", from }) ((XmlElement)merge.AppendChild(doc.CreateElement("feMergeNode", Svg))).SetAttribute("in", layer);
                e.ParentNode.RemoveChild(e); changed = true;
            }
            foreach (XmlElement e in doc.SelectNodes("//*[@filter or contains(@style,'filter')]"))
            {
                Match m = Regex.Match(Own(e, "filter") ?? "", "^url\\(\\s*[\"']?#([^\"')]+)");
                if (m.Success && !ids.ContainsKey(m.Groups[1].Value)) { SetStyle(e, "filter", "none"); changed = true; }
            }
        }

        XmlElement Step(XmlElement at, string name, params string[] set)
        {
            XmlElement e = doc.CreateElement(name, Svg);
            for (int i = 0; i < set.Length; i += 2) e.SetAttribute(set[i], set[i + 1]);
            at.ParentNode.InsertBefore(e, at);
            return e;
        }

        // 先画描边、再画文字的写法（给文字加一圈白边，ECharts 常用）。PowerPoint 总是后画描边，会把字盖住，只好去掉这圈边
        void Outlined(XmlElement e)
        {
            string edge = Style(e, "stroke");
            if (edge == null || edge == "none" || !(Style(e, "paint-order") ?? "").Trim().StartsWith("stroke")) return;
            SetStyle(e, "stroke", "none"); changed = true;
        }

        // 文字里看不见的零宽字符会让 PowerPoint 算错字号
        void Invisible()
        {
            foreach (XmlNode n in doc.SelectNodes("//*[local-name()='text']//text()"))
            {
                string v = Regex.Replace(n.Value, "[\u200B\u2060\uFEFF]", "");
                if (v.Length == n.Value.Length) continue;
                n.Value = v; changed = true;
                XmlElement e = n.ParentNode as XmlElement;
                if (v.Trim().Length > 0 || e == null || e.LocalName != "tspan" || e.InnerText.Length > 0) continue;
                if (e.HasAttribute("dy") && !e.HasAttribute("y")) Pass(e, Lift(e)); // 上下标后面常用它回到原来的高度
                e.ParentNode.RemoveChild(e);
            }
        }

        // PowerPoint 只认写在整段文字上的“保留空格”，写在里面的 tspan 上（Origin）或样式里的会被它忽略，“ (V)”前面的空格就没了。
        // 先去掉本来就不显示的空白，再把标记写到整段文字上
        void Spaces(XmlElement text)
        {
            const string xml = "http://www.w3.org/XML/1998/namespace";
            bool all = true, any = false;
            List<XmlNode> runs = new List<XmlNode>();
            foreach (XmlNode n in text.SelectNodes(".//text()")) { runs.Add(n); if (Kept(n.ParentNode)) any = true; else all = false; }
            if (!any || all && text.GetAttribute("space", xml) == "preserve") return;
            XmlNode last = null; // 前一个会合并的空格
            bool blank = true;
            foreach (XmlNode n in runs)
            {
                bool keep = Kept(n.ParentNode);
                StringBuilder s = new StringBuilder();
                foreach (char c in n.Value)
                {
                    bool space = c == ' ' || c == '\t' || c == '\r' || c == '\n';
                    if (!space || keep || !blank) s.Append(space ? ' ' : c);
                    blank = space && !keep;
                }
                n.Value = s.ToString();
                if (n.Value.Length > 0) last = blank ? n : null;
            }
            if (last != null) last.Value = last.Value.Substring(0, last.Value.Length - 1);
            foreach (XmlElement t in text.SelectNodes(".//*")) t.RemoveAttribute("space", xml);
            XmlAttribute a = doc.CreateAttribute("xml", "space", xml);
            a.Value = "preserve"; text.SetAttributeNode(a); changed = true;
        }

        bool Kept(XmlNode at)
        {
            for (XmlElement e = at as XmlElement; e != null; e = e.ParentNode as XmlElement)
            {
                string v = Own(e, "white-space") ?? "", x = e.GetAttribute("space", "http://www.w3.org/XML/1998/namespace");
                if (v != "" && v != "inherit") return v.StartsWith("pre") && v != "pre-line" || v == "break-spaces";
                if (x != "") return x == "preserve";
            }
            return false;
        }

        double Lift(XmlElement e)
        {
            string v = e.GetAttribute("dy").Trim();
            return v.EndsWith("em") ? Number(v, 0) * Size(e) : v.EndsWith("ex") ? Number(v, 0) * Size(e) / 2 : Unit(v);
        }

        // 把上下移动的距离交给后面的字
        void Pass(XmlElement e, double dy)
        {
            for (XmlNode n = e; n != null && n.LocalName != "text"; n = n.ParentNode)
                for (XmlNode m = n.NextSibling; m != null; m = m.NextSibling)
                {
                    XmlElement x = m as XmlElement;
                    if (x != null && x.LocalName == "tspan")
                    {
                        if (!x.HasAttribute("y")) x.SetAttribute("dy", Text(dy + (x.HasAttribute("dy") ? Lift(x) : 0)));
                        return;
                    }
                    if (!(m is XmlText) || m.Value.Trim('\u200B', '\u2060', '\uFEFF').Length == 0) continue;
                    XmlElement t = doc.CreateElement("tspan", Svg);
                    t.SetAttribute("dy", Text(dy));
                    m.ParentNode.ReplaceChild(t, m); t.AppendChild(m);
                    return;
                }
        }

        // 竖排的字，PowerPoint 只认识旧的写法 tb，还会把字母一个个竖着放。没有汉字的，换成横排再转 90 度
        void Vertical(XmlElement text)
        {
            string mode = Style(text, "writing-mode") ?? "";
            if (!mode.StartsWith("vertical") && !mode.StartsWith("sideways-rl") && !mode.StartsWith("tb")) return;
            List<XmlElement> parts = new List<XmlElement>();
            foreach (XmlElement t in text.SelectNodes("descendant-or-self::*")) parts.Add(t);
            bool based = false;
            foreach (XmlElement t in parts)
                foreach (string name in new string[] { "dominant-baseline", "alignment-baseline" })
                {
                    string v = Own(t, name);
                    if (v != null && v != "auto" && v != "baseline" && v != "inherit") based = true;
                }
            bool upright = false;
            foreach (char c in text.InnerText) if (c >= 0x2E80) upright = true;
            if (upright && !mode.StartsWith("sideways"))
            {
                foreach (XmlElement t in parts) foreach (string name in new string[] { "dominant-baseline", "alignment-baseline" }) if (based && Own(t, name) != null) SetStyle(t, name, "auto");
                if (mode == "tb" && !based) return;
                SetStyle(text, "writing-mode", "tb"); changed = true;
                return;
            }
            foreach (XmlElement t in parts)
            {
                string x = t.GetAttribute("x"), y = t.GetAttribute("y"), dx = t.GetAttribute("dx"), dy = t.GetAttribute("dy");
                foreach (string name in new string[] { "x", "y", "dx", "dy" }) t.RemoveAttribute(name);
                if (t == text) { if (x == "") x = "0"; if (y == "") y = "0"; }
                if (y != "") t.SetAttribute("x", y);
                if (x != "") t.SetAttribute("y", Minus(x));
                if (dy != "") t.SetAttribute("dx", dy);
                if (dx != "") t.SetAttribute("dy", Minus(dx));
                if (Own(t, "writing-mode") != null) SetStyle(t, "writing-mode", "lr-tb");
            }
            SetStyle(text, "writing-mode", "lr-tb");
            double[] m = Metrics(Installed(Style(text, "font-family")));
            text.SetAttribute("transform", (text.GetAttribute("transform") + " rotate(90)" + (based ? "" : " translate(0," + Text(Size(text) * (m[0] - m[1]) / 2) + ")")).Trim()); // 没有写明时，字的中间对准 x
            changed = true;
        }

        static string Minus(string list) { return string.Join(" ", Array.ConvertAll<string, string>(list.Split(new char[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries), delegate(string v) { return v[0] == '-' ? v.Substring(1) : "-" + v.TrimStart('+'); })); }

        // dominant-baseline 和 alignment-baseline 规定 y 对准文字的哪个高度（ECharts、D3 常用来垂直居中），
        // PowerPoint 一律当成基线，字会偏高。算出相差的距离，直接移动文字
        void Level(XmlElement text)
        {
            List<XmlElement> parts = new List<XmlElement>();
            foreach (XmlElement t in text.SelectNodes("descendant-or-self::*[local-name()='text' or local-name()='tspan']")) parts.Add(t);
            List<double> drops = parts.ConvertAll<double>(Drop);
            if (drops.TrueForAll(delegate(double d) { return Math.Abs(d) < 1e-6; })) return;
            for (int i = 0; i < parts.Count; i++)
            {
                XmlElement t = parts[i];
                foreach (string name in new string[] { "dominant-baseline", "alignment-baseline" })
                    if (t == text || Own(t, name) != null) { t.RemoveAttribute(name); SetStyle(t, name, "auto"); }
                double own = drops[i] - drops[0];
                if (Math.Abs(own) < 1e-6 || t.InnerText.Length == 0) continue;
                t.SetAttribute("dy", Text(own + (t.HasAttribute("dy") ? Lift(t) : 0)));
                Pass(t, -own);
            }
            if (Math.Abs(drops[0]) > 1e-6) text.SetAttribute("transform", (text.GetAttribute("transform") + " translate(0," + Text(drops[0]) + ")").Trim());
            changed = true;
        }

        double Drop(XmlElement e)
        {
            string v = Own(e, "alignment-baseline");
            if (v == null || v == "auto" || v == "baseline" || v == "inherit") v = Style(e, "dominant-baseline");
            switch (v)
            {
                case "middle": case "central": case "hanging": case "mathematical": case "text-before-edge": case "before-edge": case "text-after-edge": case "after-edge": case "ideographic": break;
                default: return 0;
            }
            string family = Installed(Style(e, "font-family"));
            double size = Size(e);
            double[] m = Metrics(family);
            switch (v)
            {
                case "middle": return size * new Typeface(Family(family), System.Windows.FontStyles.Normal, System.Windows.FontWeights.Normal, System.Windows.FontStretches.Normal).XHeight / 2;
                case "central": return size * (m[0] - m[1]) / 2;
                case "hanging": return size * m[0] * 0.8;
                case "mathematical": return size * m[0] * 0.5;
                case "text-before-edge": case "before-edge": return size * m[0];
                default: return -size * m[1];
            }
        }

        // textLength 规定了一段字的宽度，PowerPoint 不认识，改用字符间距
        void Fitted(XmlElement e)
        {
            double want = Unit(e.GetAttribute("textLength"));
            if (want <= 0 || e.GetAttribute("textLength").EndsWith("%") || e.SelectSingleNode("*") != null) return;
            string s = e.InnerText;
            if (e.GetAttribute("space", "http://www.w3.org/XML/1998/namespace") != "preserve" && !(Style(e, "white-space") ?? "").StartsWith("pre")) s = Regex.Replace(s, "\\s+", " ").Trim();
            if (s.Length < 2) return;
            string gap = Style(e, "letter-spacing") ?? "";
            double size = Size(e), old = gap.EndsWith("em") ? Number(gap, 0) * size : gap == "" || gap == "normal" ? 0 : Unit(gap);
            int face = Face(e);
            double have = Measure(new Piece { Text = s, Family = Installed(Style(e, "font-family")), Size = size, Bold = (face & 1) != 0, Italic = (face & 2) != 0 }) + old * (s.Length - 1);
            double add = (want - have) / (s.Length - 1);
            if (Math.Abs(want - have) < 0.01 * want || Math.Abs(add) > size) return;
            SetStyle(e, "letter-spacing", Text(old + add) + "px"); changed = true;
        }

        // 没有 viewBox 的 symbol 要到引用时才知道大小
        static bool Later(XmlElement e)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement) if (x.LocalName == "symbol") return !x.HasAttribute("viewBox");
            return false;
        }

        static bool Shown(string name)
        {
            switch (name)
            {
                case "fill": case "stroke": case "color": case "stop-color": case "opacity": case "fill-opacity": case "stroke-opacity": case "stop-opacity":
                case "stroke-width": case "stroke-dasharray": case "stroke-dashoffset": case "stroke-linecap": case "stroke-linejoin": case "stroke-miterlimit": case "fill-rule": case "clip-rule":
                case "font-family": case "font-size": case "font-weight": case "font-style": case "text-anchor": case "dominant-baseline": case "letter-spacing": case "display": case "visibility":
                case "clip-path": case "mask": case "marker-start": case "marker-mid": case "marker-end": case "filter": return true;
            }
            return false;
        }

        // 变量、相对字号和新的颜色写法都换成具体的值
        void Values(XmlElement e)
        {
            Dictionary<string, string> set = e.HasAttribute("style") ? Declarations(e.GetAttribute("style")) : new Dictionary<string, string>();
            List<string> names = new List<string>(set.Keys);
            bool any = set.Count > 0 && Regex.IsMatch(e.GetAttribute("style"), @"/\*|(?:^|;)\s*font\s*:", RegexOptions.IgnoreCase); // 注释和 font 简写，上面读取时已经拆开
            string font;
            if (set.TryGetValue("font", out font) && Shorthand(set, Resolve(font, e))) { names = new List<string>(set.Keys); any = true; }
            foreach (string name in names)
            {
                if (!Shown(name)) continue;
                string v = Plainer(name, set[name], e);
                if (v == set[name]) continue;
                if (v == null) set.Remove(name); else set[name] = v;
                any = true;
            }
            if (any)
            {
                StringBuilder b = new StringBuilder();
                foreach (KeyValuePair<string, string> d in set) if (!d.Key.StartsWith("--") || Child(e)) b.Append(d.Key + ":" + d.Value + ";");
                e.SetAttribute("style", b.ToString()); changed = true;
            }
            List<XmlAttribute> list = new List<XmlAttribute>();
            foreach (XmlAttribute a in e.Attributes) if (a.NamespaceURI.Length == 0 && Shown(a.Name)) list.Add(a);
            foreach (XmlAttribute a in list)
            {
                string v = Plainer(a.Name, a.Value, e);
                if (v == a.Value) continue;
                if (v == null) e.RemoveAttribute(a.Name); else a.Value = v;
                changed = true;
            }
            if (clear) { Faint(e, "fill"); Faint(e, "stroke"); }
        }

        // rgba 颜色里的透明度，拆分时会被 PowerPoint 丢掉，要写成单独的不透明度。
        // 不透明度会传给下级，所以下级自己有颜色或不透明度的，也要一并写明
        bool clear; // 图里有 rgba 颜色
        readonly Dictionary<string, Dictionary<XmlElement, double[]>> faint = new Dictionary<string, Dictionary<XmlElement, double[]>> { { "fill", new Dictionary<XmlElement, double[]>() }, { "stroke", new Dictionary<XmlElement, double[]>() } }; // 原来的不透明度，以及颜色本身的

        void Faint(XmlElement e, string name)
        {
            string color = Own(e, name), opacity = Own(e, name + "-opacity");
            if (color == "inherit") color = null;
            if (opacity == "inherit") opacity = null;
            if (color == null && opacity == null) return;
            double[] up = null;
            for (XmlElement x = e.ParentNode as XmlElement; x != null && up == null; x = x.ParentNode as XmlElement) faint[name].TryGetValue(x, out up);
            double old = opacity != null ? Number(opacity, 1) : up != null ? up[0] : Number(Style(e, name + "-opacity"), 1), alpha = color == null && up != null ? up[1] : 1;
            if (color != null && color.StartsWith("rgba")) { Color c = Parse(color, e, ref alpha); color = Write(c, 1); } else color = null;
            if (up == null && color == null) return;
            faint[name][e] = new double[] { old, alpha };
            if (color != null) SetStyle(e, name, color);
            SetStyle(e, name + "-opacity", Text(old * alpha)); changed = true;
        }

        static bool Child(XmlElement e) { return e.HasChildNodes; } // 下级可能还要用到变量

        // 返回 null 表示这一项没有作用
        string Plainer(string name, string v, XmlElement e)
        {
            string old = v;
            if (v.IndexOf("var(") >= 0) { v = Resolve(v, e); if (v == null) return null; }
            switch (name)
            {
                case "fill": case "stroke":
                    v = Paints(v, e);
                    if (v.StartsWith("rgba")) clear = true;
                    return v == "transparent" || Regex.IsMatch(v, @"^rgba?\(.*[,/]\s*0*\.?0+%?\s*\)$") && v.Split(',', '/').Length != 3 ? "none" : v; // 完全透明的颜色，拆分时 PowerPoint 会画成实色
                case "stop-color": case "color":
                    return Paints(v, e);
                case "stroke-dasharray": case "stroke-dashoffset":
                    if (!Regex.IsMatch(v, "[%a-z]") || v == "none" || v == "inherit") return v;
                    double[] port = Port(e);
                    return Regex.Replace(v, "([-+.\\d]+(?:e[-+]?\\d+)?)(%|[a-z]+)", delegate(Match m)
                    {
                        double n = Number(m.Groups[1].Value, 0);
                        return Text(m.Groups[2].Value == "%" ? n / 100 * Math.Sqrt((port[0] * port[0] + port[1] * port[1]) / 2) : m.Groups[2].Value == "em" ? n * Size(e) : Unit(m.Value));
                    });
                case "font-size":
                    if (Regex.IsMatch(v, @"(?:em|rem|ex|ch|%)\s*$|^[a-z]", RegexOptions.IgnoreCase)) return Text(Size(e)) + "px";
                    return v;
                case "font-family":
                    return Usable(v);
            }
            Match calc = Regex.Match(v, @"^calc\(\s*([\d.]+)(px)?\s*\*\s*([\d.]+)(px)?\s*\)$");
            if (calc.Success) return Text(Number(calc.Groups[1].Value, 1) * Number(calc.Groups[3].Value, 1));
            return v == old ? old : v;
        }

        // 展开 var(--名称, 默认值)。没有定义也没有默认值时返回 null
        string Resolve(string v, XmlElement e)
        {
            for (int n = 0; n < 40; n++)
            {
                int i = v.LastIndexOf("var(", StringComparison.Ordinal); // 从最里面的开始
                if (i < 0) return v.Trim();
                int j = Close(v, i + 3);
                if (j < 0) return null;
                string inside = v.Substring(i + 4, j - i - 4), name = inside, other = null;
                int c = inside.IndexOf(',');
                if (c >= 0) { name = inside.Substring(0, c); other = inside.Substring(c + 1).Trim(); }
                string found = Style(e, name.Trim()) ?? other;
                if (found == null) return null;
                v = v.Substring(0, i) + found + v.Substring(j + 1);
                if (v.Length > 20000) return null;
            }
            return null;
        }

        // 与 open 处的左括号配对的右括号
        static int Close(string s, int open)
        {
            for (int i = open, n = 0; i < s.Length; i++) { if (s[i] == '(') n++; else if (s[i] == ')' && --n == 0) return i; }
            return -1;
        }

        static List<string> Arguments(string s)
        {
            List<string> r = new List<string>();
            int from = 0, n = 0;
            for (int i = 0; i <= s.Length; i++)
            {
                if (i == s.Length || (s[i] == ',' && n == 0)) { r.Add(s.Substring(from, i - from).Trim()); from = i + 1; }
                else if (s[i] == '(') n++; else if (s[i] == ')') n--;
            }
            return r;
        }

        // 颜色换成 #rrggbb 或 rgba()；已经是普通写法的原样返回
        string Paints(string v, XmlElement e)
        {
            v = v.Trim();
            if (v.StartsWith("light-dark(") && Close(v, 10) == v.Length - 1) v = Arguments(v.Substring(11, v.Length - 12))[0];
            if (v.Equals("currentColor", StringComparison.OrdinalIgnoreCase))
            {
                string c = Style(e, "color");
                if (c != null && c.IndexOf("var(") >= 0) c = Resolve(c, e);
                return c == null || c.Equals("currentColor", StringComparison.OrdinalIgnoreCase) ? "#000000" : Paints(c, e);
            }
            Match hex = Regex.Match(v, "^#([0-9a-fA-F]{4}|[0-9a-fA-F]{8})$"); // 最后一位或两位是不透明度，PowerPoint 不认识
            if (hex.Success)
            {
                string h = hex.Groups[1].Value;
                if (h.Length == 4) h = string.Concat(h[0], h[0], h[1], h[1]) + string.Concat(h[2], h[2], h[3], h[3]);
                uint n = Convert.ToUInt32(h, 16);
                return Write(Color.FromArgb((int)(n >> 24), (int)(n >> 16 & 255), (int)(n >> 8 & 255)), (n & 255) / 255.0);
            }
            int open = v.IndexOf('(');
            if (open <= 0 || v.StartsWith("url")) return v == "rebeccapurple" ? "#663399" : v;
            string kind = v.Substring(0, open).ToLowerInvariant();
            if ((kind == "rgb" || kind == "rgba") && v.IndexOf(',') >= 0) return v;
            double alpha = 1;
            Color made;
            return Function(v, e, ref alpha, out made) ? Write(made, alpha) : v;
        }

        static string Write(Color c, double alpha)
        {
            return alpha >= 0.9995 ? "#" + (c.ToArgb() & 0xFFFFFF).ToString("X6") : string.Format(CultureInfo.InvariantCulture, "rgba({0},{1},{2},{3:0.####})", c.R, c.G, c.B, alpha);
        }

        // hsl、hwb、color-mix 等颜色函数
        bool Function(string v, XmlElement e, ref double alpha, out Color made)
        {
            made = Color.Black;
            int open = v.IndexOf('('), close = Close(v, Math.Max(0, open));
            if (open <= 0 || close != v.Length - 1) return false;
            string kind = v.Substring(0, open).ToLowerInvariant(), inside = v.Substring(open + 1, close - open - 1);
            if (kind == "color-mix")
            {
                List<string> a = Arguments(inside);
                if (a.Count != 3) return false;
                double[] share = { -1, -1 }, opacity = { 1, 1 };
                Color[] c = new Color[2];
                for (int i = 0; i < 2; i++)
                {
                    Match m = Regex.Match(a[i + 1], @"\s+([\d.]+)%\s*$");
                    if (m.Success) { share[i] = Number(m.Groups[1].Value, 50) / 100; a[i + 1] = a[i + 1].Substring(0, m.Index); }
                    string p = Paints(a[i + 1], e);
                    c[i] = Parse(p, e, ref opacity[i]);
                }
                if (share[0] < 0) share[0] = share[1] < 0 ? 0.5 : 1 - share[1];
                double k = 1 - share[0]; // 透明的一方不影响颜色
                double w0 = (1 - k) * opacity[0], w1 = k * opacity[1];
                alpha = w0 + w1;
                double t = alpha <= 0 ? 0 : w1 / alpha;
                made = Color.FromArgb(Mix(c[0].R, c[1].R, t), Mix(c[0].G, c[1].G, t), Mix(c[0].B, c[1].B, t));
                return true;
            }
            string[] q = inside.Split(new char[] { ',', ' ', '/' }, StringSplitOptions.RemoveEmptyEntries);
            if (q.Length < 3 || q[0] == "from") return false;
            if (q.Length > 3) alpha = Number(q[3], 1, 1);
            switch (kind)
            {
                case "rgb": case "rgba":
                    made = Color.FromArgb(Channel(Number(q[0], 0, 255) / 255), Channel(Number(q[1], 0, 255) / 255), Channel(Number(q[2], 0, 255) / 255));
                    return true;
                case "hsl": case "hsla": case "hwb":
                    double h = Number(q[0], 0) * (q[0].EndsWith("turn") ? 360 : q[0].EndsWith("rad") ? 180 / Math.PI : 1), s = Number(q[1].TrimEnd('%') + "%", 0, 1), l = Number(q[2].TrimEnd('%') + "%", 0, 1);
                    double[] c = new double[3];
                    for (int i = 0; i < 3; i++)
                    {
                        double k = (((new int[] { 0, 8, 4 })[i] + h / 30) % 12 + 12) % 12;
                        c[i] = kind == "hwb" ? (0.5 - 0.5 * Math.Max(-1, Math.Min(k - 3, Math.Min(9 - k, 1)))) * (1 - s - l) + s : l - s * Math.Min(l, 1 - l) * Math.Max(-1, Math.Min(k - 3, Math.Min(9 - k, 1)));
                    }
                    made = Color.FromArgb(Channel(c[0]), Channel(c[1]), Channel(c[2]));
                    return true;
                case "oklch": case "oklab":
                    double li = Number(q[0], 0, 1), x = Number(q[1], 0, 0.4), y = Number(q[2], 0, 0.4);
                    if (kind == "oklch") { double angle = Number(q[2], 0) * Math.PI / 180, chroma = x; x = chroma * Math.Cos(angle); y = chroma * Math.Sin(angle); }
                    double a1 = Math.Pow(li + 0.3963377774 * x + 0.2158037573 * y, 3), a2 = Math.Pow(li - 0.1055613458 * x - 0.0638541728 * y, 3), a3 = Math.Pow(li - 0.0894841775 * x - 1.2914855480 * y, 3);
                    made = Color.FromArgb(Channel(Gamma(4.0767416621 * a1 - 3.3077115913 * a2 + 0.2309699292 * a3)), Channel(Gamma(-1.2684380046 * a1 + 2.6097574011 * a2 - 0.3413193965 * a3)),
                        Channel(Gamma(-0.0041960863 * a1 - 0.7034186147 * a2 + 1.7076147010 * a3)));
                    return true;
            }
            return false;
        }

        static double Gamma(double v) { return v <= 0.0031308 ? 12.92 * v : 1.055 * Math.Pow(v, 1 / 2.4) - 0.055; }

        static int Channel(double v) { return (int)Math.Max(0, Math.Min(255, Math.Round(v * 255))); }

        // font: italic bold 12px/1.2 Arial 拆成单独的几项
        static bool Shorthand(Dictionary<string, string> set, string v)
        {
            Match m = Regex.Match(v ?? "", @"^(.*?)(?:^|\s)([\d.]+(?:px|pt|em|rem|%|mm|cm|in|pc))(?:\s*/\s*([^\s]+))?\s+(.+)$");
            if (!m.Success) return false;
            set.Remove("font");
            set["font-size"] = m.Groups[2].Value;
            if (m.Groups[3].Success) set["line-height"] = m.Groups[3].Value; else set.Remove("line-height");
            set["font-family"] = m.Groups[4].Value;
            set["font-weight"] = set["font-style"] = "normal";
            foreach (string w in m.Groups[1].Value.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                if (w == "italic" || w == "oblique") set["font-style"] = w; else if (w == "bold" || w == "bolder" || w == "lighter" || Regex.IsMatch(w, @"^\d00$")) set["font-weight"] = w;
            return true;
        }

        static double Unit(string s)
        {
            double v = Number(s, 0);
            if (s.EndsWith("pt")) return v * 4 / 3;
            if (s.EndsWith("pc")) return v * 16;
            if (s.EndsWith("mm")) return v * 96 / 25.4;
            if (s.EndsWith("cm")) return v * 96 / 2.54;
            if (s.EndsWith("in")) return v * 96;
            return v;
        }

        // 元素的字号，单位是像素
        double Size(XmlElement e)
        {
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
            {
                string v = Own(x, "font-size");
                if (v != null && v.IndexOf("var(") >= 0) v = Resolve(v, x);
                if (v == null || v == "inherit") { double k = Heading(x); if (k > 0) return k * Above(x); continue; }
                v = v.Trim().ToLowerInvariant();
                if (v.EndsWith("rem")) return Number(v, 1) * 16;
                if (v.EndsWith("em")) return Number(v, 1) * Above(x);
                if (v.EndsWith("ex") || v.EndsWith("ch")) return Number(v, 1) * Above(x) / 2;
                if (v.EndsWith("%")) return Number(v, 1, 1) * Above(x);
                switch (v)
                {
                    case "xx-small": return 9; case "x-small": return 10; case "small": return 13; case "medium": return 16;
                    case "large": return 18; case "x-large": return 24; case "xx-large": return 32;
                    case "smaller": return Above(x) / 1.2; case "larger": return Above(x) * 1.2;
                }
                return Unit(v);
            }
            return 16;
        }

        double Above(XmlElement e) { XmlElement up = e.ParentNode as XmlElement; return up == null ? 16 : Size(up); }

        // switch 只显示第一个条件成立的下级
        void Choose(XmlElement e)
        {
            List<XmlElement> kids = new List<XmlElement>();
            foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) kids.Add((XmlElement)n);
            if (kids.Count == 0) return;
            XmlElement first = null;
            string mine = CultureInfo.CurrentUICulture.TwoLetterISOLanguageName;
            foreach (XmlElement k in kids) if (Speaks(k, mine)) { first = k; break; } // 多语言的图，优先用界面语言的文字
            if (first == null)
                foreach (XmlElement k in kids)
                {
                    if (k.HasAttribute("systemLanguage") && !Speaks(k, "en")) continue;
                    if (k.GetAttribute("requiredExtensions").Length > 0) continue;
                    if (k.LocalName == "foreignObject" && k.NamespaceURI == Svg && !Web(k, true)) continue; // 排不出来的网页内容用备用的图片或文字
                    first = k; break;
                }
            if (first != null) first.RemoveAttribute("systemLanguage"); // 已经选好了，留着的话 PowerPoint 会再按自己的语言判断一次
            foreach (XmlElement k in kids) if (k != first && k.ParentNode == e) e.RemoveChild(k);
            changed = true;
        }

        static bool Speaks(XmlElement e, string language)
        {
            return Regex.IsMatch(e.GetAttribute("systemLanguage"), @"(^|,)\s*" + language + @"\b", RegexOptions.IgnoreCase);
        }

        // 像素风格的小图（例如热图的每一格是一个像素）放大后会变模糊，先按格子放大。
        // 平滑显示的小图也要放大：组合成 SVG 时 PowerPoint 存成 JPEG，太小的图颜色会混在一起
        void Sharp(XmlElement e)
        {
            string mode = Style(e, "image-rendering");
            bool smooth = mode == null || mode == "auto" || mode == "optimizeQuality" || mode == "smooth";
            string text;
            if (smooth && (Data(e, out text) == null || text.Length > 20000)) return;
            Picture(e, delegate(Bitmap from)
            {
                int most = Math.Max(from.Width, from.Height), k = Math.Min(200, (smooth ? 400 : 1600) / most);
                if (k < 2 || smooth && most > 64) return null;
                return smooth ? Cut(from, from.Width * k, from.Height * k, new RectangleF(0, 0, from.Width, from.Height), null, null) : Redone(from, from.Width * k, from.Height * k, 1);
            });
        }

        // PowerPoint 转换后图片的不透明度会丢失，直接算进图片里
        bool Faint(XmlElement e, double alpha)
        {
            return Picture(e, delegate(Bitmap from) { return Redone(from, from.Width, from.Height, (float)alpha); });
        }

        static Bitmap Redone(Bitmap from, int w, int h, float alpha)
        {
            Bitmap to = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(to))
            using (ImageAttributes a = new ImageAttributes())
            {
                a.SetColorMatrix(new ColorMatrix { Matrix33 = alpha });
                g.InterpolationMode = InterpolationMode.NearestNeighbor; g.PixelOffsetMode = PixelOffsetMode.Half; g.CompositingMode = CompositingMode.SourceCopy;
                g.DrawImage(from, new Rectangle(0, 0, w, h), 0, 0, from.Width, from.Height, GraphicsUnit.Pixel, a);
            }
            return to;
        }

        static XmlAttribute Data(XmlElement e, out string text)
        {
            text = null;
            foreach (XmlAttribute a in e.Attributes)
            {
                if (a.LocalName != "href") continue;
                Match m = Regex.Match(a.Value, @"^data:image/(?:png|gif|bmp|jpe?g);base64,", RegexOptions.IgnoreCase);
                if (m.Success) { text = a.Value.Substring(m.Length); return a; }
            }
            return null;
        }

        static byte[] Embedded(XmlElement e)
        {
            string text;
            if (Data(e, out text) == null) return null;
            try { return Convert.FromBase64String(text); } catch (FormatException) { return null; }
        }

        // 换掉元素里内嵌的图片。change 返回 null 表示不用换
        bool Picture(XmlElement e, Func<Bitmap, Bitmap> change)
        {
            string text;
            XmlAttribute a = Data(e, out text);
            if (a == null) return false;
            try
            {
                using (Bitmap from = new Bitmap(new MemoryStream(Convert.FromBase64String(text))))
                using (Bitmap to = change(from))
                {
                    if (to == null) return false;
                    MemoryStream s = new MemoryStream();
                    to.Save(s, ImageFormat.Png);
                    a.Value = "data:image/png;base64," + Convert.ToBase64String(s.ToArray());
                    return changed = true;
                }
            }
            catch (Exception) { return false; } // 不是能读的图片
        }

        // 沿着边线走的每一段：直线或三次曲线的控制点，以及长度表。圆从右边开始
        static List<KeyValuePair<double[], double[]>> Steps(XmlElement e, List<int> starts)
        {
            string path = Edge(e);
            if (e.LocalName == "circle" || e.LocalName == "ellipse")
            {
                Outline o = Shape(e);
                string arc = "a" + Text(o.Width / 2) + " " + Text(o.Height / 2) + " 0 0 1 ";
                path = Outline.Path("M" + Text(o.Left + o.Width) + " " + Text(o.Top + o.Height / 2) + arc + Text(-o.Width / 2) + " " + Text(o.Height / 2) + arc + Text(-o.Width / 2) + " " + Text(-o.Height / 2)
                    + arc + Text(o.Width / 2) + " " + Text(-o.Height / 2) + arc + Text(o.Width / 2) + " " + Text(o.Height / 2) + "z").Data;
            }
            List<KeyValuePair<double[], double[]>> r = new List<KeyValuePair<double[], double[]>>();
            double x = 0, y = 0, sx = 0, sy = 0;
            foreach (Match m in Regex.Matches(path, "([MLCZ])([^MLCZ]*)"))
            {
                double[] v = Outline.Numbers(m.Groups[2].Value), p;
                switch (m.Groups[1].Value)
                {
                    case "M": x = sx = v[0]; y = sy = v[1]; starts.Add(r.Count); continue;
                    case "Z": p = new double[] { x, y, sx, sy }; break;
                    case "L": p = new double[] { x, y, v[0], v[1] }; break;
                    default: p = new double[] { x, y, v[0], v[1], v[2], v[3], v[4], v[5] }; break;
                }
                x = p[p.Length - 2]; y = p[p.Length - 1];
                int n = p.Length == 4 ? 1 : 32;
                double[] far = new double[n + 1], last = { p[0], p[1] };
                for (int i = 1; i <= n; i++) { double[] at = Region.At(p, (double)i / n); far[i] = far[i - 1] + Math.Sqrt((at[0] - last[0]) * (at[0] - last[0]) + (at[1] - last[1]) * (at[1] - last[1])); last = at; }
                if (far[n] > 0) r.Add(new KeyValuePair<double[], double[]>(p, far));
            }
            return r;
        }

        // pathLength 重新规定了一圈的长度（环形图常写成 100），PowerPoint 不认识
        void Measured(XmlElement e)
        {
            double told = Number(e.GetAttribute("pathLength"), 0), real = 0;
            string dash = Style(e, "stroke-dasharray");
            if (told <= 0 || dash == null || dash == "none" || !Drawn(e)) return;
            foreach (KeyValuePair<double[], double[]> s in Steps(e, new List<int>())) real += s.Value[s.Value.Length - 1];
            if (real <= 0) return;
            SetStyle(e, "stroke-dasharray", string.Join(" ", Array.ConvertAll<double, string>(Outline.Numbers(dash), delegate(double v) { return Text(v * real / told); })));
            SetStyle(e, "stroke-dashoffset", Text(Unit(Style(e, "stroke-dashoffset") ?? "0") * real / told));
            e.RemoveAttribute("pathLength"); changed = true;
        }

        // 只有一两段的“虚线”：环形图、进度环和描边动画都这样写。PowerPoint 转换时不看从哪里开始，换成真正的线段。
        // 返回新的线；e 只剩填充，没有填充时去掉
        XmlElement Pieces(XmlElement e)
        {
            string s = Style(e, "stroke-dasharray");
            if (s == null || s == "none" || (Style(e, "stroke") ?? "none") == "none") return null;
            List<double> d = new List<double>(Outline.Numbers(s));
            if (d.Count % 2 == 1) d.AddRange(d.ToArray());
            double sum = 0, longest = 0, whole = 0, offset = Unit(Style(e, "stroke-dashoffset") ?? "0");
            foreach (double v in d) { if (v < 0) return null; sum += v; longest = Math.Max(longest, v); }
            if (sum <= 0 || Edge(e).Length > 20000) return null;
            offset = (offset % sum + sum) % sum;
            List<int> starts = new List<int>();
            List<KeyValuePair<double[], double[]>> steps = Steps(e, starts);
            foreach (KeyValuePair<double[], double[]> x in steps) whole += x.Value[x.Value.Length - 1];
            if (whole <= 0 || whole > (offset > 0 ? 4 : 1.5) * sum && whole > 3 * longest) return null;
            StringBuilder b = new StringBuilder();
            List<string> runs = new List<string>(); // 这条子路径画出来的各段，去掉了开头的 M
            int now = 0; // 正在画第几段，单数是空隙
            double rest = 0;
            bool on = false, first = false; // 上一段还没画完；子路径一开头就在画
            double[] home = null;
            for (int i = 0; i < steps.Count; i++)
            {
                double[] p = steps[i].Key, far = steps[i].Value;
                if (starts.Contains(i)) // 每一条子路径都从头开始
                {
                    now = 0; double skip = offset;
                    while (skip >= d[now] && skip > 0) { skip -= d[now]; now = (now + 1) % d.Count; }
                    rest = d[now] - skip; on = false; first = now % 2 == 0; home = p;
                }
                double from = 0, end = far[far.Length - 1];
                while (from < end - 1e-9 * end)
                {
                    double to = Math.Min(end, from + rest);
                    if (now % 2 == 0 && to > from)
                    {
                        double[] q = Region.Part(p, Portion(far, from), Portion(far, to));
                        StringBuilder t = new StringBuilder(on ? runs[runs.Count - 1] : Text(q[0]) + " " + Text(q[1]));
                        t.Append(q.Length == 4 ? 'L' : 'C');
                        for (int k = 2; k < q.Length; k++) t.Append(Text(q[k])).Append(' ');
                        if (on) runs[runs.Count - 1] = t.ToString(); else runs.Add(t.ToString());
                        on = true;
                    }
                    rest -= to - from; from = to;
                    if (rest <= 1e-9 * end) { now = (now + 1) % d.Count; rest = d[now]; if (now % 2 == 1) on = false; }
                }
                if (i + 1 < steps.Count && !starts.Contains(i + 1)) continue;
                double slack = 1e-6 * whole; // 首尾相接的图形，最后一段和第一段是连着的
                if (on && first && runs.Count > 1 && Math.Abs(p[p.Length - 2] - home[0]) < slack && Math.Abs(p[p.Length - 1] - home[1]) < slack)
                {
                    runs[0] = runs[runs.Count - 1] + runs[0].Substring(runs[0].IndexOfAny(new char[] { 'L', 'C' })); runs.RemoveAt(runs.Count - 1);
                }
                foreach (string t in runs) b.Append('M').Append(t);
                runs.Clear(); on = false;
            }
            changed = true;
            XmlElement line = Redraw(e, b.ToString());
            SetStyle(line, "fill", "none"); SetStyle(line, "stroke-dasharray", "none"); SetStyle(line, "stroke-dashoffset", "0");
            if (b.Length > 0) e.ParentNode.InsertAfter(line, e);
            SetStyle(e, "stroke", "none"); SetStyle(e, "stroke-dasharray", "none");
            return line;
        }

        // 导入的图片里也要先换成线段：PowerPoint 画这种虚线时起点不对
        void Rings()
        {
            HashSet<string> used = new HashSet<string>();
            foreach (XmlAttribute a in doc.SelectNodes("//@*[local-name()='href']")) if (a.Value.StartsWith("#")) used.Add(a.Value.Substring(1));
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='path' or local-name()='rect' or local-name()='circle' or local-name()='ellipse' or local-name()='line' or local-name()='polyline' or local-name()='polygon']")) all.Add(e);
            foreach (XmlElement e in all)
            {
                if (e.NamespaceURI != Svg || e.ParentNode == null || e.SelectSingleNode("*") != null || used.Contains(e.GetAttribute("id"))) continue;
                if ((Style(e, "stroke") ?? "none").StartsWith("url") || Style(e, "marker-start") != null || Style(e, "marker-mid") != null || Style(e, "marker-end") != null) continue;
                XmlElement line = Pieces(e);
                if (line == null) continue;
                foreach (string name in new string[] { "clip-path", "mask" }) if (e.HasAttribute(name)) line.SetAttribute(name, e.GetAttribute(name));
                if (Style(e, "fill") == "none") e.ParentNode.RemoveChild(e); else line.RemoveAttribute("id");
            }
        }

        // 长度走到 at 时，曲线参数是多少
        static double Portion(double[] far, double at)
        {
            int n = far.Length - 1, i = 1;
            while (i < n && far[i] < at) i++;
            double step = far[i] - far[i - 1];
            return Math.Max(0, Math.Min(1, (i - 1 + (step > 0 ? (at - far[i - 1]) / step : 0)) / n));
        }

        // PowerPoint 转换虚线时直接把数值乘 0.75 当作线宽的倍数，没有除以线宽。先换算好，转换后才和原图一样
        void Dashes(XmlElement e)
        {
            string s = Style(e, "stroke-dasharray");
            if (s == null || s == "none") return;
            double[] d = Outline.Numbers(s);
            double sum = 0, weight = Unit(Style(e, "stroke-width") ?? "1");
            foreach (double v in d) sum += v;
            if (sum <= 0) { SetStyle(e, "stroke-dasharray", "none"); changed = true; return; } // 全是 0 的是实线，PowerPoint 却会画成密密的条纹
            if (weight <= 0) return;
            string cap = Style(e, "stroke-linecap");
            double ends = cap == "round" || cap == "square" ? 1 : 0, widest = 0; // 圆头和方头要伸出去半个线宽，PowerPoint 却把它们算在每一段的长度里
            StringBuilder b = new StringBuilder();
            for (int i = 0; i < d.Length * (1 + d.Length % 2); i++) // 个数为单数时重复一遍
            {
                double v = d[i % d.Length] / weight + (i % 2 == 0 ? ends : -ends);
                if (i % 2 == 1) widest = Math.Max(widest, v);
                b.Append(Text(Math.Min(20000, Math.Max(0.01, v) / 0.75))).Append(' '); // 再长就转换不了
            }
            if (cap == "square" && widest <= 0) { SetStyle(e, "stroke-dasharray", "none"); changed = true; return; } // 空隙都被盖住了
            SetStyle(e, "stroke-dasharray", b.ToString().TrimEnd());
            changed = true;
        }
    }
}
