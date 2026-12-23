// 嵌套的组转换后要一层一层取消组合，每一层都要调用一次 PowerPoint，draw.io 的图有几千个组时要等好几分钟。
// 转换前先把组去掉：组上的变换和样式写到里面的每个对象上，画面不变，转换后只有一层。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // 子元素会继承的属性。值为 true 的只对文字有用
        static readonly Dictionary<string, bool> passed = new Dictionary<string, bool>
        {
            { "fill", false }, { "fill-opacity", false }, { "fill-rule", false }, { "stroke", false }, { "stroke-opacity", false }, { "stroke-width", false }, { "stroke-linecap", false }, { "stroke-linejoin", false },
            { "stroke-miterlimit", false }, { "stroke-dasharray", false }, { "stroke-dashoffset", false }, { "marker", false }, { "marker-start", false }, { "marker-mid", false }, { "marker-end", false },
            { "color", false }, { "visibility", false }, { "font", true }, { "font-family", true }, { "font-size", true }, { "font-weight", true }, { "font-style", true }, { "font-variant", true }, { "font-stretch", true },
            { "text-anchor", true }, { "letter-spacing", true }, { "word-spacing", true }, { "text-decoration", true }, { "dominant-baseline", true }, { "direction", true }, { "writing-mode", true }, { "xml:space", true }
        };

        sealed class Passed { public string Value; public bool Css; } // Css：写在 style 里

        HashSet<string> linked;
        long copied; // 展开 use 增加的字数

        void Loosen()
        {
            XmlNodeList all = doc.SelectNodes("//*[local-name()='g' or local-name()='a']");
            if (all.Count < 10) return;
            linked = new HashSet<string>();
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='use']")) { string id = Link(e); if (id != null) linked.Add(id); }
            foreach (XmlElement e in doc.SelectNodes("//*[(local-name()='g' or local-name()='a' or local-name()='text')][@font-size or contains(@style,'font-size')]"))
            {
                string v = Own(e, "font-size"); // 相对上一层的字号先算出来
                if (v != null && v != "inherit" && (v.EndsWith("%") || v.Length > 0 && v.IndexOfAny("0123456789".ToCharArray()) < 0 || v.EndsWith("em") || v.EndsWith("ex") || v.EndsWith("ch"))) SetStyle(e, "font-size", Text(Size(e)) + "px");
            }
            Refill(doc.DocumentElement);
            changed = true;
        }

        void Refill(XmlElement box)
        {
            List<XmlElement> r = new List<XmlElement>();
            Spread(box, Affine.Identity, new Dictionary<string, Passed>(), r);
            foreach (XmlElement e in r) box.AppendChild(e);
        }

        // 把 box 里的对象按先后取出来放进 r。space 和 style 是去掉的那些组留下的
        void Spread(XmlElement box, Affine space, Dictionary<string, Passed> style, List<XmlElement> r)
        {
            for (XmlNode n = box.FirstChild; n != null; n = box.FirstChild)
            {
                box.RemoveChild(n);
                XmlElement e = n as XmlElement;
                if (e == null) continue;
                if (e.NamespaceURI != Svg || Definition(e.LocalName)) { r.Add(e); continue; }
                Affine at = space * Affine.Parse(e.GetAttribute("transform"));
                if (e.LocalName == "g" || e.LocalName == "a")
                {
                    if (Needed(e)) { Pass(e, space, at, style); Refill(e); if (e.HasChildNodes) r.Add(e); continue; }
                    Dictionary<string, Passed> next = style;
                    Dictionary<string, string> css = Declarations(e.GetAttribute("style"));
                    foreach (string name in passed.Keys)
                    {
                        string v = Local(e, css, name);
                        if (v == null || v == "inherit") continue;
                        if (next == style) next = new Dictionary<string, Passed>(style);
                        next[name] = new Passed { Value = v, Css = !e.HasAttribute(name) };
                    }
                    Spread(e, at, next, r);
                    continue;
                }
                if (e.LocalName == "use")
                {
                    XmlElement same = Inline(e);
                    if (same != null) { at = at * Affine.Move(Get(e, "x", 0), Get(e, "y", 0)) * Affine.Parse(same.GetAttribute("transform")); same.RemoveAttribute("transform"); e = same; }
                    else if (!at.Equals(Affine.Identity)) // PowerPoint 转换时忽略 use 自己的变换
                    {
                        XmlElement g = doc.CreateElement("g", Svg);
                        e.RemoveAttribute("transform"); g.AppendChild(e); e = g;
                    }
                }
                Pass(e, space, at, style);
                r.Add(e);
            }
        }

        // ---------- 平移 ----------

        const double Far = 300;

        /// <summary>
        /// PowerPoint 转换时，会把平移量的数字当成它内部的单位（1/12700 磅）又加到坐标里一次。画布的数字很大时（组合出来的 SVG、Origin 的图），
        /// 所有形状会偏零点几磅，宽度接近 0 的竖线甚至会偏好几磅。平移量大时，这里先把它算进坐标，不留给 PowerPoint。
        /// </summary>
        void Bake()
        {
            double most = 0;
            foreach (XmlElement e in doc.SelectNodes("//*[@transform]")) { Affine t = Affine.Parse(e.GetAttribute("transform")); most = Math.Max(most, Math.Max(Math.Abs(t.E), Math.Abs(t.F))); }
            if (most < Far) return;
            Bake(doc.DocumentElement, 0, 0);
            changed = true;
        }

        void Bake(XmlElement box, double dx, double dy)
        {
            foreach (XmlNode n in box.ChildNodes)
            {
                XmlElement e = n as XmlElement;
                if (e == null || e.NamespaceURI != Svg || Definition(e.LocalName)) continue;
                Affine at = Affine.Move(dx, dy) * Affine.Parse(e.GetAttribute("transform"));
                bool only = at.A == 1 && at.B == 0 && at.C == 0 && at.D == 1, group = e.LocalName == "g" || e.LocalName == "a";
                if (only) foreach (string name in new string[] { "clip-path", "mask", "filter", "fill", "stroke", "marker-start", "marker-mid", "marker-end" }) // 这些内容的坐标跟着平移走
                {
                    string v = group ? Own(e, name) : Style(e, name) ?? Own(e, name);
                    if (v != null && v.Contains("url(")) only = false;
                }
                if (only && group) foreach (XmlNode c in e.ChildNodes) if (c.LocalName == "use") only = false; // PowerPoint 忽略 use 自己的变换，只能写在外面的组上
                if (only && (group || Moved(e, at.E, at.F))) e.RemoveAttribute("transform");
                else if (dx != 0 || dy != 0) e.SetAttribute("transform", at.ToString());
                if (group) Bake(e, only ? at.E : 0, only ? at.F : 0);
            }
        }

        // 把平移写进形状的坐标。不是普通数字（例如带单位）时返回 false
        static bool Moved(XmlElement e, double dx, double dy)
        {
            string[] x, y;
            switch (e.LocalName)
            {
                case "path":
                    e.SetAttribute("d", Pairs(Outline.Path(e.GetAttribute("d")).Data, dx, dy)); return true;
                case "polyline": case "polygon":
                    e.SetAttribute("points", Pairs(e.GetAttribute("points"), dx, dy)); return true;
                case "line": x = new string[] { "x1", "x2" }; y = new string[] { "y1", "y2" }; break;
                case "rect": case "image": x = new string[] { "x" }; y = new string[] { "y" }; break;
                case "circle": case "ellipse": x = new string[] { "cx" }; y = new string[] { "cy" }; break;
                default: return false;
            }
            double v;
            foreach (string[] side in new string[][] { x, y }) foreach (string name in side)
                if (e.HasAttribute(name) && !double.TryParse(e.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return false;
            foreach (string name in x) e.SetAttribute(name, Text(Get(e, name, 0) + dx));
            foreach (string name in y) e.SetAttribute(name, Text(Get(e, name, 0) + dy));
            return true;
        }

        static string Pairs(string s, double dx, double dy)
        {
            int i = 0;
            return Regex.Replace(s, @"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", delegate(Match m) { return " " + Text(double.Parse(m.Value, CultureInfo.InvariantCulture) + (i++ % 2 == 0 ? dx : dy)); });
        }

        // 这些组本身有效果，不能去掉
        bool Needed(XmlElement g)
        {
            string mask = Own(g, "mask"), filter = Own(g, "filter");
            if (mask != null && mask != "none" || filter != null && filter != "none" || Own(g, "display") == "none" || Number(Own(g, "opacity"), 1) < 1 || linked.Contains(g.GetAttribute("id"))) return true;
            foreach (string name in new string[] { "letter-spacing", "word-spacing", "stroke-width" }) { string v = Own(g, name); if (v != null && (v.EndsWith("em") || v.EndsWith("%"))) return true; }
            return false;
        }

        void Pass(XmlElement e, Affine space, Affine at, Dictionary<string, Passed> style)
        {
            if (at.Equals(Affine.Identity)) e.RemoveAttribute("transform");
            else if (!space.Equals(Affine.Identity) || !e.HasAttribute("transform")) e.SetAttribute("transform", at.ToString());
            bool words = e.LocalName == "text" || e.LocalName == "g" || e.LocalName == "a" || e.LocalName == "switch";
            if (style.Count == 0) return;
            Dictionary<string, string> css = Declarations(e.GetAttribute("style"));
            foreach (KeyValuePair<string, Passed> s in style)
            {
                if (passed[s.Key] && !words) continue;
                string own = Local(e, css, s.Key);
                if (own != null && own != "inherit") continue;
                if (own == null && !s.Value.Css) { if (s.Key == "xml:space") e.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", s.Value.Value); else e.SetAttribute(s.Key, s.Value.Value); }
                else SetStyle(e, s.Key, s.Value.Value);
            }
        }

        // 样式表已经写到元素上，只看它自己的 style 和属性就行
        static string Local(XmlElement e, Dictionary<string, string> css, string name)
        {
            string v;
            return css.TryGetValue(name, out v) ? v : e.HasAttribute(name) ? e.GetAttribute(name) : null;
        }

        // 引用的是单个形状时，换成形状本身
        XmlElement Inline(XmlElement use)
        {
            string id = Link(use);
            XmlElement target;
            if (id == null || !ids.TryGetValue(id, out target) || !Drawn(target) || target.HasChildNodes && target.SelectSingleNode("*[local-name()!='title' and local-name()!='desc']") != null) return null;
            copied += target.OuterXml.Length;
            if (copied > 8000000) return null;
            XmlElement r = (XmlElement)target.CloneNode(true);
            r.RemoveAttribute("id");
            Dictionary<string, Passed> style = new Dictionary<string, Passed>();
            foreach (string name in passed.Keys) { string v = Own(use, name); if (v != null && v != "inherit") style[name] = new Passed { Value = v, Css = !use.HasAttribute(name) }; }
            string t = r.GetAttribute("transform");
            Pass(r, Affine.Identity, Affine.Parse(t), style);
            foreach (string name in new string[] { "opacity", "clip-path", "mask", "filter" }) { string v = Own(use, name); if (v != null && Own(r, name) == null) SetStyle(r, name, v); }
            return r;
        }
    }
}
