// 有的图给每个字母单独指定位置（从 PDF 转来的图常见），或者一个字母就是一段文字。
// PowerPoint 会把它拆成很多个文本框，字距也不对。转换前换成正常排版的一行字，位置上的差别用字符间距补上。
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        sealed class Glyph
        {
            public string Text, Family, Look; // Look：颜色等样式，相同的才能写在一起
            public double X, Y, Size, Wide, After; // Wide：字的宽度；After：后面要加的间距
            public int Face;
            public bool Loose; // 不在任何一段里面，是源代码里的换行和缩进
            public bool Blank { get { return Text.Length == 1 && (char.IsWhiteSpace(Text[0]) || Text[0] == '\u00A0'); } }
            public Glyph Copy(string text) { Glyph g = (Glyph)MemberwiseClone(); g.Text = text; return g; }
        }

        // 一层元素上写的位置。From：它的第一个字是第几个
        sealed class Places { public double[] X, Y, Dx, Dy; public int From; }

        static readonly string[] Written = { "fill", "fill-opacity", "stroke", "stroke-width", "stroke-opacity", "stroke-linejoin", "visibility" };

        void Unite()
        {
            List<XmlElement> all = new List<XmlElement>();
            foreach (XmlElement t in doc.SelectNodes("//*[local-name()='text']")) if (t.NamespaceURI == Svg && !Inner(t)) all.Add(t);
            for (int i = 0, j; i < all.Count; i = j)
            {
                j = i + 1;
                List<Glyph> g = null;
                try
                {
                    if (Single(all[i])) // 一个字母就是一段文字，把挨着的都放在一起看
                    {
                        while (j < all.Count && (Single(all[j]) || all[j].InnerText.Trim().Length == 0) && Next(all[j - 1]) == all[j] && Twins(all[i], all[j])) j++;
                        if (j - i < 2) continue;
                    }
                    else if (!Scattered(all[i])) continue;
                    g = new List<Glyph>();
                    for (int k = i; k < j && g != null; k++) g = Lay(all[k], g);
                }
                catch (FormatException) { g = null; }
                if (g == null || g.Count < 2 || g.Count > 5000) continue;
                List<List<Glyph>> lines = Rows(j - i == 1 && Free(all[i]) ? Sorted(g) : g);
                if (j - i > 1 && lines.Count == j - i) continue; // 本来就是分开的
                foreach (List<Glyph> line in lines) all[i].ParentNode.InsertBefore(Typed(all[i], line), all[i]);
                for (int k = i; k < j; k++) all[k].ParentNode.RemoveChild(all[k]);
                changed = true;
            }
        }

        static bool Inner(XmlElement e)
        {
            for (XmlElement x = e.ParentNode as XmlElement; x != null; x = x.ParentNode as XmlElement) if (Definition(x.LocalName)) return true;
            return false;
        }

        static XmlElement Next(XmlNode e)
        {
            for (XmlNode n = e.NextSibling; n != null; n = n.NextSibling) if (n is XmlElement) return (XmlElement)n;
            return null;
        }

        static bool Single(XmlElement t)
        {
            string s = t.InnerText.Trim();
            return (s.Length == 1 || s.Length == 2 && char.IsSurrogatePair(s, 0)) && t.SelectSingleNode(".//*[local-name()!='tspan']") == null;
        }

        // 除了位置，写法完全一样
        static bool Twins(XmlElement a, XmlElement b)
        {
            foreach (string name in new string[] { "transform", "clip-path", "mask", "filter", "opacity" }) if (a.GetAttribute(name) != b.GetAttribute(name)) return false;
            string x = a.GetAttribute("style"), y = b.GetAttribute("style");
            return x == y || x.IndexOf("url(", StringComparison.Ordinal) < 0 && y.IndexOf("url(", StringComparison.Ordinal) < 0 && x.IndexOf("opacity", StringComparison.Ordinal) < 0 && y.IndexOf("opacity", StringComparison.Ordinal) < 0;
        }

        bool Scattered(XmlElement t)
        {
            int own = 0;
            bool list = false;
            foreach (XmlElement e in t.SelectNodes("descendant-or-self::*"))
            {
                if (e.LocalName != "text" && e.LocalName != "tspan") return false;
                string turn = e.GetAttribute("rotate").Trim();
                if (turn.Length > 0 && turn != "0") return false;
                string anchor = Own(e, "text-anchor");
                if (anchor != null && anchor != "start" && anchor != "inherit") return false;
                foreach (string name in new string[] { "x", "y", "dx", "dy" })
                {
                    string v = e.GetAttribute(name).Trim();
                    if (v.IndexOfAny(new char[] { ' ', ',', '\n', '\t' }) > 0) list = true;
                }
                if (e != t && e.HasAttribute("x") && e.InnerText.Trim().Length <= 2 && e.InnerText.Trim().Length > 0) own++;
            }
            if (!list && own < 3) return false;
            string up = Style(t, "text-anchor") ?? "start", mode = Style(t, "writing-mode") ?? "lr", way = Style(t, "direction") ?? "ltr";
            return up == "start" && !mode.StartsWith("t") && !mode.StartsWith("v") && way != "rtl";
        }

        static double[] Where(XmlElement e, string name)
        {
            string v = e.GetAttribute(name).Trim();
            if (v.Length == 0) return new double[0];
            if (Regex.IsMatch(v, "[a-df-zA-DF-Z%]")) { if (v.IndexOf(' ') < 0 && !v.EndsWith("%") && !v.EndsWith("em") && !v.EndsWith("ex")) return new double[] { Unit(v) }; throw new FormatException(); }
            return Outline.Numbers(v);
        }

        // 算出每个字的位置
        List<Glyph> Lay(XmlElement text, List<Glyph> to)
        {
            double x = 0, y = 0;
            int count = 0;
            bool blank = true;
            int had = to.Count;
            Lay(text, new List<Places>(), text.GetAttribute("space", "http://www.w3.org/XML/1998/namespace") == "preserve", to, ref x, ref y, ref count, ref blank);
            return to.Count > had ? to : null;
        }

        void Lay(XmlElement e, List<Places> up, bool keep, List<Glyph> to, ref double x, ref double y, ref int count, ref bool blank)
        {
            up = new List<Places>(up);
            up.Insert(0, new Places { X = Where(e, "x"), Y = Where(e, "y"), Dx = Where(e, "dx"), Dy = Where(e, "dy"), From = count });
            Glyph look = null;
            double gap = 0;
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                if (c != null) { if (!Definition(c.LocalName) && Own(c, "display") != "none") Lay(c, up, keep, to, ref x, ref y, ref count, ref blank); continue; }
                if (n.Value == null || n is XmlComment) continue;
                if (look == null)
                {
                    look = new Glyph { Family = Installed(Style(e, "font-family")), Size = Size(e), Face = Face(e) };
                    StringBuilder b = new StringBuilder();
                    foreach (string name in Written) { string v = Style(e, name); if (v != null) b.Append(name + ":" + v + ";"); }
                    look.Look = b.ToString();
                    string space = Style(e, "letter-spacing") ?? "normal";
                    gap = space == "normal" ? 0 : space.EndsWith("em") ? Number(space, 0) * look.Size : Unit(space);
                }
                for (int i = 0; i < n.Value.Length; i++)
                {
                    string s = char.IsSurrogatePair(n.Value, i) ? n.Value.Substring(i++, 2) : n.Value.Substring(i, 1);
                    bool white = s == " " || s == "\t" || s == "\r" || s == "\n";
                    if (white) { if (!keep && blank) continue; s = " "; }
                    blank = white;
                    double v;
                    if (At(up, count, 0, out v)) x = v;
                    if (At(up, count, 1, out v)) y = v;
                    if (At(up, count, 2, out v)) x += v;
                    if (At(up, count, 3, out v)) y += v;
                    count++;
                    bool tail = s == "\uFE0F" || s == "\uFE0E" || s == "\u200D" || s == "\u20E3"; // 表情符号的一部分，跟着前一个字
                    if (to.Count > 0 && (tail || to[to.Count - 1].Text.EndsWith("\u200D", StringComparison.Ordinal))) { Glyph last = to[to.Count - 1]; last.Text += s; if (s == "\uFE0F") last.Wide = Pictured(last); continue; }
                    Glyph g = look.Copy(s);
                    g.Loose = e.LocalName == "text";
                    g.X = x; g.Y = y; g.Wide = s[0] >= 0xD83C && s[0] <= 0xD83E || Emoji.IndexOf(s[0]) >= 0 ? Pictured(g) : Advance(g.Family, g.Face, s) * g.Size;
                    to.Add(g);
                    x += g.Wide + gap;
                }
            }
        }

        // 不加变体符也是彩色的
        const string Emoji = "\u231A\u231B\u23E9\u23EA\u23EB\u23EC\u23F0\u23F3\u25FD\u25FE\u2614\u2615\u2648\u2649\u264A\u264B\u264C\u264D\u264E\u264F\u2650\u2651\u2652\u2653\u267F\u2693\u26A1\u26AA\u26AB\u26BD\u26BE\u26C4\u26C5\u26CE\u26D4\u26EA\u26F2\u26F3\u26F5\u26FA\u26FD\u2705\u270A\u270B\u2728\u274C\u274E\u2753\u2754\u2755\u2757\u2795\u2796\u2797\u27B0\u27BF\u2B1B\u2B1C\u2B50\u2B55";

        // 表情符号的宽度。别的字体里没有，PowerPoint 显示时会换成这个字体
        static double Pictured(Glyph g) { return Advance("Segoe UI Emoji", 0, g.Text) * g.Size; }

        // 最里面一层写了位置的说了算
        static bool At(List<Places> up, int count, int which, out double v)
        {
            foreach (Places p in up)
            {
                double[] a = which == 0 ? p.X : which == 1 ? p.Y : which == 2 ? p.Dx : p.Dy;
                if (count - p.From >= a.Length) continue;
                v = a[count - p.From];
                return true;
            }
            v = 0;
            return false;
        }

        // 每一段都写了自己的位置，先后就没有意义（Matplotlib 的公式按字体分组写）
        static bool Free(XmlElement t)
        {
            int parts = 0;
            foreach (XmlNode n in t.ChildNodes)
            {
                XmlElement e = n as XmlElement;
                if (e == null) { if (n.Value != null && n.Value.Trim().Length > 0) return false; continue; }
                if (e.LocalName != "tspan" || !e.HasAttribute("x") || !e.HasAttribute("y") || e.SelectSingleNode("*") != null) return false;
                parts++;
            }
            return parts > 1;
        }

        static List<Glyph> Sorted(List<Glyph> all)
        {
            // 段和段之间的空白不算；大的字决定有几行
            List<Glyph> r = all.FindAll(delegate(Glyph g) { return !(g.Blank && g.Loose); }), main = new List<Glyph>();
            if (r.Count < 2) return all;
            double most = 0;
            foreach (Glyph g in r) most = Math.Max(most, g.Size);
            foreach (Glyph g in r) if (g.Size > 0.8 * most && !main.Exists(delegate(Glyph m) { return Math.Abs(m.Y - g.Y) < 0.5 * most; })) main.Add(g);
            Dictionary<Glyph, int> line = new Dictionary<Glyph, int>(), order = new Dictionary<Glyph, int>();
            foreach (Glyph g in r)
            {
                int best = 0;
                for (int i = 1; i < main.Count; i++) if (Math.Abs(main[i].Y - g.Y) < Math.Abs(main[best].Y - g.Y)) best = i;
                line.Add(g, best); order.Add(g, order.Count);
            }
            r.Sort(delegate(Glyph a, Glyph b) { return line[a] != line[b] ? line[a].CompareTo(line[b]) : a.X != b.X ? a.X.CompareTo(b.X) : order[a].CompareTo(order[b]); });
            return r;
        }

        // 分成一行一行，连同上下标
        static List<List<Glyph>> Rows(List<Glyph> all)
        {
            List<List<Glyph>> r = new List<List<Glyph>>();
            List<Glyph> now = null;
            Glyph main = null; // 这一行里最大的字
            foreach (Glyph g in all)
            {
                Glyph a = now == null || now.Count == 0 ? null : now[now.Count - 1];
                if (a != null)
                {
                    double size = Math.Max(main.Size, g.Size), gap = (g.X - a.X - a.Wide) / size, up = Math.Abs(g.Y - main.Y) / size;
                    bool level = up < 0.02 || up < 0.7 && Math.Abs(g.Y - a.Y) / size < 0.9 && (g.Size < 0.9 * main.Size || a.Size < 0.9 * main.Size || g.Blank);
                    if (level && gap > -0.45 && gap < (a.Blank || g.Blank ? 1.6 : 0.8)) { now.Add(g); if (g.Size > 1.1 * main.Size && !g.Blank) main = g; continue; }
                }
                if (g.Blank) { if (now != null && now.Count > 0) now.Add(g); now = null; continue; } // 行首的空格不要
                r.Add(now = new List<Glyph>()); now.Add(g); main = g;
            }
            foreach (List<Glyph> line in r) while (line.Count > 1 && line[line.Count - 1].Blank) line.RemoveAt(line.Count - 1);
            return r;
        }

        XmlElement Typed(XmlElement from, List<Glyph> line)
        {
            Gaps(line);
            XmlElement t = (XmlElement)from.CloneNode(false);
            foreach (string name in new string[] { "x", "y", "dx", "dy", "rotate", "textLength", "lengthAdjust" }) t.RemoveAttribute(name);
            Keep(t, "preserve");
            t.SetAttribute("x", Text(line[0].X)); t.SetAttribute("y", Text(line[0].Y));
            foreach (string name in new string[] { "letter-spacing", "word-spacing" }) if (Style(from, name) != null) SetStyle(t, name, "0");
            double level = line[0].Y;
            for (int i = 0, j; i < line.Count; i = j)
            {
                Glyph g = line[i];
                StringBuilder b = new StringBuilder(g.Text);
                for (j = i + 1; j < line.Count && line[j].Look == g.Look && line[j].Family == g.Family && line[j].Face == g.Face && line[j].Size == g.Size && Math.Abs(line[j].After - g.After) < 1e-6 && Math.Abs(line[j].Y - g.Y) < 0.02 * g.Size; j++) b.Append(line[j].Text);
                XmlElement p = doc.CreateElement("tspan", Svg);
                if (Math.Abs(g.Y - level) > 0.02 * g.Size) { p.SetAttribute("dy", Text(g.Y - level)); level = g.Y; }
                p.SetAttribute("style", g.Look + "font-family:'" + g.Family.Replace("'", "") + "';font-size:" + Text(g.Size) + "px;font-weight:" + ((g.Face & 1) != 0 ? "bold" : "normal") + ";font-style:" + ((g.Face & 2) != 0 ? "italic" : "normal")
                    + ((g.Face & 12) != 0 ? ";text-decoration:" + ((g.Face & 4) != 0 ? "underline" : "") + ((g.Face & 8) != 0 ? " line-through" : "") : "") + (Math.Abs(g.After) > 0.004 * g.Size ? ";letter-spacing:" + Text(g.After) + "px" : ""));
                p.InnerText = b.ToString();
                t.AppendChild(p);
            }
            return t;
        }

        // 有的图用一串很窄的空白凑出一个空格
        static void Blanks(List<Glyph> line)
        {
            for (int i = line.Count - 2, j; i > 0; i = j - 1)
            {
                for (j = i; j > 0 && line[j].Blank; ) j--;
                if (j == i) continue;
                Glyph s = line[j + 1];
                double wide = line[i + 1].X - s.X, one = Advance(s.Family, s.Face, " ") * s.Size;
                int n = Math.Max(1, Math.Min(i - j, (int)Math.Round(wide / one)));
                line.RemoveRange(j + 1, i - j);
                for (int k = 0; k < n; k++) { Glyph g = s.Copy(" "); g.X = s.X + wide * k / n; g.Wide = one; line.Insert(j + 1 + k, g); }
            }
        }

        // 每个字后面要加多少间距。尽量整段用同一个值，偏差不超过 loose 就不分开
        void Gaps(List<Glyph> line)
        {
            Blanks(line);
            // 字和字之间空出一块，却没有空格：补上
            List<double> all = new List<double>();
            for (int i = 0; i + 1 < line.Count; i++) all.Add((line[i + 1].X - line[i].X - line[i].Wide) / line[i].Size);
            all.Sort();
            double usual = all.Count == 0 ? 0 : all[all.Count / 2];
            for (int i = line.Count - 2; i >= 0; i--)
            {
                Glyph a = line[i], b = line[i + 1];
                double gap = b.X - a.X - a.Wide, wide = Advance(a.Family, a.Face, " ") * a.Size;
                if (a.Blank || b.Blank || a.Text[0] >= 0x2E80 && b.Text[0] >= 0x2E80 || line.Count < 3 || gap < (Math.Max(0, usual) + 0.6 * wide / a.Size) * a.Size) continue;
                Glyph s = a.Copy(" ");
                s.X = a.X + a.Wide; s.Wide = wide; s.After = 0;
                line.Insert(i + 1, s);
            }
            double loose = 0.05;
            foreach (Glyph g in line) if (replaced.Contains(g.Family)) loose = 0.15;
            for (int i = 0, j; i + 1 < line.Count; i = j)
            {
                double size = line[i].Size, best = 0;
                j = i + 1;
                for (int end = line.Count - 1; end > i; end = end - i > 40 ? end - 10 : end - 1) // 从最长的一段开始试
                {
                    double have = 0;
                    for (int k = i; k < end; k++) have += line[k].Wide;
                    double need = line[end].X - line[i].X - have, off = 0, at = line[i].X, s = need / (end - i);
                    if (Math.Abs(need) < loose * size) s = 0;
                    for (int k = i; k < end; k++) { at += line[k].Wide + s; off = Math.Max(off, Math.Abs(at - line[k + 1].X)); }
                    if (off > loose * size && end > i + 1) continue;
                    best = s; j = end;
                    break;
                }
                for (int k = i; k < j; k++) line[k].After = best;
            }
            if (line.Count > 1) line[line.Count - 1].After = line[line.Count - 2].Size == line[line.Count - 1].Size ? line[line.Count - 2].After : 0;
        }
    }
}
