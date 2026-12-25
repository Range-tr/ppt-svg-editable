// 从 PDF 转来的图里，字体用的是内部的名字，例如 ABCDEF+TimesNewRomanPS-BoldMT，PowerPoint 不认识，会换成默认字体。
// 这里找出它对应的已安装字体；没有安装的，换成样子和宽度最接近的常见字体。
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Media;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // 字母宽度相同或者非常接近的字体，左边是去掉空格和标点以后的开头
        static readonly string[,] Akin =
        {
            { "helvetica", "Arial" }, { "nimbussan", "Arial" }, { "liberationsansnarrow", "Arial Narrow" }, { "liberationsans", "Arial" }, { "arimo", "Arial" }, { "texgyreheros", "Arial" }, { "qhv", "Arial" }, { "freesans", "Arial" }, { "arial", "Arial" }, { "phv", "Arial" }, { "uhv", "Arial" },
            { "timesnewroman", "Times New Roman" }, { "times", "Times New Roman" }, { "nimbusrom", "Times New Roman" }, { "liberationserif", "Times New Roman" }, { "tinos", "Times New Roman" }, { "texgyretermes", "Times New Roman" }, { "freeserif", "Times New Roman" }, { "stix", "Times New Roman" }, { "newtx", "Times New Roman" }, { "xits", "Times New Roman" }, { "ptm", "Times New Roman" }, { "utm", "Times New Roman" }, { "qtm", "Times New Roman" }, { "cmr", "Times New Roman" }, { "cmb", "Times New Roman" }, { "cmmi", "Times New Roman" }, { "cmti", "Times New Roman" }, { "sfrm", "Times New Roman" }, { "lmroman", "Times New Roman" }, { "latinmodernroman", "Times New Roman" }, { "computermodern", "Times New Roman" }, { "cmuserif", "Times New Roman" },
            { "courier", "Courier New" }, { "nimbusmon", "Courier New" }, { "liberationmono", "Courier New" }, { "cousine", "Courier New" }, { "texgyrecursor", "Courier New" }, { "freemono", "Courier New" }, { "cmtt", "Courier New" }, { "lmmono", "Courier New" },
            { "dejavusansmono", "Consolas" }, { "menlo", "Consolas" }, { "sfmono", "Consolas" }, { "dejavusans", "Verdana" }, { "bitstreamverasans", "Verdana" }, { "lucidagrande", "Lucida Sans Unicode" },
            { "carlito", "Calibri" }, { "caladea", "Cambria" }, { "gelasio", "Georgia" }, { "newcenturyschlbk", "Century Schoolbook" }, { "c059", "Century Schoolbook" }, { "texgyreschola", "Century Schoolbook" }, { "palatino", "Palatino Linotype" }, { "urwpalladio", "Palatino Linotype" }, { "p052", "Palatino Linotype" }, { "texgyrepagella", "Palatino Linotype" },
            { "avantgarde", "Century Gothic" }, { "urwgothic", "Century Gothic" }, { "texgyreadventor", "Century Gothic" }, { "standardsymbols", "Symbol" }, { "symbol", "Symbol" },
            { "pingfang", "Microsoft YaHei" }, { "heiti", "Microsoft YaHei" }, { "stheiti", "Microsoft YaHei" }, { "hiraginosansgb", "Microsoft YaHei" }, { "sourcehansans", "Microsoft YaHei" }, { "notosanscjk", "Microsoft YaHei" }, { "notosanssc", "Microsoft YaHei" }, { "wenquanyi", "Microsoft YaHei" },
            { "songti", "SimSun" }, { "stsong", "SimSun" }, { "sourcehanserif", "SimSun" }, { "notoserifcjk", "SimSun" }, { "notoserifsc", "SimSun" }, { "fandolsong", "SimSun" }, { "fandolhei", "SimHei" }, { "fandolkai", "KaiTi" }
        };

        // 名字末尾表示粗细、倾斜和厂家的部分
        const string Endings = "Regular|Regu|Normal|Book|Roman|Medium|Medi|Light|ExtraLight|UltraLight|Thin|SemiBold|Semibold|DemiBold|Demibold|Demi|ExtraBold|UltraBold|Bold|Black|Heavy|Italic|Ital|Oblique|Obli|Slanted|It|PSMT|PS|MT|LT|Std|Pro|OT|Condensed|Narrow|W[1-9]|GB2312|VF|Variable";
        static readonly Regex Tail = new Regex(@"^(.+?)(?:[-_ ,.]+((?i:" + Endings + @")|\d+)|(?<=[a-z\d])(" + Endings + @")|(PSMT|PS|MT))$");

        static Dictionary<string, string> fonts; // 归一化的名字 → 安装的字体

        static string Bare(string s)
        {
            StringBuilder b = new StringBuilder();
            foreach (char c in s) if (char.IsLetterOrDigit(c)) b.Append(char.ToLowerInvariant(c));
            return b.ToString();
        }

        static Dictionary<string, string> Fonts()
        {
            if (fonts != null) return fonts;
            Dictionary<string, string> r = new Dictionary<string, string>();
            using (System.Drawing.Text.InstalledFontCollection all = new System.Drawing.Text.InstalledFontCollection())
                foreach (System.Drawing.FontFamily f in all.Families)
                {
                    string name = f.GetName(0x0409);
                    r[Bare(name)] = name;
                    if (Bare(f.Name).Length > 0 && !r.ContainsKey(Bare(f.Name))) r[Bare(f.Name)] = f.Name;
                }
            return fonts = r;
        }

        /// <summary>找出内部名字对应的已安装字体。找不到时返回 null。look：1 粗体，2 斜体。near：换成了别的字体。</summary>
        static string Named(string name, out int look, out bool near)
        {
            string n = Regex.Replace(name, @"^[A-Z]{6}\+", ""), found;
            look = 0; near = false;
            Dictionary<string, string> all = Fonts();
            for (int i = 0; i < 6; i++)
            {
                string bare = Bare(n);
                if (bare.Length == 0) return null;
                if (all.TryGetValue(bare, out found)) return found;
                Match m = Tail.Match(n);
                if (!m.Success) break;
                string kind = (m.Groups[2].Value + m.Groups[3].Value).ToLowerInvariant();
                if (kind.Contains("bold") || kind == "demi" || kind == "medi" || kind == "black" || kind == "heavy" || kind == "w6" || kind == "w7" || kind == "w8") look |= 1;
                if (kind.StartsWith("ital") || kind.StartsWith("obli") || kind == "it" || kind == "slanted") look |= 2;
                n = m.Groups[1].Value;
            }
            string start = Bare(Regex.Replace(name, @"^[A-Z]{6}\+", ""));
            for (int i = 0; i < Akin.GetLength(0); i++)
                if (start.StartsWith(Akin[i, 0]) && all.TryGetValue(Bare(Akin[i, 1]), out found))
                {
                    if (start.StartsWith("cmb")) look |= 1;
                    if (start.StartsWith("cmmi") || start.StartsWith("cmti")) look |= 2;
                    near = true;
                    return found;
                }
            return null;
        }

        static bool Has(string font)
        {
            string f;
            return font.Length > 0 && (Fonts().TryGetValue(Bare(font), out f) || Regex.IsMatch(font, "^(serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-.*|-apple-system|BlinkMacSystemFont|Helvetica|Times|Courier)$", RegexOptions.IgnoreCase));
        }

        readonly HashSet<string> replaced = new HashSet<string>(); // 换成了别的字体，字母的宽度只是接近

        // 所有列出的字体都没有安装时，换成对应的或者最接近的
        void Rename(List<XmlElement> all)
        {
            Dictionary<string, List<XmlElement>> users = new Dictionary<string, List<XmlElement>>();
            foreach (XmlElement e in all)
            {
                if (e.NamespaceURI != Svg || e.ParentNode == null || e.LocalName == "style") continue;
                string v = Own(e, "font-family");
                if (string.IsNullOrEmpty(v) || v == "inherit") continue;
                List<XmlElement> had;
                if (!users.TryGetValue(v, out had)) users.Add(v, had = new List<XmlElement>());
                had.Add(e);
            }
            foreach (KeyValuePair<string, List<XmlElement>> u in users)
            {
                List<string> names = new List<string>();
                foreach (string one in u.Key.Split(',')) { string n = one.Trim().Trim('"', '\'').Trim(); if (n.Length > 0) names.Add(n); }
                if (names.Count == 0 || names.Exists(Has)) continue;
                int look = 0;
                bool near = false;
                string to = null;
                foreach (string n in names) if ((to = Named(n, out look, out near)) != null) break;
                if (to == null) { to = Fitting(u.Value); near = true; }
                if (to == null) continue;
                if (near) replaced.Add(to);
                foreach (XmlElement e in u.Value)
                {
                    SetStyle(e, "font-family", "'" + to + "'");
                    if ((look & 1) != 0 && Number(Own(e, "font-weight"), 400) < 600 && !(Own(e, "font-weight") ?? "").StartsWith("bold")) SetStyle(e, "font-weight", "bold");
                    if ((look & 2) != 0 && !Regex.IsMatch(Own(e, "font-style") ?? "", "^(italic|oblique)")) SetStyle(e, "font-style", "italic");
                }
                changed = true;
            }
        }

        // 名字看不出是什么字体，但每个字母的位置都给出来了：看哪种常见字体的宽度最接近
        string Fitting(List<XmlElement> users)
        {
            List<KeyValuePair<char, double>> wide = new List<KeyValuePair<char, double>>();
            foreach (XmlElement u in users)
                foreach (XmlElement e in u.SelectNodes("descendant-or-self::*[(local-name()='text' or local-name()='tspan') and contains(normalize-space(@x),' ')]"))
                {
                    double[] x = Outline.Numbers(e.GetAttribute("x"));
                    string s = e.InnerText;
                    double size = Size(e);
                    if (e.SelectSingleNode("*") != null || x.Length != s.Length || size <= 0) continue;
                    for (int i = 0; i + 1 < s.Length && wide.Count < 2000; i++)
                        if (char.IsLetterOrDigit(s[i]) && x[i + 1] > x[i] && x[i + 1] - x[i] < 1.2 * size) wide.Add(new KeyValuePair<char, double>(s[i], (x[i + 1] - x[i]) / size));
                }
            if (wide.Count < 4) return null;
            string best = null;
            double least = 0.09;
            foreach (string family in new string[] { "Arial", "Times New Roman", "Calibri", "Cambria", "Segoe UI", "Verdana", "Georgia", "Courier New", "Microsoft YaHei", "SimSun" })
            {
                if (!Has(family)) continue;
                double sum = 0;
                foreach (KeyValuePair<char, double> w in wide) sum += Math.Min(0.3, Math.Abs(w.Value - Advance(family, 0, w.Key.ToString())));
                if (sum / wide.Count < least) { least = sum / wide.Count; best = family; }
            }
            return best;
        }

        static readonly Dictionary<string, GlyphTypeface> glyphs = new Dictionary<string, GlyphTypeface>();

        /// <summary>一个字的宽度，以字号为单位。look：1 粗体，2 斜体。</summary>
        static double Advance(string family, int look, string c)
        {
            GlyphTypeface g;
            string key = family + (look & 3);
            lock (glyphs)
                if (!glyphs.TryGetValue(key, out g))
                {
                    Typeface t = new Typeface(Family(family), (look & 2) != 0 ? System.Windows.FontStyles.Italic : System.Windows.FontStyles.Normal, (look & 1) != 0 ? System.Windows.FontWeights.Bold : System.Windows.FontWeights.Normal, System.Windows.FontStretches.Normal);
                    if (!t.TryGetGlyphTypeface(out g)) g = null;
                    glyphs.Add(key, g);
                }
            int code = char.IsSurrogatePair(c, 0) ? char.ConvertToUtf32(c, 0) : c[0];
            ushort at;
            if (g != null && g.CharacterToGlyphMap.TryGetValue(code, out at)) return g.AdvanceWidths[at];
            return code >= 0x2E80 ? 1 : code == 0xA0 ? 0.25 : 0.55;
        }
    }
}
