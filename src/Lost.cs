// PowerPoint 插入 SVG 时会改写文件：网页形式的文字（foreignObject）和 CSS 样式都丢掉了，
// draw.io 图的文字变成图片，Mermaid 图变成黑块。这里从留下的痕迹判断，好提醒用户选择原来的文件。
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Xml;

namespace PptSvgEditable
{
    static class Lost
    {
        public static bool Found(byte[] svg)
        {
            if (svg == null || svg.Length > 20000000) return false;
            XmlDocument d = new XmlDocument { XmlResolver = null };
            try { using (XmlReader r = XmlReader.Create(new MemoryStream(svg), new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null })) d.Load(r); }
            catch (XmlException) { return false; }
            if (d.SelectSingleNode("//*[local-name()='foreignObject' or local-name()='style']") != null) return false; // 内容还在
            int words = 0;
            foreach (XmlNode t in d.SelectNodes("//*[local-name()='text']"))
            {
                words++;
                if (t.InnerText.StartsWith("Text is not SVG") || t.InnerText.Contains("does not support full SVG 1.1")) return true; // draw.io
            }
            if (d.DocumentElement.GetAttribute("id").StartsWith("ge-svg") && d.SelectSingleNode("//*[local-name()='image']") != null) return true; // 新版 draw.io 用图片代替文字
            return Blank(d, words > 0) || words > 0 && (Dark(d, words) || Unseen(d));
        }

        // Mermaid 的标签只剩下空的组
        static bool Blank(XmlDocument d, bool words)
        {
            int blank = 0;
            foreach (XmlElement g in d.SelectNodes("//*[local-name()='g'][@transform]"))
            {
                bool only = true, zero = false;
                foreach (XmlNode n in g.ChildNodes)
                {
                    XmlElement c = n as XmlElement;
                    if (c == null) continue;
                    if (c.LocalName == "rect" && c.GetAttribute("width") == "0" && c.GetAttribute("height") == "0") zero = true; else only = false;
                }
                if (only && (zero || !words)) blank++;
            }
            return blank >= 2;
        }

        // 颜色写在 CSS 里的图，丢掉样式后形状和文字都是黑的，文字看不见
        static bool Dark(XmlDocument d, int words)
        {
            List<Geometry> black = new List<Geometry>();
            int hidden = 0;
            try { Look(d.DocumentElement, Affine.Identity, black, ref hidden); } catch (FormatException) { return false; }
            return hidden >= 2 && hidden * 4 >= words || hidden == words;
        }

        // 线条的颜色也写在 CSS 里时，丢掉样式后线条就看不见了。数一数有多少条这样的线
        // （作者自己也可能留下一两条无色的线，所以要占到一成以上才算）
        static bool Unseen(XmlDocument d)
        {
            int n = Unseen(d.DocumentElement, false, false);
            return n >= 2 && n * 10 >= d.SelectNodes("//*[local-name()='line' or local-name()='path' or local-name()='rect' or local-name()='polyline' or local-name()='polygon' or local-name()='circle' or local-name()='ellipse']").Count;
        }

        static int Unseen(XmlElement e, bool stroke, bool hollow)
        {
            string style = e.GetAttribute("style");
            stroke |= e.HasAttribute("stroke") || Regex.IsMatch(style, "(^|[;\\s])stroke\\s*:");
            if (e.HasAttribute("fill")) hollow = e.GetAttribute("fill") == "none";
            if (stroke || e.HasAttribute("opacity") && Outline.Numbers(e.GetAttribute("opacity"))[0] == 0) return 0;
            switch (e.LocalName)
            {
                case "defs": case "symbol": case "clipPath": case "mask": case "marker": case "pattern": return 0;
                case "line": return 1;
                case "path": case "polyline": case "rect": case "polygon": case "circle": case "ellipse": return hollow && e.HasAttribute("stroke-width") ? 1 : 0;
            }
            int n = 0;
            foreach (XmlNode c in e.ChildNodes) if (c is XmlElement) n += Unseen((XmlElement)c, stroke, hollow);
            return n;
        }

        static void Look(XmlElement e, Affine space, List<Geometry> black, ref int hidden)
        {
            if (e.HasAttribute("fill") || e.GetAttribute("style").Contains("fill") || black.Count > 3000) return; // 有颜色就不是这种情况
            space = space * Affine.Parse(e.GetAttribute("transform"));
            switch (e.LocalName)
            {
                case "svg": case "g": case "a":
                    foreach (XmlNode n in e.ChildNodes) if (n is XmlElement) Look((XmlElement)n, space, black, ref hidden);
                    return;
                case "rect": case "circle": case "ellipse": case "polygon": case "path":
                    string edge = Paint.Edge(e);
                    if (edge.Length > 0 && edge.Length < 20000) black.Add(Region.Move(Geometry.Parse("F1" + edge), space));
                    return;
                case "text":
                    double[] x = Outline.Numbers(e.GetAttribute("x")), y = Outline.Numbers(e.GetAttribute("y"));
                    double[] at = space.At(x.Length > 0 ? x[0] : 0, (y.Length > 0 ? y[0] : 0) - 3);
                    foreach (Geometry g in black) if (g.FillContains(new Point(at[0], at[1]))) { hidden++; break; }
                    return;
            }
        }

        static readonly Regex Source = new Regex("<svg\\b[^>]*?(\\scontent=\"[^\"]*\")");
        const int Long = 20000;

        /// <summary>PowerPoint 打不开这样的文件，只放了一个方块（原本 75×75 磅，用户可能缩放过），但文件本身是完整的。返回这张图应有的大小（磅），不是这种情况时返回 null。</summary>
        public static float[] Size(byte[] svg, float width, float height)
        {
            if (svg == null || Math.Abs(width / height - 1) > 0.01) return null;
            Match m = Source.Match(Encoding.UTF8.GetString(svg));
            if (!m.Success || m.Groups[1].Length < Long) return null;
            float[] v = Package.ViewBox(new MemoryStream(svg));
            if (v == null || v[2] <= 0 || v[3] <= 0) return null;
            if (Math.Abs(width - 75) > 1 && Math.Abs(v[2] / v[3] - 1) < 0.02) return null; // 图本来就是方的，而且不是那个大小
            return new float[] { v[2] * 0.75f, v[3] * 0.75f };
        }

        /// <summary>draw.io 把整份源文件放在开头的 content 属性里，太长时 PowerPoint 打不开。返回去掉它的副本，不需要时返回 null。</summary>
        public static string Slim(string path)
        {
            byte[] all;
            try { if (new FileInfo(path).Length < 100000) return null; all = File.ReadAllBytes(path); } catch (IOException) { return null; }
            string text = Encoding.UTF8.GetString(all);
            Match m = Source.Match(text);
            if (!m.Success || m.Groups[1].Length < Long) return null;
            string to = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg");
            File.WriteAllText(to, text.Remove(m.Groups[1].Index, m.Groups[1].Length), new UTF8Encoding(false));
            return to;
        }
    }
}
