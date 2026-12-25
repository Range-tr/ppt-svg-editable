// 同一段文字里只有几个字加粗、倾斜或加下划线时，PowerPoint 转换后会一直延续到段尾。
// 转换前记下每个字该有的样子，转换后改回来。
using System;
using System.Collections.Generic;
using System.Text;
using System.Xml;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        // 一个 text 元素，不计空白。每个字的格式：1 粗体、2 斜体、4 下划线、8 删除线
        sealed class Line { public string Text; public byte[] Look; public double[] Size; public double Zoom; public int At; public bool Mixed; }

        readonly List<Line> lines = new List<Line>();
        bool mixed;

        void Remember(XmlElement text, Affine space)
        {
            StringBuilder b = new StringBuilder();
            List<byte> look = new List<byte>();
            List<double> size = new List<double>();
            Letters(text, b, look, size);
            if (b.Length == 0) return;
            Line l = new Line { Text = b.ToString(), Look = look.ToArray(), Size = size.ToArray(), Zoom = Even(space) };
            foreach (byte k in l.Look) if (k != l.Look[0]) l.Mixed = mixed = changed = true;
            lines.Add(l);
        }

        void Letters(XmlElement e, StringBuilder b, List<byte> look, List<double> size)
        {
            int k = -1;
            double high = 0;
            foreach (XmlNode n in e.ChildNodes)
            {
                XmlElement c = n as XmlElement;
                if (c != null) { if (!Definition(c.LocalName) && Own(c, "display") != "none") Letters(c, b, look, size); continue; }
                if (n.Value == null || n is XmlComment) continue;
                foreach (char x in n.Value)
                {
                    if (char.IsWhiteSpace(x)) continue;
                    if (k < 0) { k = Face(e); high = Size(e); }
                    b.Append(x); look.Add((byte)k); size.Add(high);
                }
            }
        }

        int Face(XmlElement e)
        {
            string weight = Style(e, "font-weight") ?? "", slant = Style(e, "font-style") ?? "", lines = "";
            for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement) lines += Own(x, "text-decoration") + " "; // 下划线不能被下级取消
            return (weight.StartsWith("bold") || Number(weight, 400) >= 600 ? 1 : 0) + (slant.StartsWith("italic") || slant.StartsWith("oblique") ? 2 : 0) + (lines.Contains("underline") ? 4 : 0) + (lines.Contains("line-through") ? 8 : 0);
        }

        // 均匀放大的倍数。横竖不一样时返回 0
        static double Even(Affine m)
        {
            double x = m.A * m.A + m.B * m.B, y = m.C * m.C + m.D * m.D, c = m.A * m.C + m.B * m.D;
            return x > 0 && y > 0 && Math.Abs(x / y - 1) < 0.04 && Math.Abs(c) < 0.02 * x ? Math.Sqrt(Math.Abs(m.Det)) : 0;
        }

        /// <summary>每个文字框第一个字本来的字号，单位是磅。对不上原文的是 0。</summary>
        public float[] Sizes(List<PPT.Shape> texts, float l, float t, float w, float h)
        {
            float[] r = new float[texts.Count];
            double page = Even(Page(l, t, w, h));
            int[] at = new int[lines.Count];
            int now = 0; // 从这一行开始找。文字框的顺序和原文基本一样
            for (int i = 0; i < r.Length && page > 0; i++)
            {
                StringBuilder b = new StringBuilder();
                foreach (char x in texts[i].TextFrame2.TextRange.Text) if (!char.IsWhiteSpace(x)) b.Append(x);
                string bare = b.ToString();
                for (int n = 0; bare.Length > 0 && n < lines.Count; n++)
                {
                    int j = (now + n) % lines.Count;
                    Line line = lines[j];
                    if (string.CompareOrdinal(line.Text, at[j], bare, 0, bare.Length) != 0 || at[j] >= line.Text.Length) continue;
                    r[i] = (float)(line.Size[at[j]] * line.Zoom * page);
                    at[j] += bare.Length; now = j;
                    break;
                }
            }
            return r;
        }

        /// <summary>把延续过头的粗体、斜体、下划线改回来。</summary>
        public void Restyle(List<PPT.Shape> texts)
        {
            if (!mixed || lines.Count > 3000) return;
            foreach (PPT.Shape s in texts)
            {
                Office.TextRange2 t = s.TextFrame2.TextRange;
                string all = t.Text;
                StringBuilder b = new StringBuilder();
                foreach (char x in all) if (!char.IsWhiteSpace(x)) b.Append(x);
                string bare = b.ToString();
                if (bare.Length == 0) continue;
                Line line = null;
                foreach (Line l in lines) if (string.CompareOrdinal(l.Text, l.At, bare, 0, bare.Length) == 0) { line = l; break; }
                if (line == null) continue;
                int from = line.At;
                line.At += bare.Length;
                if (!line.Mixed) continue;
                for (int i = 0, n = from; i < all.Length; )
                {
                    int j = i, k = n < line.Look.Length ? line.Look[n] : 0; // 空白跟随后面的字
                    while (j < all.Length && (char.IsWhiteSpace(all[j]) || line.Look[n] == k)) { if (!char.IsWhiteSpace(all[j])) n++; j++; if (n >= line.Look.Length) { j = all.Length; break; } }
                    Set(t.get_Characters(i + 1, j - i).Font, k);
                    i = j;
                }
            }
        }

        static void Set(Office.Font2 f, int k)
        {
            Office.MsoTriState yes = Office.MsoTriState.msoTrue, no = Office.MsoTriState.msoFalse;
            if (f.Bold != ((k & 1) != 0 ? yes : no)) f.Bold = (k & 1) != 0 ? yes : no;
            if (f.Italic != ((k & 2) != 0 ? yes : no)) f.Italic = (k & 2) != 0 ? yes : no;
            if ((k & 4) == 0 && f.UnderlineStyle != Office.MsoTextUnderlineType.msoNoUnderline) f.UnderlineStyle = Office.MsoTextUnderlineType.msoNoUnderline;
            if ((k & 4) != 0 && f.UnderlineStyle == Office.MsoTextUnderlineType.msoNoUnderline) f.UnderlineStyle = Office.MsoTextUnderlineType.msoUnderlineSingleLine;
            if ((k & 8) == 0 && f.Strike != Office.MsoTextStrike.msoNoStrike) f.Strike = Office.MsoTextStrike.msoNoStrike;
            if ((k & 8) != 0 && f.Strike == Office.MsoTextStrike.msoNoStrike) f.Strike = Office.MsoTextStrike.msoSingleStrike;
        }
    }
}
