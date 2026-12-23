// “转为可编辑”的反操作：把拆开的对象重新组合成一张 SVG 图片，方便整体移动和缩放。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    static class Combine
    {
        const string Words = "PPTSVGEDITABLETEXT"; // 组合前每个文本框的原文，再次拆分时照着拼回去
        const string Tag = "PPTSVGEDITABLE"; // 值是“图的编号:序号”，据此找到同一张图的全部部件

        /// <summary>转换完成后给每个部件做标记。</summary>
        public static void Mark(List<PPT.Shape> shapes)
        {
            string id = Guid.NewGuid().ToString("N").Substring(0, 12);
            for (int i = 0; i < shapes.Count; i++) shapes[i].Tags.Add(Tag, id + ":" + i);
        }

        public static bool Marked(PPT.Shape s) { return s.Tags[Tag].Length > 0; }

        /// <summary>同一张图的全部部件；整张图被复制过、分不清是哪一份时返回 null。</summary>
        public static List<PPT.Shape> Figure(PPT.Slide slide, PPT.Shape part)
        {
            List<PPT.Shape> r = new List<PPT.Shape>();
            string own = part.Tags[Tag];
            if (own.Length == 0) return r;
            string id = own.Substring(0, own.IndexOf(':') + 1);
            HashSet<string> seen = new HashSet<string>();
            foreach (PPT.Shape s in slide.Shapes)
            {
                if (s.Visible != Office.MsoTriState.msoTrue) continue;
                bool mine = false;
                if (s.Type == Office.MsoShapeType.msoGroup) // 用户可能已经把图里的一部分用 Ctrl+G 组合了
                {
                    foreach (PPT.Shape c in s.GroupItems)
                    {
                        string v = c.Tags[Tag];
                        if (!v.StartsWith(id, StringComparison.Ordinal)) continue;
                        if (!seen.Add(v)) return null;
                        mine = true;
                    }
                }
                else
                {
                    string v = s.Tags[Tag];
                    mine = v.StartsWith(id, StringComparison.Ordinal);
                    if (mine && !seen.Add(v)) return null;
                }
                if (mine) r.Add(s);
            }
            return r;
        }

        /// <summary>图表、表格、占位符等放进 SVG 后就无法还原，不参与组合。</summary>
        public static bool Allowed(PPT.Shape s)
        {
            switch (s.Type)
            {
                case Office.MsoShapeType.msoGroup:
                    foreach (PPT.Shape c in s.GroupItems) if (!Allowed(c)) return false;
                    return true;
                case Office.MsoShapeType.msoAutoShape:
                case Office.MsoShapeType.msoCallout:
                case Office.MsoShapeType.msoFreeform:
                case Office.MsoShapeType.msoLine:
                case Office.MsoShapeType.msoPicture:
                case Office.MsoShapeType.msoTextBox:
                    return true;
                default: return Fixer.IsSvg(s);
            }
        }

        /// <summary>组合前的原文；不是由插件组合出来的 SVG 返回 null。</summary>
        public static string[] Texts(PPT.Shape svg)
        {
            string v = svg.Tags[Words];
            try { return v.Length == 0 ? null : Encoding.UTF8.GetString(Convert.FromBase64String(v)).Split('\0'); }
            catch (FormatException) { return null; }
        }

        static string Collect(PPT.Slide slide, List<PPT.Shape> parts)
        {
            HashSet<int> ids = new HashSet<int>();
            foreach (PPT.Shape s in parts) ids.Add(s.Id);
            List<string> r = new List<string>();
            foreach (PPT.Shape s in slide.Shapes) // 按上下层顺序，和导出的顺序一致
                if (ids.Contains(s.Id) && s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame.HasText == Office.MsoTriState.msoTrue)
                    r.Add(s.TextFrame2.TextRange.Text);
            return r.Count == 0 ? "" : Convert.ToBase64String(Encoding.UTF8.GetBytes(string.Join("\0", r.ToArray())));
        }

        /// <summary>组合成一张 SVG 图片并返回它。整个过程只占一步撤销。</summary>
        public static PPT.Shape Run(PPT.Slide slide, List<PPT.Shape> chosen)
        {
            List<PPT.Shape> parts = Arrange.Flatten(chosen);
            string words = Collect(slide, parts);
            float l = float.MaxValue, t = float.MaxValue, r = float.MinValue, b = float.MinValue;
            foreach (PPT.Shape s in parts)
            {
                l = Math.Min(l, s.Left); t = Math.Min(t, s.Top);
                r = Math.Max(r, s.Left + s.Width); b = Math.Max(b, s.Top + s.Height);
            }
            float k = Factor(parts, Math.Max(r - l, b - t));
            foreach (PPT.Shape s in parts) Scale(s, l, t, k);
            PPT.Shape whole = parts.Count == 1 ? parts[0] : Arrange.Range(slide, parts).Group();
            string tmp = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg");
            try
            {
                // Export 是隐藏方法，互操作库里没有；6 = SVG
                ((object)whole).GetType().InvokeMember("Export", System.Reflection.BindingFlags.InvokeMethod, null, whole, new object[] { tmp, 6 });
                float[] c = Canvas(tmp);
                PPT.Shape svg = slide.Shapes.AddPicture(tmp, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue, 0, 0, -1, -1);
                if (!Fixer.IsSvg(svg)) throw new InvalidOperationException(Lang.T("这个版本的 PowerPoint 不能导出 SVG。", "This version of PowerPoint cannot export SVG."));
                svg.LockAspectRatio = Office.MsoTriState.msoFalse;
                svg.Width = c[2] / k; svg.Height = c[3] / k;
                svg.Left = l + (c[0] - l) / k; svg.Top = t + (c[1] - t) / k;
                svg.LockAspectRatio = Office.MsoTriState.msoTrue;
                svg.Name = Lang.T("SVG 图 ", "SVG figure ") + svg.Id;
                if (words.Length > 0) svg.Tags.Add(Words, words);
                int z = whole.ZOrderPosition;
                whole.Delete();
                while (svg.ZOrderPosition > z)
                {
                    int was = svg.ZOrderPosition;
                    svg.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
                    if (svg.ZOrderPosition >= was) break;
                }
                return svg;
            }
            finally { Package.TryDelete(tmp); }
        }

        // PowerPoint 导出 SVG 时把字号和位置取整到像素，先放大再导出，误差才小到看不出来。
        // 字号最大 4000 磅，线宽最大 1584 磅。带阴影、发光等效果的对象会按放大后的大小生成位图，倍数不能太高。
        static float Factor(List<PPT.Shape> parts, float size)
        {
            float font = 1, line = 1, limit = 100000;
            foreach (PPT.Shape s in parts)
            {
                if (s.Line.Visible == Office.MsoTriState.msoTrue) line = Math.Max(line, s.Line.Weight);
                if (s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame.HasText == Office.MsoTriState.msoTrue)
                    foreach (Office.TextRange2 r in s.TextFrame2.TextRange.get_Runs(-1, -1)) font = Math.Max(font, r.Font.Size);
                if (s.Shadow.Visible == Office.MsoTriState.msoTrue || s.Glow.Radius > 0 || s.SoftEdge.Radius > 0
                    || s.Reflection.Type != Office.MsoReflectionType.msoReflectionTypeNone || s.ThreeD.Visible == Office.MsoTriState.msoTrue) limit = 4000;
            }
            float k = Math.Min(Math.Min(4000 / font, 1584 / line), limit / Math.Max(1, size));
            return Math.Max(1, Math.Min(limit > 4000 ? 32 : 8, k));
        }

        // 画布在页面上的位置和大小（磅）。导出的文件以像素为单位，1 像素 = 0.75 磅。
        static float[] Canvas(string file)
        {
            string head;
            using (StreamReader r = new StreamReader(file, Encoding.UTF8)) head = r.ReadToEnd();
            Match size = Regex.Match(head, "^<svg width=\"([\\d.]+)\" height=\"([\\d.]+)\"");
            Match at = Regex.Match(head, "<g [^>]*transform=\"translate\\((-?[\\d.]+) (-?[\\d.]+)\\)\"");
            if (!size.Success || !at.Success) throw new InvalidOperationException(Lang.T("这个版本的 PowerPoint 不能导出 SVG。", "This version of PowerPoint cannot export SVG."));
            return new float[] { -Number(at, 1) * 0.75f, -Number(at, 2) * 0.75f, Number(size, 1) * 0.75f, Number(size, 2) * 0.75f };
        }

        static float Number(Match m, int group) { return float.Parse(m.Groups[group].Value, CultureInfo.InvariantCulture); }

        // 以 (ox, oy) 为原点放大 k 倍，字号、线宽等一起变。按中心计算，旋转过的对象也适用。
        static void Scale(PPT.Shape s, float ox, float oy, float k)
        {
            float w = s.Width, h = s.Height, cx = s.Left + w / 2, cy = s.Top + h / 2;
            s.LockAspectRatio = Office.MsoTriState.msoFalse;
            if (s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame.HasText == Office.MsoTriState.msoTrue) ScaleText(s, k);
            if (s.Line.Visible == Office.MsoTriState.msoTrue && s.Line.Weight > 0) s.Line.Weight *= k;
            if (s.Shadow.Visible == Office.MsoTriState.msoTrue) { s.Shadow.OffsetX *= k; s.Shadow.OffsetY *= k; s.Shadow.Blur = Math.Min(100, s.Shadow.Blur * k); }
            s.Width = w * k; s.Height = h * k;
            s.Left = ox + (cx - ox) * k - s.Width / 2; s.Top = oy + (cy - oy) * k - s.Height / 2;
        }

        static void ScaleText(PPT.Shape s, float k)
        {
            PPT.TextFrame2 f = s.TextFrame2;
            f.AutoSize = Office.MsoAutoSize.msoAutoSizeNone;
            f.MarginLeft *= k; f.MarginRight *= k; f.MarginTop *= k; f.MarginBottom *= k;
            Office.TextRange2 all = f.TextRange;
            int n = all.get_Runs(-1, -1).Count;
            int[] start = new int[n], len = new int[n];
            float[] size = new float[n], space = new float[n];
            for (int i = 0; i < n; i++)
            {
                Office.TextRange2 r = all.get_Runs(i + 1, 1);
                start[i] = r.Start; len[i] = r.Length; size[i] = r.Font.Size; space[i] = r.Font.Spacing;
            }
            for (int i = 0; i < n; i++)
            {
                Office.Font2 font = all.get_Characters(start[i], len[i]).Font;
                font.Size = Math.Min(4000, size[i] * k);
                if (Math.Abs(space[i]) > 0.01f) font.Spacing = space[i] * k;
            }
            for (int i = 1; i <= all.Paragraphs.Count; i++)
            {
                Office.ParagraphFormat2 p = all.get_Paragraphs(i, 1).ParagraphFormat;
                if (p.LineRuleWithin == Office.MsoTriState.msoFalse) p.SpaceWithin *= k; // 行距以磅为单位时才需要放大
                if (p.LineRuleBefore == Office.MsoTriState.msoFalse && p.SpaceBefore > 0) p.SpaceBefore *= k;
                if (p.LineRuleAfter == Office.MsoTriState.msoFalse && p.SpaceAfter > 0) p.SpaceAfter *= k;
                if (p.LeftIndent != 0) p.LeftIndent *= k;
                if (p.FirstLineIndent != 0) p.FirstLineIndent *= k;
            }
        }
    }
}
