// 修复 PowerPoint 转换 SVG 时的错误：字号、上下标、基线、字符间距、符号字体和画布裁剪。
using System;
using System.Collections.Generic;
using System.Drawing;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    /// <summary>修复转换结果，不涉及界面，便于单独测试。</summary>
    public static class Fixer
    {
        const int Graphic = 28; // msoGraphic，旧版互操作库里没有这个枚举值

        public static bool IsSvg(PPT.Shape s) { return (int)s.Type == Graphic; }

        /// <summary>刚转换出来的形状：逐段计算比例（SVG 内部可能有嵌套缩放），并还原上下标。</summary>
        /// <param name="restyle">改字的粗细等格式。文字框会跟着变宽变窄，所以要在量好尺寸以后做。</param>
        /// <param name="known">原图里的字号。知道的直接用，又准又快，不知道的（0）才量文字框的宽度推算。</param>
        public static int FixConverted(List<PPT.Shape> shapes, Action<List<PPT.Shape>> restyle, Func<List<PPT.Shape>, float[]> known)
        {
            List<PPT.Shape> all = Texts(shapes), texts = new List<PPT.Shape>();
            float[] size = known == null ? new float[all.Count] : known(all);
            List<float[]> boxes = new List<float[]>();
            List<float> ratios = new List<float>(), own = new List<float>();
            List<float[]> whole = new List<float[]>();
            foreach (PPT.Shape s in all) whole.Add(Box(s));
            if (restyle != null) restyle(all);
            UseOwnFontForSymbols(all, true);
            for (int i = 0; i < all.Count; i++)
            {
                if (size[i] > 0)
                {
                    PPT.Shape s = all[i];
                    Office.Font2 f = s.TextFrame2.TextRange.get_Characters(1, 1).Font;
                    float now = f.Size, ml = s.TextFrame.MarginLeft, mt = s.TextFrame.MarginTop, mr = s.TextFrame.MarginRight, mb = s.TextFrame.MarginBottom;
                    if (Math.Abs(f.BaselineOffset) > 0.0001f) now /= Script;
                    if (now > 0)
                    {
                        Rescale(s, whole[i], size[i] / now, true);
                        float want = whole[i][2] - ml - mr, have = s.Width;
                        if (want > 3 && !Down(s) && have > 0 && Math.Abs(have / want - 1) > 0.15f && !HasSpacing(s) && !Wide(s.TextFrame2.TextRange.Text)) // 对错了，还是按宽度
                            Rescale(s, new float[] { whole[i][0] + ml, whole[i][1] + mt, want, whole[i][3] - mt - mb }, want / have * Autofit, false);
                        continue;
                    }
                }
                texts.Add(all[i]); boxes.Add(whole[i]);
            }
            for (int i = 0; i < texts.Count; i++)
            {
                PPT.Shape s = texts[i];
                float[] box = boxes[i];
                float k = Ratio(s, box);
                // 带字符间距的文字，框宽本身不准；汉字中间的 × ° 等符号会换成全角的字体，也量不准。改用其他文字的中位数
                if (HasSpacing(s) || Wide(s.TextFrame2.TextRange.Text)) { own.Add(0); continue; }
                own.Add(k);
                if (k > 0) ratios.Add(k);
            }
            float scale = 0;
            if (ratios.Count > 0) { ratios.Sort(); scale = ratios[ratios.Count / 2]; }
            // 框越宽量得越准：比例几乎相同的文字统一用最宽的那个，字号才一致
            float[] best = own.ToArray();
            for (int i = 0; i < texts.Count; i++)
            {
                float w = 0;
                for (int j = 0; own[i] > 0 && j < texts.Count; j++)
                    if (own[j] > 0 && Math.Abs(own[j] / own[i] - 1) < 0.01f && boxes[j][2] > w) { w = boxes[j][2]; best[i] = own[j]; }
            }
            own = new List<float>(best);
            for (int i = 0; i < texts.Count; i++)
            {
                float k = own[i] > 0 ? own[i] : scale > 0 ? scale : Ratio(texts[i], boxes[i]);
                Rescale(texts[i], boxes[i], k > 0 ? k : 1, true);
            }
            return texts.Count;
        }

        /// <summary>修复以前转换过的文字：逐个判断，正常的文字不动。返回改动数量。</summary>
        public static int Repair(List<PPT.Shape> shapes)
        {
            int n = 0;
            foreach (PPT.Shape s in Texts(shapes))
            {
                float[] box = Box(s);
                float k = Ratio(s, box);
                if (k > 0 && Math.Abs(k - 1) >= 0.03f)
                {
                    UseOwnFontForSymbols(new List<PPT.Shape>(new PPT.Shape[] { s }), false);
                    k = Ratio(s, box);
                    Rescale(s, box, k > 0 ? k : 1, false); n++;
                }
                else Place(s, box, 0, 0, 0);
            }
            return n;
        }

        static List<PPT.Shape> Texts(List<PPT.Shape> shapes)
        {
            List<PPT.Shape> r = new List<PPT.Shape>();
            foreach (PPT.Shape s in shapes)
            {
                if (s.Type == Office.MsoShapeType.msoGroup) { foreach (PPT.Shape c in s.GroupItems) if (IsText(c)) r.Add(c); }
                else if (IsText(s)) r.Add(s);
            }
            return r;
        }

        // 既有汉字，又有 ASCII 以外的符号
        static bool Wide(string text)
        {
            bool han = false, sign = false;
            foreach (char x in text) if (x >= 0x2E80) han = true; else if (x > 0x7F) sign = true;
            return han && sign;
        }

        internal static bool IsText(PPT.Shape s)
        {
            return s.Type == Office.MsoShapeType.msoTextBox && s.TextFrame.HasText == Office.MsoTriState.msoTrue
                && s.TextFrame.WordWrap == Office.MsoTriState.msoFalse
                && s.TextFrame.AutoSize == PPT.PpAutoSize.ppAutoSizeShapeToFitText;
        }

        internal static bool HasSpacing(PPT.Shape s)
        {
            foreach (Office.TextRange2 r in s.TextFrame2.TextRange.get_Runs(-1, -1))
                if (Math.Abs(r.Font.Spacing) > 0.01f) return true;
            return false;
        }

        internal static float[] Box(PPT.Shape s) { return new float[] { s.Left, s.Top, s.Width, s.Height }; }

        // PowerPoint 自动调整出来的框，比文字真实尺寸固定大 1%（多种字体实测一致）。
        internal const float Autofit = 1.01f;

        /// <summary>
        /// 中文环境下 × ± ° α 等符号会被当作东亚字符，改用主题里的中文字体。
        /// 这里用格式刷把东亚字体换成文字自己的字体，再恢复颜色、字号等格式。
        /// </summary>
        static void UseOwnFontForSymbols(List<PPT.Shape> texts, bool everyText)
        {
            List<PPT.Shape> hit = new List<PPT.Shape>();
            List<string> want = new List<string>(), fonts = new List<string>();
            foreach (PPT.Shape s in texts)
            {
                string f = SymbolFont(s, false);
                if (f == null) continue;
                hit.Add(s); want.Add(f);
                if (!fonts.Contains(f)) fonts.Add(f);
            }
            if (hit.Count == 0) return;
            if (everyText) // 之后可能与带符号的文字合并，所以同一张图里的文字统一处理
                foreach (PPT.Shape s in texts)
                {
                    string f = hit.Contains(s) ? null : SymbolFont(s, true);
                    if (f == null) continue;
                    hit.Add(s); want.Add(f);
                    if (!fonts.Contains(f)) fonts.Add(f);
                }
            PPT.Presentation t = Package.Template(hit[0].Application, fonts);
            try
            {
                for (int i = 0; i < hit.Count; i++)
                {
                    // 每次都重新拾取：PickUp 是全局状态
                    t.Slides[1].Shapes[fonts.IndexOf(want[i]) + 1].PickUp();
                    ApplyFont(hit[i]);
                }
            }
            finally { t.Saved = Office.MsoTriState.msoTrue; t.Close(); }
        }

        // 需要处理时返回字体名：含有 ASCII 以外的符号、不含汉字、填充是纯色。
        static string SymbolFont(PPT.Shape s, bool evenWithout)
        {
            string text = s.TextFrame2.TextRange.Text;
            int at = -1;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] >= 0x2E80) return null;
                if (text[i] > 0x7F && at < 0) at = i;
            }
            if (at < 0) { if (!evenWithout) return null; at = 0; }
            foreach (Office.TextRange2 r in s.TextFrame2.TextRange.get_Runs(-1, -1))
                if (r.Font.Fill.Type != Office.MsoFillType.msoFillSolid) return null;
            Office.Font2 f = s.TextFrame2.TextRange.get_Characters(at + 1, 1).Font;
            return string.IsNullOrEmpty(f.Name) || f.NameFarEast == f.Name ? null : f.Name;
        }

        struct Format
        {
            public int Start, Length, Color;
            public string Name;
            public float Size, Baseline, Spacing, Transparency;
            public Office.MsoTriState Bold, Italic;
            public Office.MsoTextUnderlineType Underline;
        }

        static void ApplyFont(PPT.Shape s)
        {
            Office.TextRange2 all = s.TextFrame2.TextRange;
            List<Format> old = new List<Format>();
            foreach (Office.TextRange2 r in all.get_Runs(-1, -1))
            {
                Format f = new Format();
                f.Start = r.Start; f.Length = r.Length; f.Name = r.Font.Name; f.Size = r.Font.Size;
                f.Baseline = r.Font.BaselineOffset; f.Spacing = r.Font.Spacing;
                f.Bold = r.Font.Bold; f.Italic = r.Font.Italic; f.Underline = r.Font.UnderlineStyle;
                f.Color = r.Font.Fill.ForeColor.RGB; f.Transparency = r.Font.Fill.Transparency;
                old.Add(f);
            }
            Office.MsoVerticalAnchor anchor = s.TextFrame2.VerticalAnchor;
            s.Apply();
            s.TextFrame2.VerticalAnchor = anchor;
            foreach (Format f in old)
            {
                Office.Font2 n = all.get_Characters(f.Start, f.Length).Font;
                n.Name = f.Name; n.Size = f.Size; n.Bold = f.Bold; n.Italic = f.Italic;
                n.UnderlineStyle = f.Underline;
                n.Fill.ForeColor.RGB = f.Color; n.Fill.Transparency = f.Transparency;
                if (Math.Abs(f.Baseline) > 0.0001f) n.BaselineOffset = f.Baseline;
                if (Math.Abs(f.Spacing) > 0.01f) n.Spacing = f.Spacing;
            }
        }

        // 字体的上高 a 和下深 d（单位：字号）；本机没有这个字体时返回 null。
        static float[] Metrics(Office.Font2 f, string text)
        {
            string name = f.Name;
            if (text.Length > 0 && text[0] >= 0x2E80 && !(text[0] >= 0xD835 && text[0] <= 0xD83E) && !string.IsNullOrEmpty(f.NameFarEast)) name = f.NameFarEast; // 表情符号不算汉字
            if (name == "Cambria Math") name = "Cambria"; // 它给出的行高有好几倍，PowerPoint 并不采用
            try
            {
                using (FontFamily ff = new FontFamily(name))
                {
                    float em = ff.GetEmHeight(FontStyle.Regular);
                    return new float[] { ff.GetCellAscent(FontStyle.Regular) / em, ff.GetCellDescent(FontStyle.Regular) / em, ff.GetLineSpacing(FontStyle.Regular) / em };
                }
            }
            catch (ArgumentException) { return null; }
        }

        // 一行里用到的各种字体（字号和开头相同的部分）的上高、下深
        static List<float[]> Used(Office.TextRange2 all)
        {
            List<float[]> r = new List<float[]>();
            float size = 0;
            foreach (Office.TextRange2 run in all.get_Runs(-1, -1))
            {
                Office.Font2 f = run.Font;
                string text = run.Text;
                if (size == 0) size = f.Size;
                if (text.Trim().Length == 0 || Math.Abs(f.BaselineOffset) > 0.0001f || Math.Abs(f.Size / size - 1) > 0.05f) continue;
                float[] m = Metrics(f, text);
                if (m != null && m[0] + m[1] > 0) r.Add(m);
            }
            if (r.Count == 0) { float[] m = Metrics(all.get_Characters(1, 1).Font, all.Text); if (m != null && m[0] + m[1] > 0) r.Add(m); }
            return r;
        }

        // PowerPoint 实际画基线的位置：行高固定为字号的 1.2 倍，每种字体按 a / (a + d) 分配，几种字体混排时取最靠上的。
        internal static float Baseline(Office.TextRange2 all)
        {
            float r = float.MaxValue;
            foreach (float[] m in Used(all)) r = Math.Min(r, 1.2f * m[0] / (m[0] + m[1]));
            return r == float.MaxValue ? 0.97f : r;
        }

        // SVG 转换器却按各字体原始上高 a 里最大的摆放文本框，返回两者之差。
        // high 是转换后一行的高度（除以字号）。有的字体用过一次以后，转换器会把行间的空隙也算进上高，从高度可以看出来。
        static float BaselineError(Office.TextRange2 all, float high)
        {
            float top = 0, low = 0, gap = 0;
            foreach (float[] m in Used(all)) { top = Math.Max(top, m[0]); low = Math.Max(low, m[1]); }
            if (top == 0) return 0;
            foreach (float[] m in Used(all))
            {
                float g = m[2] - m[0] - m[1];
                if (g > 0.02f && Math.Abs(high - top - low - g) < Math.Min(0.03f, g / 2)) gap = g;
            }
            return top + gap - Baseline(all);
        }

        // 转换后框宽是正确的，字号却没有缩放。让文本框按当前字号重新排版，两个宽度之比就是缩放比例。
        // 竖排的文字，长度是框的高
        static bool Down(PPT.Shape s) { return s.TextFrame.Orientation != Office.MsoTextOrientation.msoTextOrientationHorizontal; }

        static float Ratio(PPT.Shape s, float[] box)
        {
            PPT.TextFrame tf = s.TextFrame;
            tf.AutoSize = PPT.PpAutoSize.ppAutoSizeNone;
            tf.AutoSize = PPT.PpAutoSize.ppAutoSizeShapeToFitText;
            bool down = Down(s);
            float m = down ? tf.MarginTop + tf.MarginBottom : tf.MarginLeft + tf.MarginRight, want = box[down ? 3 : 2] - m, have = (down ? s.Height : s.Width) - m;
            return want > 0 && have > 0 ? want / have * Autofit : 0;
        }

        // 上下标字号在 PowerPoint 里显示为 2/3，转换器因此把它们存成 1.5 倍。
        internal const float Script = 1.5f;
        // baseline-shift="super/sub" 的固定值；它的方向是对的，只有 dy 写法的方向是反的。
        const float ShiftKeyword = 0.3724f;

        static void Rescale(PPT.Shape s, float[] box, float k, bool fixScripts)
        {
            Office.TextRange2 all = s.TextFrame2.TextRange;
            int count = all.get_Runs(-1, -1).Count;
            int[] start = new int[count], len = new int[count];
            float[] size = new float[count], bl = new float[count], sp = new float[count];
            for (int i = 0; i < count; i++)
            {
                Office.TextRange2 r = all.get_Runs(i + 1, 1);
                start[i] = r.Start; len[i] = r.Length;
                size[i] = r.Font.Size; bl[i] = r.Font.BaselineOffset; sp[i] = r.Font.Spacing;
            }
            float down = 0, first = 0, over = 0;
            for (int i = 0; i < count; i++)
            {
                float sz = size[i], offset = bl[i];
                if (fixScripts)
                {
                    float real = Math.Abs(offset) > 0.0001f ? sz / Script : sz;
                    float up;
                    if (Math.Abs(Math.Abs(offset) - ShiftKeyword) < 0.0005f) up = offset * sz - down;
                    else
                    {
                        if (i > 0) down += offset * sz; // dy 是相对上一段的位移，需要累加
                        up = -down;
                    }
                    if (i == 0) first = real;
                    over = Math.Max(over, up + 0.9f * (real - first));
                    if (Math.Abs(up) < 0.02f * real) { offset = 0; sz = real; }
                    else { sz = real * Script; offset = Math.Max(-1f, Math.Min(1f, up / sz)); }
                }
                Office.Font2 f = all.get_Characters(start[i], len[i]).Font;
                if (Math.Abs(offset - bl[i]) > 0.0001f) f.BaselineOffset = offset;
                f.Size = Math.Min(4000f, Math.Max(1f, (float)Math.Round(sz * k, 2))); // PowerPoint 只接受 1 到 4000
                if (Math.Abs(sp[i]) > 0.01f) f.Spacing = sp[i] * k * (fixScripts ? 0.75f : 1); // 转换器把字符间距的 px 直接当成了 pt
            }
            float main = Math.Abs(bl[0]) > 0.0001f ? size[0] / Script : size[0];
            float high = (box[3] - s.TextFrame.MarginTop - s.TextFrame.MarginBottom) / (main * k);
            float shift = (over + BaselineError(all, high) * main) * k;
            // 去掉文本框默认的空白边距，框贴着文字，紧挨着的对象才好选
            PPT.TextFrame tf = s.TextFrame;
            float ml = tf.MarginLeft, mt = tf.MarginTop;
            tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0;
            Place(s, box, shift, ml, mt);
        }

        // 重新排版后框的大小会变，按原来的左上角放回去；旋转的文字要沿自身方向计算。
        internal static void Place(PPT.Shape s, float[] b, float over, float ml, float mt)
        {
            double a = s.Rotation * Math.PI / 180, w = s.Width, h = s.Height;
            double dx = (w - b[2]) / 2 + ml, dy = (h - b[3]) / 2 + over + mt;
            double cx = b[0] + b[2] / 2 + dx * Math.Cos(a) - dy * Math.Sin(a);
            double cy = b[1] + b[3] / 2 + dx * Math.Sin(a) + dy * Math.Cos(a);
            s.Left = (float)(cx - w / 2); s.Top = (float)(cy - h / 2);
        }

        /// <summary>SVG 画布以外的内容本来不可见，转换后图片会露出来，这里裁回画布。</summary>
        public static void CropToCanvas(List<PPT.Shape> shapes, float l, float t, float w, float h)
        {
            foreach (PPT.Shape c in shapes)
            {
                if (c.Type != Office.MsoShapeType.msoPicture || Math.Abs(c.Rotation) > 0.01f) continue;
                float nl = Math.Max(c.Left, l), nt = Math.Max(c.Top, t);
                float nr = Math.Min(c.Left + c.Width, l + w), nb = Math.Min(c.Top + c.Height, t + h);
                if (nr - nl >= 1 && nb - nt >= 1) Crop(c, nl, nt, nr, nb);
            }
        }

        /// <summary>把图片裁到指定范围，画面位置不变。</summary>
        internal static void Crop(PPT.Shape c, float l, float t, float r, float b)
        {
            if (l - c.Left < 0.5f && t - c.Top < 0.5f && c.Left + c.Width - r < 0.5f && c.Top + c.Height - b < 0.5f) return;
            Office.Crop crop = c.PictureFormat.Crop;
            float pw = crop.PictureWidth, ph = crop.PictureHeight;
            float px = c.Left + c.Width / 2 + crop.PictureOffsetX, py = c.Top + c.Height / 2 + crop.PictureOffsetY;
            crop.ShapeLeft = l; crop.ShapeTop = t; crop.ShapeWidth = r - l; crop.ShapeHeight = b - t;
            crop.PictureWidth = pw; crop.PictureHeight = ph;
            crop.PictureOffsetX = px - (l + r) / 2; crop.PictureOffsetY = py - (t + b) / 2;
        }
    }
}
