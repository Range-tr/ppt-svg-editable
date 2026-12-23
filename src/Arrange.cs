// 让转换结果更好选、更好改：合并碎片文字、收紧图片、给对象命名。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    static class Arrange
    {
        /// <summary>取消所有组合，这样框选或全选时能看到每一个对象。</summary>
        public static List<PPT.Shape> Flatten(List<PPT.Shape> shapes)
        {
            List<PPT.Shape> r = new List<PPT.Shape>();
            foreach (PPT.Shape s in shapes)
            {
                if (s.Type != Office.MsoShapeType.msoGroup) { r.Add(s); continue; }
                List<PPT.Shape> inner = new List<PPT.Shape>();
                foreach (PPT.Shape c in s.Ungroup()) inner.Add(c);
                r.AddRange(Flatten(inner));
            }
            return r;
        }

        class Piece
        {
            public PPT.Shape Shape;
            public double Angle, X, Y, End; // 沿文字方向的起点、基线、终点
            public float Size;              // 主字号
            public bool Plain;              // 只有一种格式、没有字符间距，可以并入前一段
            public Origin From;             // 已知原文时，这一段出自哪里
        }

        class Origin { public int Text; public string Gap; } // 第几段原文，以及和前一段之间的空白

        // 把拆开的文字和原文逐字对上（忽略空白）。只要有一处对不上就放弃，按一般的 SVG 处理。
        static Dictionary<int, Origin> Match(List<PPT.Shape> shapes, string[] texts)
        {
            Dictionary<int, Origin> r = new Dictionary<int, Origin>();
            int t = 0, at = 0;
            foreach (PPT.Shape s in shapes)
            {
                if (!Fixer.IsText(s)) continue;
                int from = at;
                Origin o = null;
                foreach (char c in s.TextFrame2.TextRange.Text)
                {
                    if (char.IsWhiteSpace(c)) continue;
                    while (t < texts.Length && at < texts[t].Length && char.IsWhiteSpace(texts[t][at])) at++;
                    if (o == null && t < texts.Length && at >= texts[t].Length)
                    {
                        t++; at = from = 0;
                        while (t < texts.Length && at < texts[t].Length && char.IsWhiteSpace(texts[t][at])) at++;
                    }
                    if (t >= texts.Length || at >= texts[t].Length || texts[t][at] != c) return null;
                    if (o == null) { o = new Origin(); o.Text = t; o.Gap = texts[t].Substring(from, at - from); r[s.Id] = o; }
                    at++;
                }
            }
            return r;
        }

        /// <summary>
        /// 很多软件把一个标签拆成好几段（−4 | × | 10 | − | 1 | 1）。首尾相接的合并成一个文本框，上下标用基线偏移表示。
        /// </summary>
        public static List<PPT.Shape> MergeText(List<PPT.Shape> shapes, string[] texts)
        {
            Dictionary<int, Origin> known = texts == null ? null : Match(shapes, texts);
            List<PPT.Shape> result = new List<PPT.Shape>();
            Piece cur = null;
            foreach (PPT.Shape s in shapes)
            {
                Piece next = Fixer.IsText(s) ? Measure(s) : null;
                if (next != null && known != null) known.TryGetValue(s.Id, out next.From);
                if (cur != null && next != null && Joins(cur, next)) { Append(cur, next); continue; }
                result.Add(s);
                cur = next;
            }
            return result;
        }

        static Piece Measure(PPT.Shape s)
        {
            Office.TextRange2 t = s.TextFrame2.TextRange;
            Office.Font2 f = t.get_Characters(1, 1).Font;
            if (Math.Abs(f.BaselineOffset) > 0.0001f || t.Paragraphs.Count > 1) return null;
            Piece p = new Piece();
            p.Shape = s; p.Size = f.Size; p.Angle = s.Rotation * Math.PI / 180;
            double w = s.Width, h = s.Height, cx = s.Left + w / 2, cy = s.Top + h / 2;
            double c = Math.Cos(p.Angle), n = Math.Sin(p.Angle);
            p.X = cx * c + cy * n - w / 2;
            p.Y = -cx * n + cy * c - h / 2 + Fixer.Baseline(f, t.Text) * p.Size;
            p.End = p.X + w / Fixer.Autofit;
            p.Plain = t.get_Runs(-1, -1).Count == 1 && !Fixer.HasSpacing(s) && f.Fill.Type == Office.MsoFillType.msoFillSolid;
            return p;
        }

        static bool Joins(Piece a, Piece b)
        {
            if (!b.Plain || Fixer.HasSpacing(a.Shape) || Math.Abs(a.Angle - b.Angle) > 0.001) return false;
            if (b.Size > a.Size * 1.05f) return false;
            if (a.From != null && b.From != null)
            {
                if (a.From.Text != b.From.Text || b.From.Gap.IndexOfAny(new char[] { '\r', '\n', '\v' }) >= 0) return false;
                if (Math.Abs(b.X - a.End) > (0.2 + 0.7 * b.From.Gap.Length) * a.Size) return false; // 自动换行后的下一行
            }
            else if (Math.Abs(b.X - a.End) > 0.1 * a.Size) return false;
            double up = a.Y - b.Y;
            bool same = b.Size > a.Size * 0.95f;
            return same ? Math.Abs(up) < 0.03 * a.Size : Math.Abs(up) < 0.7 * a.Size;
        }

        static void Append(Piece a, Piece b)
        {
            PPT.Shape s = a.Shape;
            float[] box = Fixer.Box(s);
            Office.TextRange2 all = s.TextFrame2.TextRange, from = b.Shape.TextFrame2.TextRange;
            Office.Font2 f = from.Font;
            if (b.From != null && b.From.Gap.Length > 0) { all.InsertAfter(b.From.Gap); all = s.TextFrame2.TextRange; }
            int at = all.Length + 1, len = from.Length;
            all.InsertAfter(from.Text);
            Office.Font2 n = s.TextFrame2.TextRange.get_Characters(at, len).Font;
            float up = (float)(a.Y - b.Y) / (b.Size * Fixer.Script);
            bool script = Math.Abs(up) > 0.02f;
            n.Name = f.Name; n.Bold = f.Bold; n.Italic = f.Italic; n.UnderlineStyle = f.UnderlineStyle;
            n.Fill.ForeColor.RGB = f.Fill.ForeColor.RGB; n.Fill.Transparency = f.Fill.Transparency;
            n.BaselineOffset = script ? Math.Max(-1f, Math.Min(1f, up)) : 0;
            n.Size = (float)Math.Round(script ? b.Size * Fixer.Script : b.Size, 1);
            Fixer.Place(s, box, 0, 0, 0);
            a.End = b.End;
            b.Shape.Delete();
        }

        /// <summary>裁掉图片四周的透明区域，避免盖住旁边的对象。</summary>
        public static void TrimPictures(List<PPT.Shape> shapes)
        {
            foreach (PPT.Shape s in shapes)
            {
                if (s.Type != Office.MsoShapeType.msoPicture || Math.Abs(s.Rotation) > 0.01f || s.HorizontalFlip != 0 || s.VerticalFlip != 0) continue;
                string tmp = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".png");
                try
                {
                    // Export 是隐藏方法，互操作库里没有；2 = PNG（保留透明度）
                    ((object)s).GetType().InvokeMember("Export", System.Reflection.BindingFlags.InvokeMethod, null, s, new object[] { tmp, 2 });
                    using (Bitmap b = new Bitmap(tmp))
                    {
                        Rectangle r = Opaque(b);
                        if (r.IsEmpty || r.Size == b.Size) continue;
                        r.Inflate(1, 1); r.Intersect(new Rectangle(0, 0, b.Width, b.Height));
                        float kx = s.Width / b.Width, ky = s.Height / b.Height;
                        Fixer.Crop(s, s.Left + r.Left * kx, s.Top + r.Top * ky, s.Left + r.Right * kx, s.Top + r.Bottom * ky);
                    }
                }
                finally { Package.TryDelete(tmp); }
            }
        }

        static Rectangle Opaque(Bitmap b)
        {
            BitmapData d = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                int[] row = new int[b.Width];
                int x0 = b.Width, y0 = b.Height, x1 = -1, y1 = -1;
                for (int y = 0; y < b.Height; y++)
                {
                    Marshal.Copy(new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row, 0, b.Width);
                    for (int x = 0; x < b.Width; x++)
                        if (((row[x] >> 24) & 255) > 2)
                        { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
                }
                return x1 < 0 ? Rectangle.Empty : Rectangle.FromLTRB(x0, y0, x1 + 1, y1 + 1);
            }
            finally { b.UnlockBits(d); }
        }

        /// <summary>图片压在文字或形状上面时会挡住点击。只有画面完全不变，才把它移到最底层。</summary>
        public static void LowerPictures(PPT.Slide slide, List<PPT.Shape> shapes)
        {
            byte[] before = null;
            for (int i = shapes.Count - 1, tried = 0; i >= 0 && tried < 20; i--)
            {
                PPT.Shape p = shapes[i];
                if (p.Type != Office.MsoShapeType.msoPicture || !Covers(p, shapes, i)) continue;
                tried++;
                if (before == null) before = Render(slide);
                int z = p.ZOrderPosition;
                p.ZOrder(Office.MsoZOrderCmd.msoSendToBack);
                if (Same(before, Render(slide))) continue;
                p.ZOrder(Office.MsoZOrderCmd.msoBringToFront);
                while (p.ZOrderPosition > z) p.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
            }
        }

        static bool Covers(PPT.Shape p, List<PPT.Shape> shapes, int index)
        {
            RectangleF r = new RectangleF(p.Left, p.Top, p.Width, p.Height);
            for (int i = 0; i < index; i++)
                if (shapes[i].Type != Office.MsoShapeType.msoPicture
                    && r.IntersectsWith(new RectangleF(shapes[i].Left, shapes[i].Top, shapes[i].Width + 0.01f, shapes[i].Height + 0.01f))) return true;
            return false;
        }

        /// <summary>转换结果可能整体偏移了 (dx, dy)。移回去更接近原图才移动；看不出差别时按已知的情况移动。</summary>
        public static void UndoOffset(PPT.Slide slide, byte[] original, List<PPT.Shape> shapes, float dx, float dy)
        {
            long asIs = Difference(original, Render(slide));
            PPT.ShapeRange all = Range(slide, shapes);
            all.IncrementLeft(-dx); all.IncrementTop(-dy);
            if (asIs < Difference(original, Render(slide))) { all.IncrementLeft(dx); all.IncrementTop(dy); }
        }

        public static PPT.ShapeRange Range(PPT.Slide slide, List<PPT.Shape> shapes)
        {
            HashSet<int> ids = new HashSet<int>();
            foreach (PPT.Shape s in shapes) ids.Add(s.Id);
            List<int> at = new List<int>(); // 不能用 ZOrderPosition：组合里的对象也占位置，和序号对不上
            for (int i = 1; i <= slide.Shapes.Count; i++) if (ids.Contains(slide.Shapes[i].Id)) at.Add(i);
            return slide.Shapes.Range(at.ToArray());
        }

        static long Difference(byte[] a, byte[] b)
        {
            long n = 0;
            for (int i = 0; i < Math.Min(a.Length, b.Length); i++) n += Math.Abs(a[i] - b[i]);
            return n;
        }

        public static byte[] Render(PPT.Slide slide)
        {
            string tmp = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                slide.Export(tmp, "PNG", 1600, 0 + (int)(1600 * ((PPT.Presentation)slide.Parent).PageSetup.SlideHeight / ((PPT.Presentation)slide.Parent).PageSetup.SlideWidth));
                using (Bitmap b = new Bitmap(tmp))
                {
                    BitmapData d = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    try { byte[] r = new byte[d.Stride * b.Height]; Marshal.Copy(d.Scan0, r, 0, r.Length); return r; }
                    finally { b.UnlockBits(d); }
                }
            }
            finally { Package.TryDelete(tmp); }
        }

        static bool Same(byte[] a, byte[] b)
        {
            if (a.Length != b.Length) return false;
            int n = 0;
            for (int i = 0; i < a.Length; i++) if (Math.Abs(a[i] - b[i]) > 24 && ++n > 12) return false;
            return true;
        }

        /// <summary>按内容命名，“对象列表”里就能认出每一项。</summary>
        public static void Name(List<PPT.Shape> shapes)
        {
            int text = 0, line = 0, shape = 0, pic = 0;
            foreach (PPT.Shape s in shapes)
            {
                if (s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame.HasText == Office.MsoTriState.msoTrue)
                {
                    string t = s.TextFrame2.TextRange.Text.Replace('\r', ' ').Replace('\v', ' ');
                    s.Name = Lang.T("文字 ", "Text ") + ++text + Lang.T("：", ": ") + (t.Length > 30 ? t.Substring(0, 30) : t);
                }
                else if (s.Type == Office.MsoShapeType.msoPicture) s.Name = Lang.T("图片 ", "Picture ") + ++pic;
                else if (s.Fill.Visible == Office.MsoTriState.msoTrue) s.Name = Lang.T("形状 ", "Shape ") + ++shape;
                else s.Name = Lang.T("线条 ", "Line ") + ++line;
            }
        }

        /// <summary>两个对象是否属于同一类：文字比字号和颜色，其他比填充、线条颜色和粗细。</summary>
        public static bool Alike(PPT.Shape a, PPT.Shape b)
        {
            bool ta = HasText(a), tb = HasText(b);
            if (ta != tb) return false;
            if (ta)
            {
                Office.Font2 x = a.TextFrame2.TextRange.get_Characters(1, 1).Font, y = b.TextFrame2.TextRange.get_Characters(1, 1).Font;
                return Math.Abs(x.Size - y.Size) < 0.35f && x.Fill.ForeColor.RGB == y.Fill.ForeColor.RGB;
            }
            if ((a.Type == Office.MsoShapeType.msoPicture) != (b.Type == Office.MsoShapeType.msoPicture)) return false;
            if (a.Type == Office.MsoShapeType.msoPicture) return true;
            if (a.Fill.Visible != b.Fill.Visible || a.Line.Visible != b.Line.Visible) return false;
            if (a.Fill.Visible == Office.MsoTriState.msoTrue && a.Fill.ForeColor.RGB != b.Fill.ForeColor.RGB) return false;
            return a.Line.Visible != Office.MsoTriState.msoTrue
                || (a.Line.ForeColor.RGB == b.Line.ForeColor.RGB && Math.Abs(a.Line.Weight - b.Line.Weight) < 0.05f);
        }

        static bool HasText(PPT.Shape s)
        {
            return s.HasTextFrame == Office.MsoTriState.msoTrue && s.TextFrame.HasText == Office.MsoTriState.msoTrue;
        }
    }
}
