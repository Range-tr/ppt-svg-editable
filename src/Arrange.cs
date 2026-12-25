// 让转换结果更好选、更好改：合并碎片文字、收紧图片、给对象命名。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml;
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
                PPT.Slide slide = s.Parent as PPT.Slide;
                HashSet<int> old = new HashSet<int>();
                if (slide != null && s.GroupItems.Count < 2) foreach (PPT.Shape c in slide.Shapes) old.Add(c.Id);
                int own = s.Id;
                PPT.ShapeRange parts = s.Ungroup();
                if (parts != null) foreach (PPT.Shape c in parts) inner.Add(c);
                else if (slide != null) foreach (PPT.Shape c in slide.Shapes) if (!old.Contains(c.Id) || (c.Id == own && c.Type != Office.MsoShapeType.msoGroup)) inner.Add(c); // 组里只有一个对象时，拆得开但没有返回值
                r.AddRange(Flatten(inner));
            }
            return r;
        }

        class Piece
        {
            public PPT.Shape Shape;
            public double Angle, X, Y, End; // 沿文字方向的起点、基线、终点
            public float Size;              // 主字号
            public bool Plain;              // 只有一种格式，可以并入前一段
            public bool Spaced;             // 转换出来就带字符间距，框宽不准，不知道原文时不能合并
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
            p.Y = -cx * n + cy * c - h / 2 + Fixer.Baseline(t) * p.Size;
            p.End = p.X + w / Fixer.Autofit;
            p.Spaced = Fixer.HasSpacing(s);
            p.Plain = t.get_Runs(-1, -1).Count == 1 && f.Fill.Type == Office.MsoFillType.msoFillSolid;
            return p;
        }

        static bool Joins(Piece a, Piece b)
        {
            if (!b.Plain || Math.Abs(a.Angle - b.Angle) > 0.001) return false;
            if ((a.Spaced || b.Spaced) && (a.From == null || b.From == null)) return false;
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

        static bool HasHan(string s) { foreach (char x in s) if (x >= 0x2E80) return true; return false; }

        static void Append(Piece a, Piece b)
        {
            PPT.Shape s = a.Shape;
            float[] box = Fixer.Box(s);
            Office.TextRange2 all = s.TextFrame2.TextRange, from = b.Shape.TextFrame2.TextRange;
            Office.Font2 f = from.Font;
            float line = Fixer.Baseline(all);
            if (b.From != null && b.From.Gap.Length > 0) { all.InsertAfter(b.From.Gap); all = s.TextFrame2.TextRange; }
            int at = all.Length + 1, len = from.Length;
            all.InsertAfter(from.Text);
            Office.Font2 n = s.TextFrame2.TextRange.get_Characters(at, len).Font;
            float up = (float)(a.Y - b.Y) / (b.Size * Fixer.Script);
            bool script = Math.Abs(up) > 0.02f;
            string east = f.NameFarEast, own = f.Name; // 改 Name 时会丢掉中文字体
            n.Name = own; if (HasHan(from.Text)) n.NameFarEast = own.StartsWith("+") || string.IsNullOrEmpty(own) ? east : own;
            if (own.StartsWith("Segoe UI ")) n.NameOther = own; // 表情符号看的是这个字体，不设就跟着前一段，会变成黑白的
            n.Bold = f.Bold; n.Italic = f.Italic; n.UnderlineStyle = f.UnderlineStyle;
            n.Fill.ForeColor.RGB = f.Fill.ForeColor.RGB; n.Fill.Transparency = f.Fill.Transparency;
            n.BaselineOffset = script ? Math.Max(-1f, Math.Min(1f, up)) : 0;
            n.Size = (float)Math.Round(script ? b.Size * Fixer.Script : b.Size, 2);
            n.Spacing = script ? f.Spacing * Fixer.Script : f.Spacing;
            // 原图的字符位置可能是逐个指定的，和正常排版不同（例如两个 1 之间不收紧），差值用字符间距补上
            float turn = s.Rotation;
            if (turn != 0) s.Rotation = 0; // 旋转后读到的是整个框的范围
            all = s.TextFrame2.TextRange;
            float gap = (float)(b.X - a.X) - (all.get_Characters(at, 1).BoundLeft - all.get_Characters(1, 1).BoundLeft);
            Office.Font2 last = all.get_Characters(at - 1, 1).Font;
            if (Math.Abs(gap) > 0.07f && Math.Abs(gap) < 0.5f * a.Size)
                last.Spacing += Math.Abs(last.BaselineOffset) > 0.0001f ? gap * Fixer.Script : gap; // 上下标的间距也会缩小到 2/3
            if (turn != 0) s.Rotation = turn;
            Fixer.Place(s, box, (line - Fixer.Baseline(s.TextFrame2.TextRange)) * a.Size, 0, 0); // 加了别的字体后基线会移动
            a.End = b.End;
            b.Shape.Delete();
        }

        /// <summary>转换出来的图片轮廓都是矩形，但有时和图片的位置差一两磅，画出来就错开了。换成标准的矩形。</summary>
        public static void SquarePictures(List<PPT.Shape> shapes)
        {
            foreach (PPT.Shape s in shapes)
                if (s.Type == Office.MsoShapeType.msoPicture && s.AutoShapeType == Office.MsoAutoShapeType.msoShapeNotPrimitive) s.AutoShapeType = Office.MsoAutoShapeType.msoShapeRectangle;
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
            bool[] photo = new bool[shapes.Count];
            RectangleF[] box = null;
            for (int i = 0; i < photo.Length; i++) photo[i] = shapes[i].Type == Office.MsoShapeType.msoPicture;
            Stopwatch clock = Stopwatch.StartNew();
            for (int i = shapes.Count - 1, tried = 0; i >= 0 && tried < 20 && clock.ElapsedMilliseconds < 3000; i--)
            {
                PPT.Shape p = shapes[i];
                if (!photo[i]) continue;
                if (box == null) box = shapes.ConvertAll<RectangleF>(delegate(PPT.Shape s) { return new RectangleF(s.Left, s.Top, s.Width, s.Height); }).ToArray();
                if (!Covers(box, photo, i)) continue;
                tried++;
                if (before == null) before = Render(slide);
                int z = p.ZOrderPosition;
                p.ZOrder(Office.MsoZOrderCmd.msoSendToBack);
                if (Same(before, Render(slide))) continue;
                if (z > slide.Shapes.Count / 2) // 从近的一头挪回去
                {
                    p.ZOrder(Office.MsoZOrderCmd.msoBringToFront);
                    while (p.ZOrderPosition > z) p.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
                }
                else while (p.ZOrderPosition < z) p.ZOrder(Office.MsoZOrderCmd.msoBringForward);
            }
        }

        static bool Covers(RectangleF[] box, bool[] photo, int index)
        {
            for (int i = 0; i < index; i++)
                if (!photo[i] && box[index].IntersectsWith(new RectangleF(box[i].Left, box[i].Top, box[i].Width + 0.01f, box[i].Height + 0.01f))) return true;
            return false;
        }

        /// <summary>
        /// 转换出来的形状，外框位置正确，里面的线条却偏了一点，偏移量随位置线性变化，最多约 0.5 磅。
        /// 折线的顶点应当紧贴外框，量出两者之差就知道偏了多少；曲线的控制点可能在框外，量不出来，按其他形状推算。
        /// </summary>
        public static void Settle(List<PPT.Shape> shapes)
        {
            List<PPT.Shape> all = new List<PPT.Shape>();
            List<float[]> known = new List<float[]>(); // 中心 x、y，偏移 x、y
            Dictionary<int, float[]> own = new Dictionary<int, float[]>();
            foreach (PPT.Shape s in shapes) if (s.Type == Office.MsoShapeType.msoFreeform && Math.Abs(s.Rotation) <= 0.01f) all.Add(s);
            Dictionary<int, float[]> spans = all.Count > 400 ? Spans((PPT.Slide)all[0].Parent) : null; // 逐个读顶点很慢，形状多时从文件里一次读出
            foreach (PPT.Shape s in all)
            {
                float[] span;
                if (spans != null)
                {
                    if (!spans.TryGetValue(s.Id, out span)) continue;
                    float l = s.Left, t = s.Top, w = s.Width, h = s.Height, ex = Slip(l + span[0] * w, l + span[1] * w, l, w), ey = Slip(t + span[2] * h, t + span[3] * h, t, h);
                    if (float.IsNaN(ex) || float.IsNaN(ey)) continue;
                    known.Add(own[s.Id] = new float[] { l + w / 2, t + h / 2, ex, ey });
                    continue;
                }
                int n = s.Nodes.Count;
                if (n < 2 || n > 200) continue;
                float x0 = float.MaxValue, y0 = float.MaxValue, x1 = float.MinValue, y1 = float.MinValue;
                for (int i = 1; i <= n; i++)
                {
                    Array p = (Array)s.Nodes[i].Points;
                    float x = Convert.ToSingle(p.GetValue(1, 1)), y = Convert.ToSingle(p.GetValue(1, 2));
                    x0 = Math.Min(x0, x); x1 = Math.Max(x1, x); y0 = Math.Min(y0, y); y1 = Math.Max(y1, y);
                }
                float dx = Slip(x0, x1, s.Left, s.Width), dy = Slip(y0, y1, s.Top, s.Height);
                if (float.IsNaN(dx) || float.IsNaN(dy)) continue;
                float[] d = new float[] { s.Left + s.Width / 2, s.Top + s.Height / 2, dx, dy };
                own[s.Id] = d; known.Add(d);
            }
            if (known.Count == 0) return;
            float[] fx = Line(known, 0, 2), fy = Line(known, 1, 3);
            foreach (PPT.Shape s in all)
            {
                float[] d;
                if (!own.TryGetValue(s.Id, out d))
                {
                    float cx = s.Left + s.Width / 2, cy = s.Top + s.Height / 2;
                    d = new float[] { cx, cy, fx[0] + fx[1] * cx, fy[0] + fy[1] * cy };
                }
                if (Math.Abs(d[2]) > 2 || Math.Abs(d[3]) > 2) continue; // 不像是转换误差
                if (Math.Abs(d[2]) > 0.002f) s.Left -= d[2];
                if (Math.Abs(d[3]) > 0.002f) s.Top -= d[3];
            }
        }

        // 顶点范围相对外框的偏移；两边不一致时返回 NaN。水平线和竖直线的外框有 1 像素厚，以左边、上边为准。
        static float Slip(float lo, float hi, float at, float size)
        {
            float a = lo - at, b = hi - (at + size);
            if (hi - lo < 0.01f) return a;
            return Math.Abs(a - b) < 0.02f ? (a + b) / 2 : float.NaN;
        }

        // 最小二乘直线，返回截距和斜率。位置太集中时只取平均值。
        // 每个形状的顶点在外框里占的范围：左、右、上、下，外框是 0 到 1
        static Dictionary<int, float[]> Spans(PPT.Slide slide)
        {
            Dictionary<int, float[]> r = new Dictionary<int, float[]>();
            try
            {
                foreach (XmlElement sp in Package.SlideXml(slide).SelectNodes("//*[local-name()='sp']"))
                {
                    XmlElement name = (XmlElement)sp.SelectSingleNode("*/*[local-name()='cNvPr']"), path = (XmlElement)sp.SelectSingleNode("*[local-name()='spPr']/*[local-name()='custGeom']/*[local-name()='pathLst']/*[local-name()='path']");
                    int id;
                    double w, h;
                    if (name == null || path == null || path.NextSibling != null || !int.TryParse(name.GetAttribute("id"), out id) || !Value(path, "w", out w) || !Value(path, "h", out h)) continue;
                    double x0 = double.MaxValue, y0 = double.MaxValue, x1 = double.MinValue, y1 = double.MinValue, x, y;
                    foreach (XmlElement p in path.SelectNodes(".//*[local-name()='pt']"))
                    {
                        if (!Value(p, "x", out x) || !Value(p, "y", out y)) { x0 = double.MaxValue; break; }
                        x0 = Math.Min(x0, x); x1 = Math.Max(x1, x); y0 = Math.Min(y0, y); y1 = Math.Max(y1, y);
                    }
                    if (x0 > x1) continue;
                    if (w <= 0) { w = 1; x0 = x1 = 0; }
                    if (h <= 0) { h = 1; y0 = y1 = 0; }
                    r[id] = new float[] { (float)(x0 / w), (float)(x1 / w), (float)(y0 / h), (float)(y1 / h) };
                }
            }
            catch (Exception) { return null; }
            return r;
        }

        static bool Value(XmlElement e, string name, out double v) { return double.TryParse(e.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out v); }

        static float[] Line(List<float[]> p, int x, int y)
        {
            double mx = 0, my = 0, xx = 0, xy = 0;
            foreach (float[] a in p) { mx += a[x] / p.Count; my += a[y] / p.Count; }
            foreach (float[] a in p) { xx += (a[x] - mx) * (a[x] - mx); xy += (a[x] - mx) * (a[y] - my); }
            double k = xx / p.Count > 100 ? xy / xx : 0;
            return new float[] { (float)(my - k * mx), (float)k };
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
