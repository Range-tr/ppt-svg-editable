// PowerPoint 转换图片时不理会裁剪区域、preserveAspectRatio 和省略的宽高：
// 圆形窗口里的照片会露出整张，比例不同的会被拉伸。这里先算好图片真正显示的范围，把外面的部分去掉。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        /// <summary>返回 false 表示图片整个在裁剪区域外面，已经去掉。</summary>
        bool Window(XmlElement e, Affine space, Region region)
        {
            double x = Get(e, "x", 0), y = Get(e, "y", 0), w = Unit(e.GetAttribute("width")), h = Unit(e.GetAttribute("height"));
            string ratio = e.GetAttribute("preserveAspectRatio").Replace("defer", "").Trim();
            Size size = Pixels(e);
            if (size.IsEmpty) return true; // 不是能读的图片
            if (w <= 0) w = h > 0 ? h * size.Width / size.Height : size.Width; // 省略宽高时用图片自己的
            if (h <= 0) h = w * size.Height / size.Width;
            // 图片画在哪里（full），露出来的是哪一块（part）
            double[] full = { x, y, w, h }, part = { x, y, x + w, y + h };
            double k = Math.Min(w / size.Width, h / size.Height), most = Math.Max(w / size.Width, h / size.Height);
            if (ratio != "none" && most / k > 1.002)
            {
                if (ratio.Contains("slice")) k = most;
                Affine at = Fit(new double[] { 0, 0, size.Width, size.Height }, w, h, ratio);
                full = new double[] { x + at.E, y + at.F, size.Width * k, size.Height * k };
                part = new double[] { Math.Max(x, full[0]), Math.Max(y, full[1]), Math.Min(x + w, full[0] + full[2]), Math.Min(y + h, full[1] + full[3]) };
            }
            List<PointF[]> edge = null;
            if (region != null && Math.Abs(space.Det) > 1e-12)
            {
                int where = region.Holds(space, part[0], part[1], part[2], part[3], Math.Max(w, h) / 1000);
                if (where < 0) { e.ParentNode.RemoveChild(e); changed = true; return false; }
                if (where == 0)
                {
                    double[] box;
                    edge = region.Lines(space, out box);
                    part = new double[] { Math.Max(part[0], box[0]), Math.Max(part[1], box[1]), Math.Min(part[2], box[2]), Math.Min(part[3], box[3]) };
                    if (part[2] <= part[0] || part[3] <= part[1]) { e.ParentNode.RemoveChild(e); changed = true; return false; }
                    if (edge.Count == 1 && Straight(edge[0], box)) // 矩形的，切掉外面就行。像素很小时按整个像素切，图片不会变模糊
                    {
                        edge = null;
                        double px = full[2] / size.Width, py = full[3] / size.Height;
                        if (Math.Max(px, py) * Math.Sqrt(Math.Abs(space.Det)) < 25 * Fine())
                            part = new double[] { full[0] + Math.Floor((part[0] - full[0]) / px + 0.05) * px, full[1] + Math.Floor((part[1] - full[1]) / py + 0.05) * py,
                                full[0] + Math.Ceiling((part[2] - full[0]) / px - 0.05) * px, full[1] + Math.Ceiling((part[3] - full[1]) / py - 0.05) * py };
                    }
                }
            }
            double pw = part[2] - part[0], ph = part[3] - part[1];
            bool same = edge == null && Math.Abs(pw - full[2]) < full[2] / 1000 && Math.Abs(ph - full[3]) < full[3] / 1000;
            if (!same && !Picture(e, delegate(Bitmap from)
            {
                // 保持原来的精细程度；小图放大一些，斜的边缘才平滑
                double dx = size.Width / full[2], dy = size.Height / full[3], big = Math.Max(pw * dx, ph * dy), up = big > 3000 ? 3000 / big : edge == null && Even((part[0] - full[0]) * dx, (part[1] - full[1]) * dy, pw * dx, ph * dy) ? 1 : Math.Max(1, Math.Min(8, Math.Floor((edge != null ? 1200 : 600) / big)));
                int tw = Math.Max(1, (int)Math.Round(pw * dx * up)), th = Math.Max(1, (int)Math.Round(ph * dy * up));
                return Cut(from, tw, th, new RectangleF((float)((part[0] - full[0]) * dx), (float)((part[1] - full[1]) * dy), (float)(pw * dx), (float)(ph * dy)), edge, part);
            })) return true;
            if (same && ratio == "none" && e.HasAttribute("width") && e.HasAttribute("height")) return true;
            e.SetAttribute("x", Text(part[0])); e.SetAttribute("y", Text(part[1])); e.SetAttribute("width", Text(pw)); e.SetAttribute("height", Text(ph));
            e.SetAttribute("preserveAspectRatio", "none");
            changed = true;
            return true;
        }

        // 正好在像素的边界上，不用放大
        static bool Even(params double[] at)
        {
            foreach (double v in at) if (Math.Abs(v - Math.Round(v)) > 0.05) return false;
            return true;
        }

        static bool Straight(PointF[] at, double[] box)
        {
            if (at.Length != 4) return false;
            foreach (PointF p in at)
                if (Math.Min(Math.Abs(p.X - box[0]), Math.Abs(p.X - box[2])) > (box[2] - box[0]) / 10000 || Math.Min(Math.Abs(p.Y - box[1]), Math.Abs(p.Y - box[3])) > (box[3] - box[1]) / 10000) return false;
            return true;
        }

        static Bitmap Cut(Bitmap from, int w, int h, RectangleF part, List<PointF[]> edge, double[] box)
        {
            Bitmap to = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(to))
            using (ImageAttributes a = new ImageAttributes())
            {
                a.SetWrapMode(WrapMode.TileFlipXY); // 否则边上一圈会半透明
                g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.PixelOffsetMode = PixelOffsetMode.Half;
                g.DrawImage(from, new Rectangle(0, 0, w, h), part.X, part.Y, part.Width, part.Height, GraphicsUnit.Pixel, a);
            }
            if (edge == null) return to;
            using (to)
            using (GraphicsPath p = new GraphicsPath(FillMode.Winding))
            {
                foreach (PointF[] f in edge)
                {
                    PointF[] q = new PointF[f.Length];
                    for (int i = 0; i < f.Length; i++) q[i] = new PointF((float)((f[i].X - box[0]) / (box[2] - box[0]) * w), (float)((f[i].Y - box[1]) / (box[3] - box[1]) * h));
                    if (q.Length > 2) p.AddPolygon(q);
                }
                Bitmap r = new Bitmap(w, h, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(r))
                using (TextureBrush b = new TextureBrush(to))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias; g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.FillPath(b, p);
                }
                return r;
            }
        }

        // 内嵌图片的像素大小，只读文件头
        static Size Pixels(XmlElement e)
        {
            byte[] b = Embedded(e);
            if (b == null) return System.Drawing.Size.Empty;
            try { using (Image i = Image.FromStream(new System.IO.MemoryStream(b), false, false)) return i.Size; }
            catch (ArgumentException) { return System.Drawing.Size.Empty; }
        }
    }
}
