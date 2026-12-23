// 图片在页面上的旋转、翻转和裁剪。
// PowerPoint 转换这样的图片时位置会算错，所以先转换一份摆正的副本，再把结果变到原来的位置。
using System;
using System.Collections.Generic;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed class Pose
    {
        float cx, cy, angle;            // 图片外框的中心和旋转角度
        bool flipX, flipY;
        float left, top, width, height; // 摆正后整张图（含裁掉的部分）的位置

        /// <summary>图片没有旋转、翻转或裁剪时返回 null。</summary>
        public static Pose Of(PPT.Shape g)
        {
            PPT.PictureFormat f = g.PictureFormat;
            bool crop = Math.Abs(f.CropLeft) + Math.Abs(f.CropRight) + Math.Abs(f.CropTop) + Math.Abs(f.CropBottom) > 0.01f;
            Pose p = new Pose();
            p.angle = g.Rotation;
            p.flipX = g.HorizontalFlip == Office.MsoTriState.msoTrue; p.flipY = g.VerticalFlip == Office.MsoTriState.msoTrue;
            if (!crop && !p.flipX && !p.flipY && Math.Abs(p.angle) < 0.01f) return null;
            p.cx = g.Left + g.Width / 2; p.cy = g.Top + g.Height / 2;
            p.left = g.Left; p.top = g.Top; p.width = g.Width; p.height = g.Height;
            if (crop)
            {
                Office.Crop c = f.Crop;
                p.width = c.PictureWidth; p.height = c.PictureHeight;
                p.left = p.cx + c.PictureOffsetX - p.width / 2; p.top = p.cy + c.PictureOffsetY - p.height / 2;
            }
            return p;
        }

        /// <summary>摆正后整张图的位置。裁掉的部分也会转换出来，由用户决定去留。</summary>
        public void Whole(ref float l, ref float t, ref float w, ref float h) { l = left; t = top; w = width; h = height; }

        /// <summary>把转换出来的对象整体翻转、旋转到图片原来的样子。</summary>
        public List<PPT.Shape> Restore(PPT.Slide slide, List<PPT.Shape> shapes)
        {
            if (shapes.Count == 0 || (!flipX && !flipY && Math.Abs(angle) < 0.01f)) return shapes;
            PPT.Shape all = shapes.Count == 1 ? shapes[0] : Arrange.Range(slide, shapes).Group();
            double x = all.Left + all.Width / 2 - cx, y = all.Top + all.Height / 2 - cy;
            if (flipX) { all.Flip(Office.MsoFlipCmd.msoFlipHorizontal); x = -x; }
            if (flipY) { all.Flip(Office.MsoFlipCmd.msoFlipVertical); y = -y; }
            double a = angle * Math.PI / 180;
            all.Rotation = (all.Rotation + angle) % 360;
            all.Left = (float)(cx + x * Math.Cos(a) - y * Math.Sin(a) - all.Width / 2);
            all.Top = (float)(cy + x * Math.Sin(a) + y * Math.Cos(a) - all.Height / 2);
            if (shapes.Count == 1) return shapes;
            List<PPT.Shape> r = new List<PPT.Shape>();
            foreach (PPT.Shape s in all.Ungroup()) r.Add(s);
            return r;
        }
    }
}
