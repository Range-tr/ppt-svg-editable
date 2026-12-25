// 一个图形由几块重叠的部分组成时（例如线段连着圆点），SVG 默认重叠处照样填满，PowerPoint 却会挖空。
// 这里找出这样的图形，换成合并以后的外轮廓。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows.Media;
using System.Xml;

namespace PptSvgEditable
{
    sealed partial class Paint
    {
        void Fuse()
        {
            List<XmlElement> found = new List<XmlElement>();
            Dictionary<string, string> made = new Dictionary<string, string>(); // 路径 → 合并以后的，null 表示不用换
            foreach (XmlElement e in doc.SelectNodes("//*[local-name()='path' or local-name()='polygon' or local-name()='polyline'][not(ancestor::*[local-name()='defs' or local-name()='symbol' or local-name()='clipPath' or local-name()='mask' or local-name()='marker' or local-name()='pattern'])]"))
            {
                if (e.NamespaceURI != Svg || Style(e, "fill") == "none" || Style(e, "fill-rule") == "evenodd") continue;
                string d = Edge(e);
                if (!made.ContainsKey(d)) { if (!Overlaps(d)) continue; made.Add(d, null); }
                found.Add(e);
            }
            if (found.Count == 0) return;
            List<string> all = new List<string>(made.Keys);
            bool late = false;
            new Stroke().Run(delegate()
            {
                foreach (string d in all)
                {
                    string r = Whole(d);
                    lock (made) { if (late) return ""; made[d] = r; }
                }
                return "";
            });
            lock (made) late = true; // 超时的话，已经算好的照样用
            foreach (XmlElement e in found)
            {
                string d = made[Edge(e)];
                if (d == null) continue;
                XmlElement x = Redraw(e, d);
                foreach (string name in new string[] { "clip-path", "mask" }) if (e.HasAttribute(name)) x.SetAttribute(name, e.GetAttribute(name));
                e.ParentNode.InsertBefore(x, e);
                if ((Style(e, "stroke") ?? "none") == "none") e.ParentNode.RemoveChild(e);
                else { SetStyle(x, "stroke", "none"); SetStyle(e, "fill", "none"); } // 边线还是原来的样子
                changed = true;
            }
        }

        // 粗略判断会不会有重叠：两块的绕向相同、范围相交，或者自己绕了不止一圈
        static bool Overlaps(string d)
        {
            if (d.Length > 300000) return false;
            List<double[]> boxes = new List<double[]>(); // 左、上、右、下、有向面积
            foreach (string part in d.Split(new char[] { 'M' }, StringSplitOptions.RemoveEmptyEntries))
            {
                double[] v = Outline.Numbers(part);
                double[] b = { double.MaxValue, double.MaxValue, double.MinValue, double.MinValue, 0 };
                List<double[]> sides = new List<double[]>();
                for (int i = 0; i + 1 < v.Length; i += 2)
                {
                    int n = i + 3 < v.Length ? i + 2 : 0;
                    b[0] = Math.Min(b[0], v[i]); b[1] = Math.Min(b[1], v[i + 1]); b[2] = Math.Max(b[2], v[i]); b[3] = Math.Max(b[3], v[i + 1]);
                    b[4] += (v[i] * v[n + 1] - v[n] * v[i + 1]) / 2;
                    if (v[n] != v[i] || v[n + 1] != v[i + 1]) sides.Add(new double[] { v[n] - v[i], v[n + 1] - v[i + 1] });
                }
                if (sides.Count < 3 || Math.Abs(b[4]) < 1e-6 * (b[2] - b[0]) * (b[3] - b[1])) continue; // 没有面积
                double turn = 0;
                for (int i = 0; i < sides.Count; i++)
                {
                    double[] p = sides[i], q = sides[(i + 1) % sides.Count];
                    turn += Math.Atan2(p[0] * q[1] - p[1] * q[0], p[0] * q[0] + p[1] * q[1]);
                }
                if (Math.Abs(turn) > 3 * Math.PI) return true;
                boxes.Add(b);
            }
            if (boxes.Count > 3000) return false;
            for (int i = 0; i < boxes.Count; i++)
                for (int j = i + 1; j < boxes.Count; j++)
                {
                    double[] a = boxes[i], b = boxes[j];
                    if (a[4] > 0 == b[4] > 0 && a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3]) return true;
                }
            return false;
        }

        // 合并以后的外轮廓。两种填法的面积一样时返回 null
        static string Whole(string d)
        {
            Geometry g = Geometry.Parse("F1" + d), holes = Geometry.Parse("F0" + d);
            double close = Math.Max(g.Bounds.Width, g.Bounds.Height) / 20000;
            double area = g.GetArea(close, ToleranceType.Absolute);
            if (area - holes.GetArea(close, ToleranceType.Absolute) < area / 500) return null;
            PathGeometry r = g.GetOutlinedPathGeometry(close, ToleranceType.Absolute);
            return r.IsEmpty() ? null : r.ToString(CultureInfo.InvariantCulture).TrimStart('F', '0', '1', ' ');
        }
    }
}
