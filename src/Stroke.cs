// 把线条的笔画变成轮廓，用 .NET Framework 自带的几何功能计算。
using System;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Windows.Media;
using System.Windows.Threading;

namespace PptSvgEditable
{
    sealed class Stroke
    {
        const int Budget = 2000, Most = 2000; // 每张图最多用的毫秒数；一条线最多的顶点数
        readonly Stopwatch used = new Stopwatch();

        /// <summary>同 Trace。成千上万段互相交叉的线算起来很慢，所以放在单独的线程里，超时就返回 null，不让 PowerPoint 卡住。</summary>
        public string Try(int vertices, string path, double weight, string cap, string join, double miter, double[] dash, double offset, double tolerance)
        {
            if (vertices > Most) return null;
            return Run(delegate() { return Trace(path, weight, cap, join, miter, dash, offset, tolerance); });
        }

        /// <summary>在单独的线程里计算，超时或出错时返回 null。</summary>
        public string Run(Func<string> work)
        {
            int left = Budget - (int)used.ElapsedMilliseconds;
            if (left <= 0) return null;
            string result = null;
            Thread t = new Thread(delegate()
            {
                try { result = work(); }
                catch (Exception) { result = null; } // 线程里的异常没有人接，会让 PowerPoint 退出
                finally { Dispatcher.CurrentDispatcher.InvokeShutdown(); }
            });
            t.IsBackground = true;
            used.Start();
            t.Start();
            bool done = t.Join(left);
            used.Stop();
            return done ? result : null;
        }

        /// <summary>返回笔画外轮廓的路径，没有内容时返回 null。</summary>
        /// <param name="tolerance">允许的误差，单位和路径坐标相同。</param>
        static string Trace(string path, double weight, string cap, string join, double miter, double[] dash, double offset, double tolerance)
        {
            Pen pen = new Pen(Brushes.Black, weight);
            pen.StartLineCap = pen.EndLineCap = pen.DashCap = cap == "round" ? PenLineCap.Round : cap == "square" ? PenLineCap.Square : PenLineCap.Flat;
            pen.LineJoin = join == "round" ? PenLineJoin.Round : join == "bevel" ? PenLineJoin.Bevel : PenLineJoin.Miter;
            pen.MiterLimit = Math.Max(1, miter);
            double sum = 0;
            foreach (double d in dash) sum += d;
            if (sum > 0)
            {
                DoubleCollection c = new DoubleCollection();
                for (int i = 0; i < dash.Length * (1 + dash.Length % 2); i++) c.Add(dash[i % dash.Length] / weight); // 以线宽为单位；个数为单数时重复一遍
                pen.DashStyle = new DashStyle(c, offset / weight);
            }
            Geometry g = Geometry.Parse(path).GetWidenedPathGeometry(pen, tolerance, ToleranceType.Absolute).GetOutlinedPathGeometry(tolerance, ToleranceType.Absolute);
            return g.IsEmpty() ? null : g.ToString(CultureInfo.InvariantCulture).TrimStart('F', '0', '1', ' ');
        }
    }
}
