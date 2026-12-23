// PowerPoint 把转换记成两步撤销：先由它拆开（此时文字大小是乱的），再由插件修正，而且没有提供合并的办法。
// 这里在撤销或恢复停在中间那一步时，自动再走一步，用户按一次就回到原图。
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed class OneUndo : IDisposable
    {
        sealed class Step { public int Slide, Svg, Raw; public string Name; public bool Converted = true; }

        readonly PPT.Application app;
        readonly Func<bool> busy;
        readonly List<Step> steps = new List<Step>();
        readonly Timer timer = new Timer();
        readonly List<int[]> watch = new List<int[]>(); // 未转换的 SVG 的位置和编号；恢复时对象数量可能不变，但这个位置会换成别的对象
        int count = -1, slideId = -1;

        public OneUndo(PPT.Application app, Func<bool> busy)
        {
            this.app = app; this.busy = busy;
            timer.Interval = 60; timer.Tick += Tick;
        }

        /// <summary>记下一次转换：svg 是原图编号，其余是刚拆开、还没修正时那个对象的编号和名称。</summary>
        public void Add(int slide, int svg, int raw, string name)
        {
            if (raw == svg) return;
            steps.RemoveAll(delegate(Step x) { return x.Slide == slide && (x.Svg == svg || x.Raw == raw); }); // 编号会重复使用，旧记录已经失效
            Step s = new Step(); s.Slide = slide; s.Svg = svg; s.Raw = raw; s.Name = name;
            steps.Add(s);
            if (steps.Count > 50) steps.RemoveAt(0);
            count = -1; timer.Start();
        }

        void Tick(object sender, EventArgs e)
        {
            if (busy()) return;
            try
            {
                if (app.Windows.Count == 0) return;
                PPT.Slide s = app.ActiveWindow.View.Slide as PPT.Slide;
                if (s == null) return;
                int n = s.Shapes.Count, id = s.SlideID;
                bool same = n == count && id == slideId; // 什么都没变时不必细看
                foreach (int[] w in watch) if (same && s.Shapes[w[0]].Id != w[1]) same = false;
                if (same) return;
                count = n; slideId = id; watch.Clear();
                foreach (Step t in steps)
                {
                    if (t.Slide != id) continue;
                    int at = 0;
                    bool back = false;
                    PPT.Shape middle = null;
                    foreach (PPT.Shape x in s.Shapes)
                    {
                        int i = x.Id; at++;
                        if (i == t.Svg && Fixer.IsSvg(x)) { back = true; break; }
                        if (i == t.Raw) middle = x;
                    }
                    if (back) { t.Converted = false; watch.Add(new int[] { at, t.Svg }); continue; }
                    // 编号可能被用户新画的图形重用，所以名称也要一致。部件数这时读出来不准，不能用来比较
                    if (middle == null || middle.Name != t.Name || Combine.Marked(middle)) continue;
                    bool undo = t.Converted;
                    t.Converted = !undo; count = -1;
                    app.CommandBars.ExecuteMso(undo ? "Undo" : "RedoOrRepeat");
                    return;
                }
            }
            catch (COMException) { } // 放映、打印预览等状态下没有当前页
        }

        public void Dispose() { timer.Dispose(); steps.Clear(); }
    }
}
