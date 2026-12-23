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
        sealed class Step { public int Slide, Svg, Raw, Tries; public string Copy, Name; public bool Converted = true; public HashSet<int> Made; }

        readonly PPT.Application app;
        readonly Func<bool> busy;
        readonly List<Step> steps = new List<Step>();
        readonly Timer timer = new Timer();
        readonly List<int[]> watch = new List<int[]>(); // 未转换的 SVG 的位置和编号；恢复时对象数量可能不变，但这个位置会换成别的对象
        int count = -1, slideId = -1;
        bool stepping;

        /// <summary>正在补走一步撤销或恢复。这时 PowerPoint 还没有做完，不能再给它别的命令。</summary>
        public bool Stepping { get { return stepping; } }

        public OneUndo(PPT.Application app, Func<bool> busy)
        {
            this.app = app; this.busy = busy;
            timer.Interval = 60; timer.Tick += Tick;
        }

        /// <summary>记下一次转换：svg 是原图编号，copy 是用来转换的副本的名称（没有副本时为空），raw 和 name 是刚拆开、还没修正时那个对象的编号和名称。
        /// made 是导入文件后拆出来的对象；拆分幻灯片上原有的图片时为 null。</summary>
        public void Add(int slide, int svg, string copy, int raw, string name, List<PPT.Shape> made)
        {
            if (raw == svg && copy == null) return;
            steps.RemoveAll(delegate(Step x) { return x.Slide == slide && (x.Svg == svg || x.Raw == raw); }); // 编号会重复使用，旧记录已经失效
            Step s = new Step(); s.Slide = slide; s.Svg = svg; s.Copy = copy; s.Raw = raw; s.Name = name;
            if (made != null) { s.Made = new HashSet<int>(); foreach (PPT.Shape x in made) s.Made.Add(x.Id); }
            steps.Add(s);
            if (steps.Count > 50) steps.RemoveAt(0);
            count = -1; timer.Start();
        }

        void Tick(object sender, EventArgs e)
        {
            if (stepping || busy()) return;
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
                    bool back = false, half = false, made = t.Made == null;
                    PPT.Shape middle = null;
                    foreach (PPT.Shape x in s.Shapes)
                    {
                        int i = x.Id; at++;
                        if (i == t.Svg && Fixer.IsSvg(x)) { back = true; watch.Add(new int[] { at, t.Svg }); }
                        else if (t.Copy != null && Fixer.IsSvg(x) && x.Name == t.Copy) half = true; // 副本已经放上去，但还没有拆开
                        if (i == t.Raw) middle = x;
                        if (!made && t.Made.Contains(i)) made = true;
                    }
                    if (middle != null && (middle.Name != t.Name || Combine.Marked(middle))) middle = null;
                    if (middle == null && !half) { t.Converted = !back && made; t.Tries = 0; continue; } // 停在原图（导入文件时是还没有这张图）或者最终结果
                    // 编号可能被用户新画的图形重用，所以名称也要一致。部件数这时读出来不准，不能用来比较
                    if (++t.Tries > 3) continue; // 中间最多两步，再多说明撤销没有起作用
                    count = -1;
                    stepping = true;
                    try { app.CommandBars.ExecuteMso(t.Converted ? "Undo" : "RedoOrRepeat"); }
                    finally { stepping = false; }
                    return;
                }
            }
            catch (COMException) { } // 放映、打印预览等状态下没有当前页
        }

        public void Dispose() { timer.Dispose(); steps.Clear(); }
    }
}
