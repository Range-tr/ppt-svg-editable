// 粘贴和拖入的 SVG 文件也由插件导入。PowerPoint 自己插入时会丢掉网页格式的文字、样式表里的颜色等内容，事后找不回来，
// 所以要在它读文件之前先换成它读得懂的写法。剪贴板里不是 SVG 时什么都不做。
using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Windows.Forms;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed class Incoming : IDisposable
    {
        [DllImport("user32.dll")] static extern bool IsClipboardFormatAvailable(uint format);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern uint RegisterClipboardFormat(string name);

        // ---------- 粘贴 ----------

        const uint DropFiles = 15, UnicodeText = 13;
        const string Data = "image/svg+xml"; // Inkscape 等软件复制图形时用的格式

        static readonly uint data = RegisterClipboardFormat(Data), office = RegisterClipboardFormat("Art::GVML ClipFormat");

        /// <summary>剪贴板里是不是 SVG 文件，或者别的软件复制的 SVG 图形。</summary>
        public static bool Waiting()
        {
            try { return IsClipboardFormatAvailable(DropFiles) ? Svgs(Clipboard.GetFileDropList()) != null : Drawing(); }
            catch (ExternalException) { return false; } // 别的程序正在使用剪贴板
        }

        // 从 Office 里复制的内容也带有这种格式，但它们本来就能原样粘贴
        static bool Drawing() { return IsClipboardFormatAvailable(data) && !IsClipboardFormatAvailable(office) && !IsClipboardFormatAvailable(UnicodeText); }

        /// <summary>取出剪贴板里的 SVG 文件；own 是为此新建的临时文件，用完要删掉。没有时返回 null。</summary>
        public static string[] Files(ref string own)
        {
            if (IsClipboardFormatAvailable(DropFiles)) return Svgs(Clipboard.GetFileDropList());
            if (!Drawing()) return null;
            MemoryStream m = Clipboard.GetData(Data) as MemoryStream;
            if (m == null) return null;
            byte[] all = m.ToArray();
            int n = all.Length;
            while (n > 0 && all[n - 1] == 0) n--; // 有的软件在末尾多写一个 0
            string to = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg");
            using (FileStream f = File.Create(to)) f.Write(all, 0, n);
            return new string[] { own = to };
        }

        // 全部是 SVG 文件时返回它们的路径
        static string[] Svgs(StringCollection files)
        {
            if (files == null || files.Count == 0) return null;
            string[] r = new string[files.Count];
            files.CopyTo(r, 0);
            foreach (string f in r) if (!(f.EndsWith(".svg", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".svgz", StringComparison.OrdinalIgnoreCase)) || !File.Exists(f)) return null;
            return r;
        }

        // ---------- 拖入 ----------

        [ComImport, Guid("00000122-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IOleDropTarget
        {
            [PreserveSig] int DragEnter(System.Runtime.InteropServices.ComTypes.IDataObject data, uint keys, long at, ref uint effect);
            [PreserveSig] int DragOver(uint keys, long at, ref uint effect);
            [PreserveSig] int DragLeave();
            [PreserveSig] int Drop(System.Runtime.InteropServices.ComTypes.IDataObject data, uint keys, long at, ref uint effect);
        }

        [DllImport("ole32.dll")] static extern int RegisterDragDrop(IntPtr h, IOleDropTarget t);
        [DllImport("ole32.dll")] static extern int RevokeDragDrop(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr GetProp(IntPtr h, string name);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] static extern bool EnumThreadWindows(uint thread, WindowProc f, IntPtr l);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, WindowProc f, IntPtr l);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        delegate bool WindowProc(IntPtr h, IntPtr l);

        const string Registered = "OleDropTargetInterface"; // 系统把窗口登记的拖放接口存在这个属性里

        /// <summary>编辑幻灯片的窗口的类名。</summary>
        public static bool Pane(string name) { return name == "mdiClass" || name == "paneClassDC"; }

        readonly PPT.Application app;
        readonly Dictionary<IntPtr, Target> targets = new Dictionary<IntPtr, Target>();
        readonly Timer later = new Timer();
        int left; // 还要再看几次
        readonly PPT.EApplication_WindowActivateEventHandler activated;
        readonly PPT.EApplication_WindowSelectionChangeEventHandler selected;

        /// <param name="also">切换窗口或者选中别的对象时一并调用。</param>
        public Incoming(PPT.Application app, MethodInvoker also)
        {
            this.app = app;
            later.Interval = 700; later.Tick += delegate { if (--left <= 0) later.Stop(); Watch(); };
            activated = delegate { Watch(); also(); left = 6; later.Start(); }; // 刚打开的窗口稍后才登记好拖放
            selected = delegate { Watch(); also(); };
            app.WindowActivate += activated;
            app.WindowSelectionChange += selected;
            Watch(); left = 6; later.Start();
        }

        // 每个编辑窗口都有自己的拖放接口，新打开的窗口也要接上
        void Watch()
        {
            try
            {
                if (app.Windows.Count == 0) return;
                foreach (IntPtr h in new List<IntPtr>(targets.Keys)) if (!IsWindow(h)) targets.Remove(h);
                EnumThreadWindows(GetCurrentThreadId(), delegate(IntPtr top, IntPtr m) { return EnumChildWindows(top, delegate(IntPtr h, IntPtr l)
                {
                    StringBuilder name = new StringBuilder(64);
                    GetClassName(h, name, 64);
                    if (Pane(name.ToString())) Take(h);
                    return true;
                }, IntPtr.Zero) || true; }, IntPtr.Zero);
            }
            catch (COMException) { } // 放映、打印预览等状态下没有编辑窗口
        }

        void Take(IntPtr h)
        {
            IntPtr now = GetProp(h, Registered);
            Target t;
            if (now == IntPtr.Zero || targets.TryGetValue(h, out t) && t.Self == now) return;
            IOleDropTarget real = Marshal.GetObjectForIUnknown(now) as IOleDropTarget;
            if (real == null || real is Target || RevokeDragDrop(h) != 0) return;
            t = new Target(real);
            if (RegisterDragDrop(h, t) != 0) { RegisterDragDrop(h, real); return; }
            t.Self = GetProp(h, Registered);
            targets[h] = t;
        }

        public void Dispose()
        {
            later.Dispose();
            try { app.WindowActivate -= activated; app.WindowSelectionChange -= selected; } catch (COMException) { }
            foreach (KeyValuePair<IntPtr, Target> t in targets)
                if (IsWindow(t.Key) && GetProp(t.Key, Registered) == t.Value.Self && RevokeDragDrop(t.Key) == 0) RegisterDragDrop(t.Key, t.Value.Real);
            targets.Clear();
        }

        // 一切照旧转给 PowerPoint，只在放下 SVG 文件时换成改写过的文件，位置、撤销等都由它自己处理
        [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
        sealed class Target : StandardOleMarshalObject, IOleDropTarget
        {
            public readonly IOleDropTarget Real;
            public IntPtr Self;
            public Target(IOleDropTarget real) { Real = real; }

            public int DragEnter(System.Runtime.InteropServices.ComTypes.IDataObject data, uint keys, long at, ref uint effect) { return Real.DragEnter(data, keys, at, ref effect); }
            public int DragOver(uint keys, long at, ref uint effect) { return Real.DragOver(keys, at, ref effect); }
            public int DragLeave() { return Real.DragLeave(); }

            public int Drop(System.Runtime.InteropServices.ComTypes.IDataObject data, uint keys, long at, ref uint effect)
            {
                DataObject mine = null;
                try { mine = Better(data); } catch (Exception) { } // 出错时照原样放下
                if (mine == null) return Real.Drop(data, keys, at, ref effect);
                uint allowed = effect, step = effect;
                Real.DragLeave();
                Real.DragEnter(mine, keys, at, ref step); step = allowed;
                Real.DragOver(keys, at, ref step);
                return Real.Drop(mine, keys, at, ref effect);
            }

            static DataObject Better(System.Runtime.InteropServices.ComTypes.IDataObject data)
            {
                DataObject d = new DataObject(data);
                if (!d.ContainsFileDropList()) return null;
                string[] files = Svgs(d.GetFileDropList());
                if (files == null) return null;
                bool any = false;
                StringCollection list = new StringCollection();
                foreach (string f in files) { string plain = Paint.Plain(f); if (plain != null) any = true; list.Add(plain ?? f); } // 临时文件由 Package.Tidy 删除：PowerPoint 可能稍后才读
                if (!any) return null;
                DataObject r = new DataObject();
                r.SetFileDropList(list);
                return r;
            }
        }
    }
}
