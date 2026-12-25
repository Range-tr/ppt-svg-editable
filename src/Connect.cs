// 插件入口：功能区按钮，以及调用 PowerPoint 自带的 SVG 转换并修复结果。
using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

[assembly: AssemblyTitle("PptSvgEditable")]
[assembly: AssemblyProduct("PPT SVG Editable")]
[assembly: AssemblyDescription("Turns SVG pictures into editable PowerPoint objects")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.2.0.0")]

namespace PptSvgEditable
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app, int mode, [MarshalAs(UnmanagedType.IDispatch)] object addIn, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F"), ProgId("PptSvgEditable.Connect"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : StandardOleMarshalObject /* 外部调用一律回到 PowerPoint 主线程 */, IDTExtensibility2, Office.IRibbonExtensibility
    {
        PPT.Application app;
        Timer timer;
        Confirm confirm;
        readonly Queue<int> queue = new Queue<int>();
        PPT.Slide slide;
        HashSet<int> before;
        readonly HashSet<int> done = new HashSet<int>();
        int current, source, idle, failed; // source：用改写过的副本转换时，原图的编号
        Paint paint;
        Pose pose;           // 图片旋转、翻转或裁剪过时，先按没有变动的样子转换，再变回去
        string copied; // 副本的名称，撤销时靠它认出中间步骤
        float fl, ft, fw, fh, dx, dy;
        OneUndo undo;
        Shortcuts shortcuts;
        Incoming incoming;
        Office.IRibbonUI ribbon;
        string widths; // 由插件组合成的 SVG 里用到的线宽
        string dots; // 由插件组合成的 SVG 里，哪些形状是合并过的点
        string[] texts; // 由插件组合成的 SVG 里每段文字的原文
        byte[] look; // 转换前的画面，用来判断转换后有没有偏移

        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr h);

        public void OnConnection(object a, int mode, object addIn, ref Array custom) 
        {
            app = (PPT.Application)a; Lang.Init(app);
            // 让脚本和宏也能调用：Application.COMAddIns("PptSvgEditable.Connect").Object.ConvertSelection
            Office.COMAddIn self = addIn as Office.COMAddIn;
            if (self != null) self.Object = this;
            undo = new OneUndo(app, delegate { return timer != null; });
            shortcuts = new Shortcuts(app, delegate(int i) { if (i == Shortcuts.Paste) Paste(); else if (i == Shortcuts.CombineToSvg) OnCombine(null); else OnConvert(null); });
            incoming = new Incoming(app, delegate { if (grey && !Incoming.Waiting()) Refresh(); });
            if (ribbon != null) ribbon.Invalidate();
            Package.Tidy();
        }

        /// <summary>供脚本和宏调用。转换是异步的，等 Busy 变为 false 即完成。</summary>
        public void ConvertSelection() { OnConvert(null); }
        public void CombineSelection() { OnCombine(null); }
        public bool Busy { get { return timer != null || (undo != null && undo.Stepping); } }
        public string Bits { get { return (IntPtr.Size * 8).ToString(); } }

        public void OnDisconnection(int mode, ref Array custom)
        {
            Stop();
            if (undo != null) { undo.Dispose(); undo = null; }
            if (shortcuts != null) { shortcuts.Dispose(); shortcuts = null; }
            if (incoming != null) { incoming.Dispose(); incoming = null; }
            app = null;
        }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Stop(); }

        // 文字都由 OnLabel、OnTip、OnSupertip 提供，切换语言后马上生效
        public string GetCustomUI(string id)
        {
            return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbon'><commands><command idMso='Paste' onAction='OnPaste'/><command idMso='PasteGalleryMini' getEnabled='OnOthers'/></commands><ribbon><tabs>"
                + "<tab id='pseTab' getLabel='OnLabel'><group id='pseConvert' getLabel='OnLabel'>"
                + Button("pseImport", "import", "OnImport") + Button("pseMake", "make", "OnConvert") + Button("pseCombine", "combine", "OnCombine")
                + "</group><group id='pseSelect' getLabel='OnLabel'>"
                + Button("pseAlike", "similar", "OnAlike") + Button("pseList", "list", "OnList")
                + "</group><group id='pseSettings' getLabel='OnLabel'>"
                + Button("pseKeys", "keys", "OnKeys")
                + "<menu id='pseLang' " + Look("lang") + ">" + Choice("pseLangAuto") + Choice("pseLangZh") + Choice("pseLangEn") + "</menu>" + Button("pseUpdate", "update", "OnUpdate")
                + "</group></tab></tabs></ribbon>" + Menus() + "</customUI>";
        }

        static string Look(string icon) { return "size='large' tag='" + icon + "' getImage='OnImage' getLabel='OnLabel' getScreentip='OnTip' getSupertip='OnSupertip'"; }
        static string Button(string id, string icon, string action) { return "<button id='" + id + "' " + Look(icon) + " onAction='" + action + "'/>"; }
        static string Choice(string id) { return "<toggleButton id='" + id + "' getLabel='OnLabel' getPressed='OnLangNow' onAction='OnLang'/>"; }

        public string OnLabel(Office.IRibbonControl c)
        {
            switch (c.Id)
            {
                case "pseTab": return Lang.Title;
                case "pseConvert": return Lang.T("转换", "Convert");
                case "pseSelect": return Lang.T("选择", "Select");
                case "pseSettings": return Lang.T("设置", "Settings");
                case "pseImport": return Lang.T("导入 SVG", "Import SVG");
                case "pseMake": return Lang.T("转为可编辑", "Make Editable");
                case "pseCombine": return Lang.T("组合为 SVG", "Combine to SVG");
                case "pseAlike": return Lang.T("选择同类", "Select Similar");
                case "pseList": return Lang.T("对象列表", "Object List");
                case "pseKeys": return Lang.T("设置 快捷键", "Shortcuts");
                case "pseLang": return Lang.T("语言 Language", "Language 语言"); // 两种文字都写上，看不懂当前语言时也能找到
                case "pseLangAuto": return Lang.T("跟随 PowerPoint", "Same as PowerPoint");
                case "pseUpdate": return Lang.T("检查更新", "Check for Updates");
                case "pseLangZh": return "中文";
                case "pseLangEn": return "English";
            }
            return Lang.T("粘贴 SVG", "Paste SVG"); // 各个右键菜单里的
        }

        // 提示的标题，写上当前的快捷键
        public string OnTip(Office.IRibbonControl c)
        {
            int key = c.Id == "pseMake" ? Shortcuts.MakeEditable : c.Id == "pseCombine" ? Shortcuts.CombineToSvg : -1;
            return OnLabel(c) + (key < 0 || shortcuts == null ? "" : " (" + shortcuts.Text(key) + ")");
        }

        public string OnSupertip(Office.IRibbonControl c)
        {
            switch (c.Id)
            {
                case "pseImport": return Lang.T("选择 SVG 文件，作为一张完整的图片插入本页。直接粘贴或拖入 SVG 文件，效果相同。要修改时，选中图片再点“转为可编辑”。",
                    "Pick SVG files and insert each as one picture. Pasting SVG files or dragging them in does the same. To change a picture, select it and choose Make Editable.");
                case "pseMake": return Lang.T("转换选中的 SVG。如果已经用 PPT 自带的“转换为形状”转换过、文字变得很大，选中它再点击也可以修复。",
                    "Convert the selected SVG. Also repairs text that became far too large after PowerPoint's own Convert to Shape.");
                case "pseCombine": return Lang.T("把拆开的图重新组合成一张 SVG，方便整体移动和缩放，文字和线条会一起变。选中图里任意一个对象即可；选中多个对象时，只组合选中的部分。需要修改时再点“转为可编辑”。",
                    "Turn the pieces back into one SVG picture, so that text and lines scale with it. Select any one object of the figure, or several objects to combine only those. Use Make Editable to split it again.");
                case "pseAlike": return Lang.T("先选中一个对象再点击，选中本页所有同类对象。文字按字号和颜色匹配，线条和形状按颜色和粗细匹配。",
                    "Select one object first. Text is matched by size and color; lines and shapes by color and weight.");
                case "pseList": return Lang.T("列出本页全部对象，点名称即可选中，适合太小或重叠的对象。", "List every object on this slide; click a name to select it. Handy for tiny or overlapping objects.");
                case "pseKeys": return Lang.T("查看和修改“转为可编辑”和“组合为 SVG”的快捷键。", "See and change the shortcuts for Make Editable and Combine to SVG.");
                case "pseLang": return Lang.T("选择这个插件的界面语言。默认和 PowerPoint 的界面语言一致。", "Choose the language of this add-in. By default it follows the language of PowerPoint.");
                case "pseUpdate": return Lang.T("看看 GitHub 上有没有新版本，有的话可以直接安装。只有点击这里时才会联网。当前版本：", "Look for a newer version on GitHub and install it from here. The add-in goes online only when you click this. Installed version: ") + Update.Current;
            }
            return "";
        }

        public void OnUpdate(Office.IRibbonControl c) { Guard(delegate { Update.Show(new IntPtr(app.HWND)); }); }

        public bool OnLangNow(Office.IRibbonControl c) { return Lang.Choice == LangOf(c); }
        static string LangOf(Office.IRibbonControl c) { return c.Id == "pseLangZh" ? "zh" : c.Id == "pseLangEn" ? "en" : ""; }
        public void OnLang(Office.IRibbonControl c, bool pressed)
        {
            Guard(delegate { Lang.Set(app, LangOf(c)); if (ribbon != null) ribbon.Invalidate(); });
        }

        // 右键菜单：剪贴板里是 SVG 时，多一项“粘贴 SVG”，原来的粘贴选项变灰。
        // 原来的选项不能放进自定义的菜单里改，否则里面的各项会一直消失
        string Menus()
        {
            if (app == null) return "";
            string s = "";
            foreach (string id in new string[] { "Frame", "Shape", "ShapeFreeform", "ShapeConnector", "Picture", "Graphic", "ObjectsGroup", "TextEdit", "Spell", "Table", "TableWhole", "3DModel" })
            {
                try { app.CommandBars.GetVisibleMso("ContextMenu" + id); } catch (Exception) { continue; } // 这个版本的 PowerPoint 没有这种菜单。写进去会让整个选项卡加载失败
                s += "<contextMenu idMso='ContextMenu" + id + "'><button id='psePaste" + id + "' insertBeforeMso='PasteGalleryMini' getLabel='OnLabel' imageMso='Paste' getVisible='OnFiles' onAction='OnPasteHere'/></contextMenu>";
            }
            return s == "" ? s : "<contextMenus>" + s + "</contextMenus>";
        }
        public bool OnFiles(Office.IRibbonControl c) { Refresh(); return Incoming.Waiting(); } // 每次打开菜单都会问一遍
        void Refresh() { if (ribbon != null) ribbon.InvalidateControlMso("PasteGalleryMini"); }
        public bool OnOthers(Office.IRibbonControl c) { grey = Incoming.Waiting(); return !grey; }
        bool grey; // 原来的粘贴选项现在是灰的
        public void OnPasteHere(Office.IRibbonControl c) { Paste(); }
        public void OnPaste(Office.IRibbonControl c, ref bool cancel)
        {
            // 功能区的“粘贴”拦不住：PowerPoint 先粘贴，再通知插件。是 SVG 就撤掉刚粘贴的这份，换成由插件导入
            cancel = false;
            if (!Incoming.Waiting()) return;
            Guard(delegate
            {
                PPT.Slide s = app.ActiveWindow.View.Slide as PPT.Slide;
                PPT.Selection sel = app.ActiveWindow.Selection;
                if (s == null || timer != null || sel.Type != PPT.PpSelectionType.ppSelectionShapes) return;
                foreach (PPT.Shape x in sel.ShapeRange) if (!Fixer.IsSvg(x)) return;
                int n = s.Shapes.Count - sel.ShapeRange.Count, wait = 0;
                Timer t = new Timer();
                t.Interval = 30;
                t.Tick += delegate
                {
                    if (wait == 0) app.CommandBars.ExecuteMso("Undo");
                    if (s.Shapes.Count > n && ++wait < 50) return;
                    t.Dispose();
                    if (s.Shapes.Count <= n) Paste();
                };
                t.Start();
            });
        }

        // 剪贴板里是 SVG 时，由插件导入，不经过 PowerPoint 自己的粘贴。返回 false 时照常粘贴
        bool Paste()
        {
            bool did = false;
            Guard(delegate
            {
                PPT.Slide s = app.ActiveWindow.View.Slide as PPT.Slide;
                if (s == null || timer != null) return;
                string own = null;
                string[] paths = Incoming.Files(ref own);
                if (paths == null) return;
                try { Import(s, paths); did = true; }
                finally { if (own != null) Package.TryDelete(own); }
            });
            return did;
        }

        public void OnRibbon(Office.IRibbonUI r) { ribbon = r; }
        public object OnImage(Office.IRibbonControl c) { return Icons.Get(c.Tag); }

        public void OnImport(Office.IRibbonControl c)
        {
            Guard(delegate
            {
                PPT.Slide s = CurrentSlide();
                string[] files;
                using (OpenFileDialog d = new OpenFileDialog())
                {
                    d.Filter = "SVG|*.svg;*.svgz"; d.Multiselect = true; d.Title = Lang.T("导入 SVG", "Import SVG");
                    if (d.ShowDialog() != DialogResult.OK) return;
                    files = d.FileNames;
                }
                Import(s, files);
            });
        }

        /// <summary>供脚本和宏调用：把一个 SVG 文件作为图片导入当前页，并选中它。</summary>
        public void ImportFile(string path) { Guard(delegate { Import(CurrentSlide(), new string[] { path }); }); }

        void Import(PPT.Slide s, string[] paths)
        {
            if (timer != null) return;
            app.StartNewUndoEntry();
            PPT.PageSetup ps = ((PPT.Presentation)s.Parent).PageSetup;
            List<int> at = new List<int>();
            foreach (string f in paths)
            {
                PPT.Shape g;
                string plain = Paint.Plain(f);
                try { g = s.Shapes.AddPicture(plain ?? f, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue, 0, 0, -1, -1); }
                catch (Exception) { Tell(Lang.T("PowerPoint 无法打开这个文件。需要 PowerPoint 2019 或更新的版本，文件也要是有效的 SVG：", "PowerPoint could not open this file. It must be a valid SVG, and PowerPoint 2019 or later is needed: ") + System.IO.Path.GetFileName(f)); continue; }
                finally { if (plain != null) Package.TryDelete(plain); }
                g.LockAspectRatio = Office.MsoTriState.msoTrue;
                float k = Math.Min(ps.SlideWidth / g.Width, ps.SlideHeight / g.Height);
                if (k < 1) g.Width = g.Width * k;
                g.Left = (ps.SlideWidth - g.Width) / 2 + 12 * at.Count; g.Top = (ps.SlideHeight - g.Height) / 2 + 12 * at.Count; // 几张图错开一点，不会完全盖住
                at.Add(s.Shapes.Count); // 新放入的总在最后。不能用 ZOrderPosition：组合里的对象也占位置，和序号对不上
            }
            if (at.Count == 0) return;
            try { FocusSlide(s); s.Shapes.Range(at.ToArray()).Select(Office.MsoTriState.msoTrue); }
            catch (COMException ex) { Log(ex); } // 图片已经放好，没能选中也不必打扰用户
        }

        public void OnConvert(Office.IRibbonControl c)
        {
            Guard(delegate
            {
                PPT.Selection sel = app.ActiveWindow.Selection;
                if (sel.Type != PPT.PpSelectionType.ppSelectionShapes && sel.Type != PPT.PpSelectionType.ppSelectionText)
                { Tell(Lang.T("请先选中一个 SVG 图形。", "Select an SVG picture first.")); return; }
                PPT.Slide s = CurrentSlide();
                app.StartNewUndoEntry();
                List<int> ids = new List<int>();
                List<PPT.Shape> others = new List<PPT.Shape>();
                foreach (PPT.Shape x in sel.ShapeRange)
                    if (Fixer.IsSvg(x)) ids.Add(x.Id); else others.Add(x);
                int fixedCount = Fixer.Repair(others);
                if (ids.Count > 0) Start(s, ids);
                else if (fixedCount == 0) Tell(Lang.T("选中的内容里没有 SVG，也没有需要修复的文字。", "The selection contains no SVG and no text that needs repair."));
            });
        }

        public void OnCombine(Office.IRibbonControl c)
        {
            Guard(delegate
            {
                if (timer != null) return;
                PPT.Slide s = CurrentSlide();
                PPT.Selection sel = app.ActiveWindow.Selection;
                List<PPT.Shape> parts = new List<PPT.Shape>();
                if (sel.Type == PPT.PpSelectionType.ppSelectionShapes || sel.Type == PPT.PpSelectionType.ppSelectionText)
                    foreach (PPT.Shape x in sel.ShapeRange) parts.Add(x);
                if (parts.Count == 1) parts[0] = Points.Layer(parts[0]) ?? parts[0]; // 选中的是一组合并好的点，也按整张图处理
                if (parts.Count == 1 && parts[0].Type != Office.MsoShapeType.msoGroup)
                {
                    if (Fixer.IsSvg(parts[0])) { Tell(Lang.T("选中的已经是一张 SVG 图片。", "The selected object is already an SVG picture.")); return; }
                    parts = Combine.Figure(s, parts[0]);
                    if (parts == null) { Tell(Lang.T("这张图在本页有不止一份，请拖动鼠标框选要组合的那一份。", "There is more than one copy of this figure on the slide. Drag around the one to combine.")); return; }
                }
                if (parts.Count == 0) { Tell(Lang.T("请先选中图里的任意一个对象，或者框选要组合的全部对象。", "Select any object of a converted figure, or select all the objects to combine.")); return; }
                foreach (PPT.Shape x in parts)
                    if (!Combine.Allowed(x)) { Tell(Lang.T("选中的内容里有图表、表格、占位符或媒体，不能组合成 SVG：", "Charts, tables, placeholders and media cannot be combined to SVG: ") + x.Name); return; }
                app.StartNewUndoEntry();
                try { Combine.Run(s, parts).Select(Office.MsoTriState.msoTrue); }
                catch (Exception) { try { app.CommandBars.ExecuteMso("Undo"); } catch (COMException) { } throw; } // 恢复原样
            });
        }

        public void OnKeys(Office.IRibbonControl c)
        {
            Guard(delegate
            {
                if (shortcuts.Edit(new string[] { Lang.T("转为可编辑", "Make Editable"), Lang.T("组合为 SVG", "Combine to SVG") }) && ribbon != null) ribbon.Invalidate();
            });
        }

        public void OnAlike(Office.IRibbonControl c)
        {
            Guard(delegate
            {
                PPT.Selection sel = app.ActiveWindow.Selection;
                if (sel.Type != PPT.PpSelectionType.ppSelectionShapes && sel.Type != PPT.PpSelectionType.ppSelectionText)
                { Tell(Lang.T("请先选中一个对象。", "Select an object first.")); return; }
                if (timer != null) return;
                slide = CurrentSlide();
                List<PPT.Shape> from = new List<PPT.Shape>();
                foreach (PPT.Shape x in sel.ShapeRange) if (x.Type != Office.MsoShapeType.msoGroup) from.Add(x);
                if (from.Count == 0) { Tell(Lang.T("选中的是组合，请先按 Ctrl+Shift+G 取消组合。", "A group is selected. Press Ctrl+Shift+G to ungroup it first.")); return; }
                HashSet<int> ids = new HashSet<int>();
                foreach (PPT.Shape x in slide.Shapes)
                {
                    if (x.Type == Office.MsoShapeType.msoGroup || Fixer.IsSvg(x)) continue;
                    foreach (PPT.Shape y in from) if (Arrange.Alike(y, x)) { ids.Add(x.Id); break; }
                }
                SelectIds(ids);
                slide = null;
            });
        }

        public void OnList(Office.IRibbonControl c)
        {
            Guard(delegate { app.CommandBars.ExecuteMso("SelectionPane"); });
        }

        PPT.Slide CurrentSlide()
        {
            return (PPT.Slide)app.ActiveWindow.View.Slide;
        }

        void Start(PPT.Slide s, List<int> ids)
        {
            if (timer != null) return; // 上一次转换还没结束
            slide = s; queue.Clear(); done.Clear(); source = 0; paint = null; copied = null;
            foreach (int i in ids) queue.Enqueue(i);
            current = 0; failed = 0;
            confirm = new Confirm { Sure = ManyObjects != 0 };
            timer = new Timer(); timer.Interval = 50; timer.Tick += Tick; timer.Start();
        }

        void Stop()
        {
            if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; }
            if (confirm != null) { confirm.Dispose(); confirm = null; }
            slide = null; before = null; look = null; paint = null; source = 0; queue.Clear(); current = 0;
        }

        // PowerPoint 的转换命令是异步的，还会弹出确认框（由 Confirm 代答），所以用定时器等它完成。
        void Tick(object sender, EventArgs e)
        {
            try
            {
                confirm.Poll();
                if (!IsWindowEnabled(new IntPtr(app.HWND))) { idle = 0; return; } // 确认框还开着
                if (current == 0)
                {
                    if (queue.Count == 0)
                    {
                        int bad = failed; Stop();
                        if (bad > 0) Tell(Lang.T("有图片没有转换成功，原图没有改动。如果所有 SVG 图都这样，请确认 PowerPoint 是 2019 或更新的版本；如果只有个别图这样，可以在 GitHub 项目主页提出 issue。未转换的数量：", "Some pictures were not converted and were left as they were. If this happens with every SVG, check that you have PowerPoint 2019 or later; if only with some, please open an issue on the GitHub page. Not converted: ") + bad);
                        return;
                    }
                    PPT.Shape g = Find(queue.Dequeue());
                    if (g == null) return;
                    fl = g.Left; ft = g.Top; fw = g.Width; fh = g.Height; pose = null;
                    // 有些版本的 PowerPoint 转换时忽略画布原点，viewBox 不从 0,0 开始的图（例如 Origin 导出的）会整体偏移。
                    // 这里只算出可能的偏移量，转换后和原图对比，确实偏了才修正。
                    dx = dy = 0; look = null;
                    byte[] file = Package.Svg(slide, g.Id);
                    float[] size = Lost.Size(file, fw, fh);
                    if (size != null) // 原图只是一个小方块：以它为中心放大到应有的大小，但不超出幻灯片
                    {
                        PPT.PageSetup page = ((PPT.Presentation)slide.Parent).PageSetup;
                        float k = Math.Min(1, Math.Min(page.SlideWidth / size[0], page.SlideHeight / size[1]));
                        float cx = fl + fw / 2, cy = ft + fh / 2; fw = size[0] * k; fh = size[1] * k;
                        fl = Math.Max(0, Math.Min(page.SlideWidth - fw, cx - fw / 2)); ft = Math.Max(0, Math.Min(page.SlideHeight - fh, cy - fh / 2));
                    }
                    Pose moved = Pose.Of(g);
                    texts = Combine.Texts(g);
                    try { if (file != null) paint = Paint.Prepare(file, moved != null, texts == null || texts.Length == 0, Choose); } // 组合出来的图，文字本来就在
                    catch (OperationCanceledException) { return; } // 用户取消，原图不动
                    if (paint != null) { if (moved != null) { pose = moved; pose.Whole(ref fl, ref ft, ref fw, ref fh); } }
                    else if (Math.Abs(g.Rotation) < 0.01f) // 文件读不懂时的办法
                    {
                        float[] v = file == null ? null : Package.ViewBox(new System.IO.MemoryStream(file));
                        if (v != null) { dx = v[0] * fw / v[2]; dy = v[1] * fh / v[3]; }
                        if (dx != 0 || dy != 0) look = Arrange.Render(slide);
                    }
                    widths = Combine.Widths(g); dots = Points.Note(g);
                    before = Ids(); // 在放上副本之前记，失败时才知道哪些该拿掉
                    g = Swap(g);
                    current = g.Id; idle = 0;
                    FocusSlide(slide);
                    g.Select(Office.MsoTriState.msoTrue);
                    app.CommandBars.ExecuteMso("ObjectsUngroup");
                    return;
                }
                PPT.Shape still = Find(current);
                if (still != null && Fixer.IsSvg(still))
                {
                    if (++idle > 100) { Restore(); current = 0; failed++; } // 没有转换成功
                    return;
                }
                List<PPT.Shape> made = new List<PPT.Shape>();
                foreach (PPT.Shape x in slide.Shapes) if (x.Id == current || !before.Contains(x.Id)) made.Add(x);
                if (made.Count == 0) { if (++idle > 100) { Restore(); current = 0; failed++; } return; }
                int svg = source != 0 ? source : current, raw = made[0].Id; // 原图编号，以及刚拆开时的编号
                string name = made[0].Name;
                current = 0;
                made = Arrange.Flatten(made);
                if (made.Count > 300) try { app.ActiveWindow.Selection.Unselect(); } catch (COMException) { } // 几百几千个对象一直选中着，PowerPoint 每一步都很慢
                if (made.Count == 0) { Restore(); failed++; return; } // 什么都没拆出来
                Arrange.Settle(made);
                Arrange.SquarePictures(made);
                Paint known = paint;
                Fixer.FixConverted(made, known == null ? null : (Action<List<PPT.Shape>>)known.Restyle, known == null ? null : (Func<List<PPT.Shape>, float[]>)delegate(List<PPT.Shape> l) { return known.Sizes(l, fl, ft, fw, fh); }); // 先修好文字再比较位置，否则过大的文字会盖住画面
                if (look != null) { Arrange.UndoOffset(slide, look, made, dx, dy); look = null; }
                Fixer.CropToCanvas(made, fl, ft, fw, fh);
                made = Arrange.MergeText(made, texts);
                Arrange.TrimPictures(made);
                Arrange.LowerPictures(slide, made);
                Arrange.Name(made);
                if (paint != null)
                {
                    try { paint.Apply(app, slide, made, fl, ft, fw, fh); }
                    catch (Exception) { } // 这时已经换成接近的纯色，其余部分照样可用
                    paint.Recolor(made);
                }
                if (widths.Length > 0) Combine.Weigh(made, widths, fw);
                Points.Recall(dots, made, fl, ft, fw, fh);
                if (pose != null && source != 0) made = pose.Restore(slide, made);
                pose = null;
                Combine.Mark(made);
                made = Points.Group(slide, made);
                if (source != 0) { PPT.Shape old = Find(source); if (old != null) old.Delete(); source = 0; }
                paint = null;
                HashSet<int> own = new HashSet<int>();
                foreach (PPT.Shape x in made) own.Add(x.Id);
                int first = 0;
                foreach (PPT.Shape x in slide.Shapes) if (own.Contains(x.Id)) { first = x.Id; break; }
                undo.Add(slide.SlideID, svg, copied, raw, name, first);
                copied = null;
                foreach (PPT.Shape x in made) done.Add(x.Id);
                if (queue.Count == 0 && done.Count <= 500) SelectIds(done); // 全部选中，直接看到有哪些可编辑的对象。上千个一起选中时 PowerPoint 会停住好几秒
            }
            catch (COMException ex)
            {
                if (current == 0 && source != 0) { Log(ex); Restore(); failed++; } // 收尾时出错，回到原图
                if (++idle > 200) { Log(ex); Restore(); Stop(); Tell(Lang.T("转换没有完成：", "The conversion did not finish: ") + ex.Message); } // PowerPoint 正忙时会短暂报错，稍后重试
            }
            catch (Exception ex) { Log(ex); Restore(); Stop(); Tell(Lang.T("转换没有完成：", "The conversion did not finish: ") + ex.Message); }
        }

        /// <summary>供脚本和宏调用：对象太多时怎么办。0 询问，1 合并同类的点，2 逐个拆分。</summary>
        public int ManyObjects { get; set; }

        // 对象太多、又有大量同样的点时，让用户选择。返回 true 合并，false 逐个拆分，null 取消。
        bool? Choose(int now, int merged)
        {
            bool? answer;
            timer.Stop(); // 窗口开着时定时器仍会触发，先停下
            try { answer = ManyObjects == 1 ? true : ManyObjects == 2 ? false : Ask.Merge(new IntPtr(app.HWND), now, merged); }
            finally { if (timer != null) timer.Start(); }
            confirm.Sure = answer == false;
            return answer;
        }

        // 把改写过的 SVG 放在原图的位置上，用它来转换。原图先藏起来，成功后才删除。
        PPT.Shape Swap(PPT.Shape g)
        {
            PPT.Shape c;
            if (paint == null) // 不需要改写。也用副本来转换，万一什么都没拆出来，原图还在
            {
                try { c = g.Duplicate()[1]; c.Left = g.Left; c.Top = g.Top; } catch (COMException) { return g; }
                return Instead(g, c);
            }
            string file = paint.File;
            try { c = slide.Shapes.AddPicture(file, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue, fl, ft, (float)(fw * paint.WideX), (float)(fh * paint.WideY)); }
            catch (COMException) { paint = null; pose = null; fl = g.Left; ft = g.Top; fw = g.Width; fh = g.Height; return g; }
            finally { Package.TryDelete(file); }
            return Instead(g, c);
        }

        // 副本 c 放在原图 g 的上面一层，原图藏起来
        PPT.Shape Instead(PPT.Shape g, PPT.Shape c)
        {
            source = g.Id;
            c.Name = copied = "PptSvgEditable-" + Guid.NewGuid().ToString("N");
            int z = g.ZOrderPosition;
            while (c.ZOrderPosition > z + 1)
            {
                int was = c.ZOrderPosition;
                c.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
                if (c.ZOrderPosition >= was) break;
            }
            g.Visible = Office.MsoTriState.msoFalse;
            return c;
        }

        // 转换失败：拿掉副本，让原图重新出现
        void Restore()
        {
            if (source == 0 || slide == null) return;
            try
            {
                PPT.Shape g = Find(source);
                if (g != null) g.Visible = Office.MsoTriState.msoTrue;
                for (int i = slide.Shapes.Count; i > 0; i--)
                {
                    PPT.Shape x = slide.Shapes[i]; // 副本，或者由它拆出来的对象
                    if (x.Name == copied || (before != null && !before.Contains(x.Id))) x.Delete();
                }
            }
            catch (COMException) { }
            source = 0; paint = null; copied = null; pose = null; look = null;
        }

        // 焦点在缩略图或备注栏时无法选中图形，先切回编辑区。
        void FocusSlide(PPT.Slide s)
        {
            PPT.DocumentWindow w = app.ActiveWindow;
            if (w.ViewType == PPT.PpViewType.ppViewNormal) w.Panes[2].Activate();
            w.View.GotoSlide(s.SlideIndex);
        }

        void SelectIds(HashSet<int> ids)
        {
            List<int> index = new List<int>();
            for (int i = 1; i <= slide.Shapes.Count; i++) if (ids.Contains(slide.Shapes[i].Id)) index.Add(i);
            if (index.Count == 0) return;
            FocusSlide(slide);
            slide.Shapes.Range(index.ToArray()).Select(Office.MsoTriState.msoTrue);
        }

        PPT.Shape Find(int id)
        {
            foreach (PPT.Shape x in slide.Shapes) if (x.Id == id) return x;
            return null;
        }

        HashSet<int> Ids()
        {
            HashSet<int> r = new HashSet<int>();
            foreach (PPT.Shape x in slide.Shapes) r.Add(x.Id);
            return r;
        }

        void Guard(MethodInvoker f)
        {
            try { f(); } catch (Exception ex) { Log(ex); Tell(Lang.T("操作失败：", "Something went wrong: ") + ex.Message); }
        }

        // 出错的位置记在临时文件夹里，反馈问题时可以附上
        static void Log(Exception ex)
        {
            try { System.IO.File.WriteAllText(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "PptSvgEditable.log"), DateTime.Now + "\r\n" + ex); } catch (Exception) { }
        }

        static void Tell(string m) { MessageBox.Show(m, Lang.Title, MessageBoxButtons.OK, MessageBoxIcon.Information); }
    }
}
