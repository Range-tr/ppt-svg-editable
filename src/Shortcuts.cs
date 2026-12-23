// 快捷键：PowerPoint 不支持自定义快捷键，所以在它自己的界面线程里监听按键。只在编辑窗口处于前台时起作用。
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    sealed class Shortcuts : IDisposable
    {
        public const int MakeEditable = 0, CombineToSvg = 1, Count = 2, Paste = 2; // Paste：剪贴板里是 SVG 时的 Ctrl+V，不能修改
        public const string Store = @"Software\PptSvgEditable";
        static readonly string[] Names = { "MakeEditable", "CombineToSvg" };
        static readonly Keys[] Defaults = { Keys.Control | Keys.Alt | Keys.U, Keys.Control | Keys.Alt | Keys.G };

        delegate IntPtr HookProc(int code, IntPtr w, IntPtr l);
        [DllImport("user32.dll", SetLastError = true)] static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern short GetKeyState(int key);
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern IntPtr GetFocus();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

        readonly PPT.Application app;
        readonly Action<int> run;
        readonly HookProc proc; // 必须保留引用，否则会被回收
        readonly Timer later = new Timer();
        readonly Keys[] keys = new Keys[Count];
        IntPtr hook;
        int pending = -1;

        public Shortcuts(PPT.Application app, Action<int> run)
        {
            this.app = app; this.run = run;
            Load();
            later.Interval = 10;
            later.Tick += delegate { later.Stop(); int i = pending; pending = -1; if (i >= 0) this.run(i); };
            proc = OnKey;
            hook = SetWindowsHookEx(2 /* WH_KEYBOARD */, proc, IntPtr.Zero, GetCurrentThreadId());
        }

        public string Text(int i) { return Describe(keys[i]); }

        IntPtr OnKey(int code, IntPtr w, IntPtr l)
        {
            try
            {
                long info = l.ToInt64();
                Keys k = (Keys)(w.ToInt32() & 0xFFFF);
                if (Down(Keys.ControlKey)) k |= Keys.Control;
                if (Down(Keys.ShiftKey)) k |= Keys.Shift;
                if (Down(Keys.Menu)) k |= Keys.Alt;
                if (code == 0 && (info & 0x80000000L) == 0 && (k == (Keys.Control | Keys.V) || k == (Keys.Shift | Keys.Insert)) && Incoming.Waiting() && OnSlide())
                {
                    if ((info & 0x40000000L) == 0 && pending < 0) { pending = Paste; later.Start(); }
                    return new IntPtr(1);
                }
                if (code == 0 && (info & 0xC0000000L) == 0 && pending < 0) // 刚按下，不是抬起，也不是按住不放
                {
                    // 有些键盘用右 Alt 输入特殊字符，系统会报告成 Ctrl+Alt，不能拦截
                    if ((k & Keys.Modifiers) != 0 && !Down(Keys.RMenu))
                        for (int i = 0; i < Count; i++)
                            if (keys[i] != Keys.None && keys[i] == k && GetForegroundWindow() == new IntPtr(app.HWND))
                            { pending = i; later.Start(); return new IntPtr(1); }
                }
            }
            catch (COMException) { }
            return CallNextHookEx(hook, code, w, l);
        }

        // 正在编辑幻灯片，而不是在备注、搜索框或者对话框里
        bool OnSlide()
        {
            if (GetForegroundWindow() != new IntPtr(app.HWND)) return false;
            StringBuilder name = new StringBuilder(64);
            GetClassName(GetFocus(), name, 64);
            if (!Incoming.Pane(name.ToString())) return false;
            PPT.DocumentWindow v = app.ActiveWindow;
            return v.View.Slide is PPT.Slide && v.ActivePane.ViewType != PPT.PpViewType.ppViewNotesPage;
        }

        static bool Down(Keys k) { return GetKeyState((int)k) < 0; }

        void Load()
        {
            using (RegistryKey r = Registry.CurrentUser.OpenSubKey(Store))
                for (int i = 0; i < Count; i++)
                {
                    object v = r == null ? null : r.GetValue(Names[i]);
                    Keys k = v is int ? (Keys)(int)v : Defaults[i];
                    keys[i] = k == Keys.None || Problem(k) == null ? k : Defaults[i];
                }
        }

        void Save()
        {
            using (RegistryKey r = Registry.CurrentUser.CreateSubKey(Store))
                for (int i = 0; i < Count; i++) r.SetValue(Names[i], (int)keys[i], RegistryValueKind.DWord);
        }

        /// <summary>不能使用时返回原因。</summary>
        static string Problem(Keys k)
        {
            Keys key = k & Keys.KeyCode, mod = k & Keys.Modifiers;
            bool function = key >= Keys.F1 && key <= Keys.F12;
            bool letter = key >= Keys.A && key <= Keys.Z || key >= Keys.D0 && key <= Keys.D9;
            if (!function && !letter) return Lang.T("请用字母、数字或 F1–F12，再配合 Ctrl、Alt、Shift。", "Use a letter, a digit or F1–F12 together with Ctrl, Alt or Shift.");
            if (mod == Keys.None || mod == Keys.Shift && !function) return Lang.T("还需要按住 Ctrl 或 Alt。", "Hold Ctrl or Alt as well.");
            if (letter && (mod == Keys.Control || mod == Keys.Alt || mod == (Keys.Control | Keys.Shift) || mod == (Keys.Alt | Keys.Shift)) || k == (Keys.Alt | Keys.F4) || k == (Keys.Control | Keys.F4))
                return Lang.T("PowerPoint 可能已经使用这个组合，请换成 Ctrl+Alt+字母。", "PowerPoint may already use this one. Try Ctrl+Alt and a letter.");
            return null;
        }

        static string Describe(Keys k)
        {
            if (k == Keys.None) return Lang.T("无", "None");
            Keys key = k & Keys.KeyCode;
            string s = key >= Keys.D0 && key <= Keys.D9 ? ((char)key).ToString() : key.ToString();
            return ((k & Keys.Control) != 0 ? "Ctrl+" : "") + ((k & Keys.Alt) != 0 ? "Alt+" : "") + ((k & Keys.Shift) != 0 ? "Shift+" : "") + s;
        }

        sealed class KeyBox : TextBox
        {
            public Keys Value;
            public Action<string> Say;
            public KeyBox() { ReadOnly = true; BackColor = SystemColors.Window; TextAlign = HorizontalAlignment.Center; ShortcutsEnabled = false; }
            public void Set(Keys k) { Value = k; Text = Describe(k); }

            protected override bool ProcessCmdKey(ref Message m, Keys k)
            {
                Keys key = k & Keys.KeyCode;
                if (key == Keys.Tab || k == Keys.Escape || k == Keys.Enter) return base.ProcessCmdKey(ref m, k);
                if (k == Keys.Delete || k == Keys.Back) { Set(Keys.None); Say(""); return true; }
                if (key == Keys.ControlKey || key == Keys.ShiftKey || key == Keys.Menu) return true;
                string bad = Problem(k);
                if (bad == null) Set(k);
                Say(bad ?? "");
                return true;
            }
        }

        sealed class Owner : IWin32Window
        {
            readonly IntPtr h;
            public Owner(IntPtr h) { this.h = h; }
            public IntPtr Handle { get { return h; } }
        }

        /// <summary>设置窗口。返回是否有改动。</summary>
        public bool Edit(string[] labels)
        {
            using (Form f = new Form())
            using (Font font = new Font(SystemFonts.MessageBoxFont.FontFamily, 9f))
            {
                f.Font = font; f.AutoScaleDimensions = new SizeF(96, 96); f.AutoScaleMode = AutoScaleMode.Dpi;
                f.Text = Lang.Title + Lang.T(" - 快捷键", " - Shortcuts");
                f.FormBorderStyle = FormBorderStyle.FixedDialog; f.MaximizeBox = f.MinimizeBox = false; f.ShowInTaskbar = false; f.ShowIcon = false;
                f.StartPosition = FormStartPosition.CenterParent; f.ClientSize = new Size(400, 214);
                Label top = new Label(); top.SetBounds(18, 14, 364, 36);
                top.Text = Lang.T("点一下方框，再按新的组合键。按 Delete 可以取消快捷键。", "Click a box and press the new keys. Press Delete for no shortcut.");
                Label note = new Label(); note.SetBounds(18, 126, 364, 34); note.ForeColor = Color.Firebrick;
                f.Controls.Add(top); f.Controls.Add(note);
                KeyBox[] box = new KeyBox[Count];
                for (int i = 0; i < Count; i++)
                {
                    Label name = new Label(); name.Text = labels[i]; name.SetBounds(18, 57 + i * 34, 160, 22); name.TextAlign = ContentAlignment.MiddleLeft;
                    box[i] = new KeyBox(); box[i].SetBounds(184, 56 + i * 34, 198, 24); box[i].AccessibleName = labels[i];
                    box[i].Set(keys[i]); box[i].Say = delegate(string s) { note.Text = s; };
                    f.Controls.Add(name); f.Controls.Add(box[i]);
                }
                Button reset = new Button(), ok = new Button(), cancel = new Button();
                reset.Text = Lang.T("恢复默认", "Defaults"); reset.SetBounds(18, 170, 96, 28);
                ok.Text = Lang.T("确定", "OK"); ok.SetBounds(202, 170, 84, 28);
                cancel.Text = Lang.T("取消", "Cancel"); cancel.SetBounds(298, 170, 84, 28); cancel.DialogResult = DialogResult.Cancel;
                reset.Click += delegate { for (int i = 0; i < Count; i++) box[i].Set(Defaults[i]); note.Text = ""; };
                ok.Click += delegate
                {
                    if (box[0].Value != Keys.None && box[0].Value == box[1].Value) { note.Text = Lang.T("两个功能不能用同一个快捷键。", "The two commands need different shortcuts."); return; }
                    f.DialogResult = DialogResult.OK;
                };
                f.Controls.Add(reset); f.Controls.Add(ok); f.Controls.Add(cancel);
                f.AcceptButton = ok; f.CancelButton = cancel; f.ActiveControl = ok;
                if (f.ShowDialog(new Owner(new IntPtr(app.HWND))) != DialogResult.OK) return false;
                for (int i = 0; i < Count; i++) keys[i] = box[i].Value;
                Save();
                return true;
            }
        }

        public void Dispose()
        {
            later.Dispose();
            if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
        }
    }
}
