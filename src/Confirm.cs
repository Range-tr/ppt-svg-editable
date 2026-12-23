// 转换时 PowerPoint 会弹出“是否要将其转换为 Microsoft Office 绘图对象”，它没有提供关闭的选项。
// 形状较多时，紧接着还会弹出第二个：“会生成 N 个形状，可能影响性能，是否继续”。
// 点插件按钮本身就表示要转换，所以在它显示之前隐藏起来，并替用户点“是”。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using Accessibility;

namespace PptSvgEditable
{
    /// <summary>只在插件自己发起转换期间生效；认不出的对话框一律照常显示，交给用户处理。</summary>
    public sealed class Confirm : IDisposable
    {
        const int CallWndProc = 4, ShowWindowMessage = 0x18, Cloak = 13, RoleTitleBar = 1, RoleText = 0x29, RoleButton = 0x2B, StateDefault = 0x100, StateInvisible = 0x8000, ManyShapes = 6000;

        delegate IntPtr HookProc(int code, IntPtr w, IntPtr l);
        [StructLayout(LayoutKind.Sequential)] struct Message { public IntPtr l, w; public int msg; public IntPtr hwnd; }

        [DllImport("user32.dll", SetLastError = true)] static extern IntPtr SetWindowsHookEx(int id, HookProc p, IntPtr module, int thread);
        [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h);
        [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int code, IntPtr w, IntPtr l);
        [DllImport("kernel32.dll")] static extern int GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attribute, ref int value, int size);
        [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, int id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out IAccessible a);
        [DllImport("oleacc.dll")] static extern int AccessibleChildren(IAccessible a, int start, int count, [Out, MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.Struct, SizeParamIndex = 2)] object[] children, out int got);

        class Item { public IAccessible Owner; public object Id; public int State; }

        readonly HookProc proc; // 必须保留引用，否则会被回收
        readonly Stopwatch shown = new Stopwatch();
        IntPtr hook, dialog;

        /// <summary>用户已经选择逐个拆分，形状再多也不用重复询问。</summary>
        public bool Sure;

        public Confirm()
        {
            proc = OnMessage;
            hook = SetWindowsHookEx(CallWndProc, proc, IntPtr.Zero, GetCurrentThreadId());
        }

        IntPtr OnMessage(int code, IntPtr w, IntPtr l)
        {
            try
            {
                if (code >= 0)
                {
                    Message m = (Message)Marshal.PtrToStructure(l, typeof(Message));
                    // 第二个确认框可能在 Poll 发现第一个已关闭之前就出现，所以只看前一个是否还显示着
                    if (m.msg == ShowWindowMessage && m.w != IntPtr.Zero && ClassOf(m.hwnd) == "NUIDialog" && (dialog == IntPtr.Zero || !IsWindowVisible(dialog)))
                    { dialog = m.hwnd; Hide(true); shown.Restart(); }
                }
            }
            catch { }
            return CallNextHookEx(hook, code, w, l);
        }

        /// <summary>由定时器反复调用：确认是那个对话框就点“是”，不是或点不掉就恢复显示。</summary>
        public void Poll()
        {
            if (dialog == IntPtr.Zero) return;
            if (!IsWindow(dialog)) { dialog = IntPtr.Zero; return; }
            if (!shown.IsRunning) return; // 已经交给用户
            if (IsWindowVisible(dialog))
            {
                Item yes = null;
                try { yes = FindYes(); } catch (Exception) { }
                if (yes != null) try { yes.Owner.accDoDefaultAction(yes.Id); } catch (Exception) { }
            }
            if (shown.ElapsedMilliseconds > 1500) { shown.Reset(); Hide(false); }
        }

        Item FindYes()
        {
            Guid iid = typeof(IAccessible).GUID;
            IAccessible root;
            if (AccessibleObjectFromWindow(dialog, 0, ref iid, out root) != 0 || root == null) return null;
            List<Item> buttons = new List<Item>();
            bool known = false;
            Walk(root, 0, buttons, ref known);
            if (!known || buttons.Count != 2) return null;
            foreach (Item b in buttons) if ((b.State & StateDefault) != 0) return b;
            return null;
        }

        // 各语言版本的这句提示里都有“Microsoft Office”，据此识别。
        void Walk(IAccessible a, int depth, List<Item> buttons, ref bool known)
        {
            int n = a.accChildCount, got;
            if (n <= 0 || depth > 8) return;
            object[] kids = new object[n];
            AccessibleChildren(a, 0, n, kids, out got);
            for (int i = 0; i < got; i++)
            {
                IAccessible own = kids[i] as IAccessible, at = own ?? a;
                object id = own != null ? 0 : kids[i];
                object role = at.get_accRole(id);
                object st = at.get_accState(id);
                int state = st is int ? (int)st : 0;
                if (role is int && (int)role == RoleTitleBar || (state & StateInvisible) != 0) continue; // 标题栏里也有按钮
                if (role is int && (int)role == RoleButton) buttons.Add(new Item { Owner = at, Id = id, State = state });
                else if (role is int && (int)role == RoleText)
                {
                    string text = (at.get_accName(id) ?? "").Replace('\u00A0', ' ');
                    if (text.Contains("Microsoft Office") && (Sure || Number(text) <= ManyShapes)) known = true; // 形状太多可能卡很久，让用户自己决定
                }
                if (own != null) Walk(own, depth + 1, buttons, ref known);
            }
        }

        static double Number(string text)
        {
            double n = 0;
            foreach (char c in text) if (char.IsDigit(c)) n = n * 10 + char.GetNumericValue(c);
            return n;
        }

        void Hide(bool on)
        {
            int v = on ? 1 : 0;
            DwmSetWindowAttribute(dialog, Cloak, ref v, 4);
        }

        static string ClassOf(IntPtr h)
        {
            StringBuilder s = new StringBuilder(64);
            GetClassName(h, s, 64);
            return s.ToString();
        }

        public void Dispose()
        {
            if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
            if (dialog != IntPtr.Zero && IsWindow(dialog) && shown.IsRunning) Hide(false);
            dialog = IntPtr.Zero;
        }
    }
}
