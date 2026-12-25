// 检查更新：只在用户点击“检查更新”时联网，向 GitHub 查询最新的发布版本。
// 选择更新后下载新的 DLL，核对 SHA-256，装到新的文件夹里，重新打开 PowerPoint 后生效。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PptSvgEditable
{
    static class Update
    {
        const string Page = "https://github.com/Range-tr/ppt-svg-editable";
        const string Api = "https://api.github.com/repos/Range-tr/ppt-svg-editable";
        const string Dll = "PptSvgEditable.dll", Id = "{3F6E2A54-9C1D-4B7E-8A35-D20C7B91E64F}";
        const int Largest = 30 << 20; // 正常不到 1 MB

        // 一个发布版本
        sealed class News { public Version Number; public string Notes = "", Digest, Link; }

        static Version done; // 这次打开 PowerPoint 后已经装好的新版本

        public static Version Current
        {
            get
            {
                object[] a = typeof(Update).Assembly.GetCustomAttributes(typeof(AssemblyFileVersionAttribute), false);
                return Short(new Version(((AssemblyFileVersionAttribute)a[0]).Version));
            }
        }

        static Version Short(Version v) { return new Version(v.Major, v.Minor, Math.Max(0, v.Build)); }

        // ---------- 窗口 ----------

        sealed class Owner : IWin32Window
        {
            readonly IntPtr h;
            public Owner(IntPtr h) { this.h = h; }
            public IntPtr Handle { get { return h; } }
        }

        public static void Show(IntPtr window)
        {
            using (Form f = new Form())
            using (Font font = new Font(SystemFonts.MessageBoxFont.FontFamily, 9f))
            using (Font bold = new Font(font.FontFamily, 11f, FontStyle.Bold))
            {
                f.Font = font; f.AutoScaleDimensions = new SizeF(96, 96); f.AutoScaleMode = AutoScaleMode.Dpi;
                f.Text = Lang.Title + Lang.T(" - 检查更新", " - Updates");
                f.FormBorderStyle = FormBorderStyle.FixedDialog; f.MaximizeBox = f.MinimizeBox = false; f.ShowInTaskbar = false; f.ShowIcon = false;
                f.StartPosition = FormStartPosition.CenterParent; f.ClientSize = new Size(440, 156); f.BackColor = SystemColors.Window;
                Label top = new Label(); top.SetBounds(20, 16, 400, 26); top.Font = bold;
                Label note = new Label(); note.SetBounds(20, 46, 400, 38);
                TextBox news = new TextBox(); news.SetBounds(20, 88, 400, 152); news.Multiline = true; news.ReadOnly = true; news.ScrollBars = ScrollBars.Vertical; news.BackColor = SystemColors.Window; news.TabStop = false; news.BorderStyle = BorderStyle.FixedSingle;
                ProgressBar bar = new ProgressBar(); bar.SetBounds(20, 80, 400, 8); bar.Style = ProgressBarStyle.Marquee;
                LinkLabel page = new LinkLabel(); page.SetBounds(20, 114, 190, 22); page.Text = Lang.T("打开项目主页", "Project page"); page.LinkBehavior = LinkBehavior.HoverUnderline;
                Button go = new Button(), close = new Button();
                go.SetBounds(218, 108, 108, 30); Ask.Flat(go, true); go.Text = Lang.T("立即更新", "Update now");
                close.SetBounds(336, 108, 84, 30); Ask.Flat(close, false); close.DialogResult = DialogResult.Cancel;
                foreach (Control c in new Control[] { top, note, news, bar, page, go, close }) f.Controls.Add(c);
                page.Anchor = go.Anchor = close.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
                f.CancelButton = close;
                page.LinkClicked += delegate { try { Process.Start(Page); } catch (Exception) { } };

                // 换成另一种状态。text 是说明，list 是更新内容
                Action<string, string, string, bool, bool> look = delegate(string title, string text, string list, bool busy, bool can)
                {
                    top.Text = title; note.Text = text; news.Text = list ?? ""; news.Visible = list != null; bar.Visible = busy; go.Visible = can;
                    close.Text = busy ? Lang.T("取消", "Cancel") : can ? Lang.T("以后再说", "Later") : Lang.T("关闭", "Close");
                    int high = f.ClientSize.Width * (list != null ? 300 : 156) / 440, more = high - f.ClientSize.Height; // 有更新内容时窗口才变高。宽度已经按屏幕缩放过
                    if (more != 0) { f.ClientSize = new Size(f.ClientSize.Width, high); f.Top -= more / 2; }
                    f.AcceptButton = can ? go : close; f.ActiveControl = can ? go : close;
                };
                Work work = new Work(f);
                Version now = Current;
                string mine = Lang.T("当前版本：", "Installed version: ") + now;
                News found = null;
                Action<Exception> failed = delegate(Exception ex)
                {
                    WebException web = ex as WebException;
                    HttpWebResponse r = web == null ? null : web.Response as HttpWebResponse;
                    look(found == null ? Lang.T("没能检查更新", "Could not check for updates") : Lang.T("没能更新", "Could not update"), web == null ? ex.Message : r == null
                        ? Lang.T("连接不上 GitHub，请检查网络，或者稍后再试。也可以打开项目主页下载。", "GitHub cannot be reached. Check your connection or try again later. You can also download it from the project page.")
                        : Lang.T("GitHub 暂时没有响应（", "GitHub is not answering right now (") + (int)r.StatusCode + Lang.T("），请稍后再试，或者打开项目主页下载。", "). Try again later, or download it from the project page."), null, false, false);
                };
                if (done != null)
                    look(Lang.T("已经更新到 ", "Updated to ") + done, Lang.T("关闭并重新打开 PowerPoint 后，就是新版本。", "Close and reopen PowerPoint to use the new version."), null, false, false);
                else
                {
                    look(Lang.T("正在检查更新…", "Checking for updates…"), mine, null, true, false);
                    f.Shown += delegate
                    {
                        work.Run(delegate { found = Latest(work); }, delegate(Exception ex)
                        {
                            if (ex != null) failed(ex);
                            else if (found == null || found.Number <= now) look(Lang.T("已经是最新版本", "You have the latest version"), mine, null, false, false);
                            else look(Lang.T("有新版本：", "New version: ") + found.Number, mine + Lang.T("。更新只要几秒，不用关闭 PowerPoint。", ". Updating takes a few seconds; PowerPoint can stay open."), found.Notes, false, true);
                        });
                    };
                }
                go.Click += delegate
                {
                    look(Lang.T("正在下载 ", "Downloading ") + found.Number + "…", mine, null, true, false);
                    work.Run(delegate { byte[] dll = Fetch(found, work); if (!work.Gone) Install(dll, found.Number); }, delegate(Exception ex)
                    {
                        if (ex != null) { failed(ex); return; }
                        done = found.Number;
                        look(Lang.T("已经更新到 ", "Updated to ") + done, Lang.T("关闭并重新打开 PowerPoint 后，就是新版本。", "Close and reopen PowerPoint to use the new version."), null, false, false);
                    });
                };
                f.FormClosed += delegate { work.Stop(); };
                f.ShowDialog(new Owner(window));
            }
        }

        // 在后台线程里联网，做完再回到界面线程
        sealed class Work
        {
            readonly Form form;
            volatile HttpWebRequest request;
            volatile bool gone;
            public Work(Form form) { this.form = form; }

            public bool Gone { get { return gone; } }
            public HttpWebRequest Request { set { request = value; } }

            public void Run(Action what, Action<Exception> then)
            {
                Thread t = new Thread(delegate()
                {
                    Exception error = null;
                    try { what(); } catch (Exception ex) { error = ex; }
                    if (gone) return;
                    try { form.BeginInvoke((MethodInvoker)delegate { if (!gone) then(error); }); } catch (InvalidOperationException) { } // 窗口刚好关了
                });
                t.IsBackground = true;
                t.Start();
            }

            public void Stop() { gone = true; HttpWebRequest r = request; if (r != null) try { r.Abort(); } catch (Exception) { } }
        }

        // ---------- 联网 ----------

        // 还没有发布过版本时返回 null
        static News Latest(Work work)
        {
            byte[] data;
            try { data = Get(Api + "/releases/latest", "application/vnd.github+json", 15000, work); }
            catch (WebException ex)
            {
                HttpWebResponse r = ex.Response as HttpWebResponse;
                if (r != null && r.StatusCode == HttpStatusCode.NotFound) return null;
                throw;
            }
            Dictionary<string, object> d = (Dictionary<string, object>)new JavaScriptSerializer().DeserializeObject(Encoding.UTF8.GetString(data));
            Match m = Regex.Match(Read(d, "tag_name"), @"\d+\.\d+(\.\d+)?");
            if (!m.Success) return null;
            News n = new News { Number = Short(new Version(m.Value)), Notes = Plain(Read(d, "body")), Link = Api + "/contents/dist/" + Dll + "?ref=" + Uri.EscapeDataString(Read(d, "tag_name")) };
            object list;
            if (d.TryGetValue("assets", out list) && list is object[])
                foreach (object o in (object[])list)
                {
                    Dictionary<string, object> a = o as Dictionary<string, object>;
                    if (a != null && Read(a, "name") == Dll) n.Digest = Read(a, "digest");
                }
            return n;
        }

        static string Read(Dictionary<string, object> d, string name) { object v; return d.TryGetValue(name, out v) ? v as string ?? "" : ""; }

        // 更新说明是 Markdown，去掉标记
        static string Plain(string s)
        {
            s = Regex.Replace(s.Replace("\r", ""), @"^#+\s*", "", RegexOptions.Multiline);
            s = Regex.Replace(s, @"\[([^\]]*)\]\([^)]*\)", "$1");
            s = Regex.Replace(s, @"^\s*[-*]\s+", "• ", RegexOptions.Multiline).Replace("**", "").Replace("`", "");
            return s.Trim().Replace("\n", "\r\n");
        }

        // 从 api.github.com 直接取仓库里那个版本的文件：能查到新版本，就一定能下载。发布页上的附件在另一台服务器上，国内常常连不上
        static byte[] Fetch(News n, Work work)
        {
            Match m = Regex.Match(n.Digest ?? "", "^sha256:([0-9a-fA-F]{64})$");
            if (!m.Success) throw new InvalidDataException(Lang.T("这个版本不能自动安装，请打开项目主页下载。", "This version cannot be installed from here. Please download it from the project page."));
            byte[] data = Get(n.Link, "application/vnd.github.raw+json", 60000, work);
            using (SHA256 h = SHA256.Create())
                if (!BitConverter.ToString(h.ComputeHash(data)).Replace("-", "").Equals(m.Groups[1].Value, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException(Lang.T("下载的文件不完整，没有安装。请再试一次。", "The download is damaged and was not installed. Please try again."));
            return data;
        }

        static byte[] Get(string url, string accept, int wait, Work work)
        {
            SecurityProtocolType old = ServicePointManager.SecurityProtocol;
            try { ServicePointManager.SecurityProtocol = old | (SecurityProtocolType)3072; } catch (NotSupportedException) { } // TLS 1.2，旧系统默认不开
            try
            {
                HttpWebRequest q = (HttpWebRequest)WebRequest.Create(url);
                q.UserAgent = "ppt-svg-editable"; q.Accept = accept; q.Timeout = wait; q.ReadWriteTimeout = wait;
                q.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
                work.Request = q;
                if (work.Gone) throw new OperationCanceledException();
                using (WebResponse r = q.GetResponse())
                using (Stream s = r.GetResponseStream())
                using (MemoryStream to = new MemoryStream())
                {
                    byte[] part = new byte[1 << 16];
                    for (int k; (k = s.Read(part, 0, part.Length)) > 0; )
                    {
                        to.Write(part, 0, k);
                        if (to.Length > Largest) throw new InvalidDataException("Too large");
                    }
                    return to.ToArray();
                }
            }
            finally { ServicePointManager.SecurityProtocol = old; }
        }

        // ---------- 安装，和 install.ps1 做的事一样 ----------

        static readonly RegistryView[] Views = { RegistryView.Registry64, RegistryView.Registry32 }; // 64 位和 32 位 Office 读取的位置不同

        static void Install(byte[] dll, Version number)
        {
            // 只为当前用户安装的，改当前用户的；为所有用户安装的，有权限就改全局的，没有就给当前用户装一份，它优先于全局的
            bool all = false;
            using (RegistryKey b = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, Views[0]))
            using (RegistryKey k = b.OpenSubKey(@"Software\Classes\CLSID\" + Id + @"\InprocServer32")) all = k == null;
            if (all)
                try { Put(dll, number, RegistryHive.LocalMachine, Environment.GetEnvironmentVariable("ProgramW6432") ?? Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)); return; }
                catch (UnauthorizedAccessException) { }
                catch (System.Security.SecurityException) { }
            Put(dll, number, RegistryHive.CurrentUser, Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));
        }

        static void Put(byte[] dll, Version number, RegistryHive hive, string home)
        {
            string root = Path.Combine(home, "PptSvgEditable"), name = DateTime.Now.ToString("yyyyMMddHHmmss", System.Globalization.CultureInfo.InvariantCulture), dir = Path.Combine(root, name), file = Path.Combine(dir, Dll);
            Directory.CreateDirectory(dir);
            try
            {
                File.WriteAllBytes(file, dll);
                AssemblyName a = AssemblyName.GetAssemblyName(file);
                FileVersionInfo v = FileVersionInfo.GetVersionInfo(file);
                if (a.Name != "PptSvgEditable" || new Version(v.FileMajorPart, v.FileMinorPart, v.FileBuildPart) != number)
                    throw new InvalidDataException(Lang.T("这个版本不能自动安装，请打开项目主页下载。", "This version cannot be installed from here. Please download it from the project page."));
                foreach (RegistryView view in Views)
                    using (RegistryKey b = RegistryKey.OpenBaseKey(hive, view))
                    {
                        Set(b, @"Software\Classes\PptSvgEditable.Connect", "", "PptSvgEditable");
                        Set(b, @"Software\Classes\PptSvgEditable.Connect\CLSID", "", Id);
                        Set(b, @"Software\Classes\CLSID\" + Id, "", "PptSvgEditable.Connect");
                        Set(b, @"Software\Classes\CLSID\" + Id + @"\ProgId", "", "PptSvgEditable.Connect");
                        Set(b, @"Software\Classes\CLSID\" + Id + @"\InprocServer32", "", "mscoree.dll", "ThreadingModel", "Both", "Class", "PptSvgEditable.Connect", "Assembly", a.FullName, "RuntimeVersion", "v4.0.30319",
                            "CodeBase", "file:///" + file.Replace('\\', '/')); // 路径原样写，不能转义
                        Set(b, @"Software\Microsoft\Office\PowerPoint\Addins\PptSvgEditable.Connect", "FriendlyName", "PPT SVG Editable", "Description", "Turn SVG pictures into editable PowerPoint objects / 把 SVG 转为可编辑对象", "LoadBehavior", 3);
                    }
            }
            catch (Exception)
            {
                try { Directory.Delete(dir, true); } catch (Exception) { }
                throw;
            }
            // 清理更早的版本。正在使用的删不掉，留到下次
            foreach (string old in Directory.GetDirectories(root))
                if (Regex.IsMatch(Path.GetFileName(old), @"^\d{14}$") && Path.GetFileName(old) != name)
                    try { File.Delete(Path.Combine(old, Dll)); Directory.Delete(old, true); } catch (Exception) { }
        }

        static void Set(RegistryKey root, string path, params object[] values)
        {
            using (RegistryKey k = root.CreateSubKey(path))
                for (int i = 0; i < values.Length; i += 2) k.SetValue((string)values[i], values[i + 1]);
        }
    }
}
