// 对象太多时的询问窗口。
using System;
using System.Drawing;
using System.Windows.Forms;

namespace PptSvgEditable
{
    static class Ask
    {
        sealed class Owner : IWin32Window
        {
            readonly IntPtr h;
            public Owner(IntPtr h) { this.h = h; }
            public IntPtr Handle { get { return h; } }
        }

        /// <summary>返回 true 合并同类的点，false 逐个拆分，null 取消。</summary>
        public static bool? Merge(IntPtr window, int now, int merged)
        {
            return Pick(window, Lang.T("这张图会拆成约 " + now + " 个对象", "This figure would become about " + now + " objects"),
                Lang.T("其中大部分是同样的数据点，全部拆开可能会让 PowerPoint 卡住。", "Most of them are identical data points. PowerPoint may stop responding if all of them are split."),
                Lang.T("合并同类的点（推荐）", "Merge matching points (recommended)"), Lang.T("每种点变成一个对象，整张图最多约 " + merged + " 个对象。", "One object per kind of point, at most about " + merged + " objects in all."),
                Lang.T("逐个拆分", "Split every point"), Lang.T("每个点都能单独修改，但可能要等很久。", "Each point stays editable, but it may take a long time."));
        }

        /// <summary>PowerPoint 插入图片时丢了内容。返回 true 选择原文件，false 直接拆分，null 取消。</summary>
        public static bool? Lost(IntPtr window)
        {
            return Pick(window, Lang.T("PowerPoint 插入这张图时丢了一些内容", "PowerPoint dropped parts of this picture"),
                Lang.T("draw.io、Mermaid 等软件写的文字和颜色，PowerPoint 读不懂，只留下图片、空白或黑块。", "PowerPoint cannot read some text and colors written by tools such as draw.io and Mermaid."),
                Lang.T("选择原来的 SVG 文件（推荐）", "Choose the original SVG file (recommended)"), Lang.T("内容完整，文字可以编辑，位置和大小不变。", "Complete, with editable text, in the same place and size."),
                Lang.T("直接拆分", "Convert as it is"), Lang.T("只用幻灯片上现有的内容，部分文字不能编辑。", "Uses what is on the slide. Some text will not be editable."));
        }

        /// <summary>让用户找到原来的文件；取消时返回 null。</summary>
        public static string File(IntPtr window, string folder)
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = Lang.T("选择这张图原来的 SVG 文件", "Choose the original SVG file of this picture");
                d.Filter = "SVG|*.svg";
                if (!string.IsNullOrEmpty(folder) && System.IO.Directory.Exists(folder)) d.InitialDirectory = folder;
                return d.ShowDialog(new Owner(window)) == DialogResult.OK ? d.FileName : null;
            }
        }

        public static bool Different(IntPtr window)
        {
            return MessageBox.Show(new Owner(window), Lang.T("这个文件的宽高比例和幻灯片上的图不一样，可能不是同一张图。仍然使用吗？", "This file has different proportions from the picture on the slide and may be another figure. Use it anyway?"), Lang.Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
        }

        static bool? Pick(IntPtr window, string title, string text, string first, string firstText, string second, string secondText)
        {
            using (Form f = new Form())
            using (Font font = new Font(SystemFonts.MessageBoxFont.FontFamily, 9f))
            using (Font bold = new Font(font.FontFamily, 11f, FontStyle.Bold))
            {
                f.Font = font; f.AutoScaleDimensions = new SizeF(96, 96); f.AutoScaleMode = AutoScaleMode.Dpi;
                f.Text = Lang.Title;
                f.FormBorderStyle = FormBorderStyle.FixedDialog; f.MaximizeBox = f.MinimizeBox = false; f.ShowInTaskbar = false; f.ShowIcon = false;
                f.StartPosition = FormStartPosition.CenterParent; f.ClientSize = new Size(440, 248); f.BackColor = SystemColors.Window;
                Label top = new Label(); top.SetBounds(20, 16, 400, 24); top.Font = bold;
                top.Text = title;
                Label note = new Label(); note.SetBounds(20, 44, 400, 34);
                note.Text = text;
                f.Controls.Add(top); f.Controls.Add(note);
                Button join = Choice(f, 84, first, firstText, DialogResult.Yes);
                Flat(join, true);
                Choice(f, 144, second, secondText, DialogResult.No);
                Button cancel = new Button(); cancel.Text = Lang.T("取消", "Cancel"); cancel.SetBounds(336, 206, 84, 28); Flat(cancel, false); cancel.DialogResult = DialogResult.Cancel;
                f.Controls.Add(cancel);
                f.CancelButton = cancel; f.AcceptButton = join; f.ActiveControl = join;
                DialogResult r = f.ShowDialog(new Owner(window));
                return r == DialogResult.Yes ? true : r == DialogResult.No ? false : (bool?)null;
            }
        }

        static Button Choice(Form f, int y, string title, string text, DialogResult result)
        {
            Button b = new Button(); b.SetBounds(20, y, 400, 54); b.DialogResult = result;
            b.TextAlign = ContentAlignment.MiddleLeft; b.Padding = new Padding(8, 0, 8, 0);
            Flat(b, false);
            b.Text = title + "\n" + text;
            f.Controls.Add(b);
            return b;
        }

        // PowerPoint 里的窗口没有启用系统的新样式，默认按钮很旧，所以自己画边框
        static void Flat(Button b, bool first)
        {
            b.FlatStyle = FlatStyle.Flat; b.UseVisualStyleBackColor = false; b.BackColor = first ? Color.FromArgb(235, 243, 252) : SystemColors.Window;
            b.FlatAppearance.BorderColor = first ? Color.FromArgb(0, 103, 192) : Color.FromArgb(200, 200, 200);
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(222, 236, 249); b.FlatAppearance.MouseDownBackColor = Color.FromArgb(204, 228, 247);
        }
    }
}
