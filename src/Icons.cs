// 功能区按钮图标：按屏幕缩放比例选择合适的尺寸，图片编译在 DLL 里。
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PptSvgEditable
{
    static class Icons
    {
        // Office 需要 IPictureDisp，转换方法是 AxHost 的受保护成员。
        sealed class Converter : AxHost
        {
            Converter() : base("00000000-0000-0000-0000-000000000000") { }
            public static object Convert(Image i) { return GetIPictureDispFromPicture(i); }
        }

        public static object Get(string name)
        {
            float dpi;
            using (Graphics g = Graphics.FromHwnd(System.IntPtr.Zero)) dpi = g.DpiX;
            int size = dpi <= 96 ? 32 : dpi <= 120 ? 40 : dpi <= 144 ? 48 : 64;
            using (Stream s = typeof(Icons).Assembly.GetManifestResourceStream(name + "-" + size + ".png"))
            using (Bitmap b = new Bitmap(s)) return Converter.Convert(b);
        }
    }
}
