// draw.io 把整份源文件放进了导出的 SVG，太大时 PowerPoint 打不开，只放一个方块。这里处理这种文件。
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace PptSvgEditable
{
    static class Lost
    {
        static readonly Regex Source = new Regex("<svg\\b[^>]*?(\\scontent=\"[^\"]*\")");
        const int Long = 20000;

        /// <summary>PowerPoint 打不开这样的文件，只放了一个方块（原本 75×75 磅，用户可能缩放过），但文件本身是完整的。返回这张图应有的大小（磅），不是这种情况时返回 null。</summary>
        public static float[] Size(byte[] svg, float width, float height)
        {
            if (svg == null || Math.Abs(width / height - 1) > 0.01) return null;
            Match m = Source.Match(Encoding.UTF8.GetString(svg));
            if (!m.Success || m.Groups[1].Length < Long) return null;
            float[] v = Package.ViewBox(new MemoryStream(svg));
            if (v == null || v[2] <= 0 || v[3] <= 0) return null;
            if (Math.Abs(width - 75) > 1 && Math.Abs(v[2] / v[3] - 1) < 0.02) return null; // 图本来就是方的，而且不是那个大小
            return new float[] { v[2] * 0.75f, v[3] * 0.75f };
        }

        /// <summary>draw.io 把整份源文件放在开头的 content 属性里，太长时 PowerPoint 打不开。返回去掉它的副本，不需要时返回 null。</summary>
        public static string Slim(string path)
        {
            byte[] all;
            try { if (new FileInfo(path).Length < 100000) return null; all = File.ReadAllBytes(path); } catch (IOException) { return null; }
            string text = Encoding.UTF8.GetString(all);
            Match m = Source.Match(text);
            if (!m.Success || m.Groups[1].Length < Long) return null;
            string to = Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".svg");
            File.WriteAllText(to, text.Remove(m.Groups[1].Index, m.Groups[1].Length), new UTF8Encoding(false));
            return to;
        }
    }
}
