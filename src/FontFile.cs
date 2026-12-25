// 直接从字体文件里读字形的轮廓。Windows 自带的功能取一个轮廓要半毫秒以上，几万个字形要等十几秒，自己读只要百分之几的时间。
// 只读 TrueType 格式的轮廓（Windows 自带的字体几乎都是），别的格式由 Face 用自带的功能读。
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Text;

namespace PptSvgEditable
{
    sealed class FontFile : IDisposable
    {
        readonly MemoryMappedFile map;
        readonly MemoryMappedViewAccessor file;
        readonly Dictionary<string, int[]> tables = new Dictionary<string, int[]>(); // 名称 → 位置、长度
        readonly int em, glyphs, widths;
        readonly bool wide; // loca 表用 4 个字节记位置
        byte[] codes, advances;
        int codeAt, codeKind;

        public string Family { get; private set; }
        public string Style { get; private set; }
        public bool Outlines { get { return tables.ContainsKey("glyf") && tables.ContainsKey("loca"); } }

        /// <summary>TTC 文件里有几种字体。</summary>
        public static int Count(string path)
        {
            byte[] h = new byte[12];
            using (FileStream s = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) if (s.Read(h, 0, 12) < 12) return 0;
            return h[0] == 't' && h[1] == 't' && h[2] == 'c' ? Math.Min(20, Word(h, 10)) : 1;
        }

        public FontFile(string path, int index)
        {
            FileStream s = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            try
            {
                map = MemoryMappedFile.CreateFromFile(s, null, 0, MemoryMappedFileAccess.Read, null, HandleInheritability.None, false);
                file = map.CreateViewAccessor(0, 0, MemoryMappedFileAccess.Read);
                byte[] h = Bytes(0, 12);
                int start = 0;
                if (h[0] == 't' && h[1] == 't' && h[2] == 'c') { start = Long(Bytes(12 + 4 * index, 4), 0); h = Bytes(start, 12); }
                h = Bytes(start + 12, 16 * Word(h, 4));
                for (int i = 0; i + 16 <= h.Length; i += 16) tables[Encoding.ASCII.GetString(h, i, 4)] = new int[] { Long(h, i + 8), Long(h, i + 12) };
                byte[] head = Table("head", 54);
                em = Word(head, 18); wide = Word(head, 50) != 0;
                glyphs = Word(Table("maxp", 6), 4); widths = Word(Table("hhea", 36), 34);
                advances = Table("hmtx", 4 * widths);
                Names();
                Codes();
            }
            catch (Exception) { Dispose(); if (map == null) s.Dispose(); throw; }
        }

        public void Dispose() { if (file != null) file.Dispose(); if (map != null) map.Dispose(); }

        byte[] Bytes(long at, int n)
        {
            if (n < 0 || at < 0 || at + n > file.Capacity) throw new InvalidDataException();
            byte[] r = new byte[n];
            file.ReadArray(at, r, 0, n);
            return r;
        }

        /// <summary>一个表的内容，没有这个表时返回 null。</summary>
        public byte[] Table(string name) { int[] t; return tables.TryGetValue(name, out t) ? Bytes(t[0], t[1]) : null; }
        byte[] Table(string name, int n) { return Bytes(tables[name][0], n); }

        void Names()
        {
            byte[] d = Table("name");
            int best = 0;
            for (int i = 0, text = Word(d, 4); i < Word(d, 2); i++)
            {
                int e = 6 + 12 * i, id = Word(d, e + 6), rank = Word(d, e + 4) == 0x409 ? 2 : 1;
                if (Word(d, e) != 3 || id != 1 && id != 2) continue;
                string v = Encoding.BigEndianUnicode.GetString(d, text + Word(d, e + 10), Word(d, e + 8));
                if (id == 1 && rank > best) { best = rank; Family = v; }
                if (id == 2 && (Style == null || rank == 2)) Style = v;
            }
            if (string.IsNullOrEmpty(Family)) throw new InvalidDataException();
        }

        void Codes()
        {
            codes = Table("cmap");
            for (int i = 0, best = 0; i < Word(codes, 2); i++)
            {
                int e = 4 + 8 * i, at = Long(codes, e + 4), kind = Word(codes, at), encoding = Word(codes, e + 2);
                int rank = kind == 12 ? 3 : kind != 4 ? 0 : Word(codes, e) == 3 && encoding == 1 ? 2 : Word(codes, e) == 0 ? 1 : 0; // 符号字体（encoding 0）不算
                if (rank > best) { best = rank; codeAt = at; codeKind = kind; }
            }
            if (codeKind == 0) throw new InvalidDataException();
        }

        /// <summary>字符对应的字形编号，没有时返回 0。</summary>
        public int Glyph(int c)
        {
            byte[] d = codes;
            int at = codeAt;
            if (codeKind == 12)
            {
                int a = 0, b = Long(d, at + 12);
                while (a < b) { int m = (a + b) / 2; if (Long(d, at + 16 + 12 * m + 4) < c) a = m + 1; else b = m; }
                int g = at + 16 + 12 * a;
                return a < Long(d, at + 12) && Long(d, g) <= c ? Long(d, g + 8) + c - Long(d, g) : 0;
            }
            if (c > 0xFFFF) return 0;
            int n = Word(d, at + 6) / 2, lo = 0, hi = n;
            while (lo < hi) { int m = (lo + hi) / 2; if (Word(d, at + 14 + 2 * m) < c) lo = m + 1; else hi = m; }
            if (lo == n) return 0;
            int first = Word(d, at + 16 + 2 * n + 2 * lo), delta = Word(d, at + 16 + 4 * n + 2 * lo), place = at + 16 + 6 * n + 2 * lo, offset = Word(d, place);
            if (c < first) return 0;
            if (offset == 0) return (c + delta) & 0xFFFF;
            int r = Word(d, place + offset + 2 * (c - first));
            return r == 0 ? 0 : (r + delta) & 0xFFFF;
        }

        /// <summary>占的宽度，单位是字号。</summary>
        public double Advance(int glyph) { return (double)Word(advances, 4 * Math.Min(glyph, widths - 1)) / em; }

        /// <summary>轮廓，每一段是三次曲线的八个数，单位是字号，y 向下。</summary>
        public List<double[]> Outline(int glyph)
        {
            List<double[]> r = new List<double[]>();
            Draw(glyph, 1.0 / em, 0, 0, 1.0 / em, 0, 0, r, 0);
            return r;
        }

        void Draw(int glyph, double a, double b, double c, double d, double e, double f, List<double[]> r, int deep)
        {
            if (glyph < 0 || glyph >= glyphs || deep > 5) return;
            byte[] l = Bytes(tables["loca"][0] + (long)glyph * (wide ? 4 : 2), wide ? 8 : 4);
            int from = wide ? Long(l, 0) : 2 * Word(l, 0), to = wide ? Long(l, 4) : 2 * Word(l, 2);
            if (to - from < 12) return; // 空格
            byte[] g = Bytes(tables["glyf"][0] + (long)from, to - from);
            int n = Short(g, 0), at = 10;
            if (n < 0) // 由几个别的字形拼成，例如带重音的字母
            {
                int flags;
                do
                {
                    flags = Word(g, at);
                    int part = Word(g, at + 2);
                    double x, y, p = 1, q = 0, s = 0, t = 1;
                    if ((flags & 1) != 0) { x = Short(g, at + 4); y = Short(g, at + 6); at += 8; } else { x = (sbyte)g[at + 4]; y = (sbyte)g[at + 5]; at += 6; }
                    if ((flags & 2) == 0) x = y = 0; // 按顶点对齐的写法极少见
                    if ((flags & 8) != 0) { p = t = Short(g, at) / 16384.0; at += 2; }
                    else if ((flags & 0x40) != 0) { p = Short(g, at) / 16384.0; t = Short(g, at + 2) / 16384.0; at += 4; }
                    else if ((flags & 0x80) != 0) { p = Short(g, at) / 16384.0; q = Short(g, at + 2) / 16384.0; s = Short(g, at + 4) / 16384.0; t = Short(g, at + 6) / 16384.0; at += 8; }
                    Draw(part, a * p + c * q, b * p + d * q, a * s + c * t, b * s + d * t, a * x + c * y + e, b * x + d * y + f, r, deep + 1);
                } while ((flags & 0x20) != 0);
                return;
            }
            int[] ends = new int[n];
            for (int i = 0; i < n; i++, at += 2) ends[i] = Word(g, at);
            int count = n == 0 ? 0 : ends[n - 1] + 1;
            at += 2 + Word(g, at);
            byte[] flag = new byte[count];
            for (int i = 0; i < count; )
            {
                byte v = g[at++];
                int times = (v & 8) != 0 ? g[at++] + 1 : 1;
                while (times-- > 0 && i < count) flag[i++] = v;
            }
            double[] xs = new double[count], ys = new double[count];
            for (int i = 0, v = 0; i < count; i++) { if ((flag[i] & 2) != 0) v += (flag[i] & 16) != 0 ? g[at++] : -g[at++]; else if ((flag[i] & 16) == 0) { v += Short(g, at); at += 2; } xs[i] = v; }
            for (int i = 0, v = 0; i < count; i++) { if ((flag[i] & 4) != 0) v += (flag[i] & 32) != 0 ? g[at++] : -g[at++]; else if ((flag[i] & 32) == 0) { v += Short(g, at); at += 2; } ys[i] = v; }
            for (int i = 0; i < count; i++) { double x = xs[i], y = ys[i]; xs[i] = a * x + c * y + e; ys[i] = -(b * x + d * y + f); }
            for (int i = 0, first = 0; i < n; first = ends[i++] + 1) Contour(xs, ys, flag, first, ends[i] - first + 1, r);
        }

        // 相邻两个控制点的中间有一个省略了的顶点
        static void Contour(double[] xs, double[] ys, byte[] flag, int first, int n, List<double[]> r)
        {
            if (n < 2) return;
            int s = 0;
            while (s < n && (flag[first + s] & 1) == 0) s++;
            bool none = s == n;
            if (none) s = 0;
            int z = first + (s + n - 1) % n;
            double x = none ? (xs[first] + xs[z]) / 2 : xs[first + s], y = none ? (ys[first] + ys[z]) / 2 : ys[first + s], x0 = x, y0 = y, hx = 0, hy = 0;
            bool held = none;
            if (none) { hx = xs[first]; hy = ys[first]; }
            for (int k = 1; k <= n; k++)
            {
                int i = first + (s + k) % n;
                bool on = (flag[i] & 1) != 0;
                double px = k == n ? x0 : xs[i], py = k == n ? y0 : ys[i];
                if (k == n) on = true;
                if (!held) { if (on) { if (px != x || py != y) r.Add(Straight(x, y, px, py)); x = px; y = py; } else { hx = px; hy = py; held = true; } continue; }
                double ex = on ? px : (hx + px) / 2, ey = on ? py : (hy + py) / 2;
                r.Add(Bend(x, y, hx, hy, ex, ey));
                x = ex; y = ey;
                if (on) held = false; else { hx = px; hy = py; }
            }
        }

        public static double[] Straight(double x, double y, double ex, double ey)
        {
            return new double[] { x, y, x + (ex - x) / 3, y + (ey - y) / 3, x + (ex - x) * 2 / 3, y + (ey - y) * 2 / 3, ex, ey };
        }

        /// <summary>二次曲线改写成三次曲线。</summary>
        public static double[] Bend(double x, double y, double hx, double hy, double ex, double ey)
        {
            return new double[] { x, y, x + (hx - x) * 2 / 3, y + (hy - y) * 2 / 3, ex + (hx - ex) * 2 / 3, ey + (hy - ey) * 2 / 3, ex, ey };
        }

        // ---------- 连写字形 ----------

        /// <summary>Calibri 等字体把 ti、tt、ffi 画成一个连着的字形，没有对应的字符，要从 GSUB 表里查。返回字形编号 → 对应的几个字。</summary>
        public Dictionary<int, string> Joined(Dictionary<int, char> chars)
        {
            Dictionary<int, string> r = new Dictionary<int, string>();
            byte[] d = Table("GSUB");
            if (d == null || d.Length < 10) return r;
            int features = Word(d, 6), lookups = Word(d, 8);
            HashSet<int> use = new HashSet<int>();
            for (int i = 0; i < Word(d, features); i++)
            {
                int e = features + 2 + 6 * i;
                if (d[e] != 'l' || d[e + 1] != 'i' || d[e + 2] != 'g' || d[e + 3] != 'a') continue;
                int f = features + Word(d, e + 4);
                for (int j = 0; j < Word(d, f + 2); j++) use.Add(Word(d, f + 4 + 2 * j));
            }
            foreach (int i in use)
            {
                int look = lookups + Word(d, lookups + 2 + 2 * i);
                for (int j = 0; j < Word(d, look + 4); j++)
                {
                    int s = look + Word(d, look + 6 + 2 * j), kind = Word(d, look);
                    if (kind == 7) { kind = Word(d, s + 2); s += Long(d, s + 4); }
                    if (kind != 4) continue;
                    List<int> first = Coverage(d, s + Word(d, s + 2));
                    for (int k = 0; k < Word(d, s + 4) && k < first.Count; k++)
                    {
                        char start, c;
                        if (!chars.TryGetValue(first[k], out start)) continue;
                        int set = s + Word(d, s + 6 + 2 * k);
                        for (int l = 0; l < Word(d, set); l++)
                        {
                            int g = set + Word(d, set + 2 + 2 * l), n = Word(d, g + 2);
                            string text = start.ToString();
                            for (int p = 0; p < n - 1 && text != null; p++) text = chars.TryGetValue(Word(d, g + 4 + 2 * p), out c) ? text + c : null;
                            if (text != null && text.Length < 5 && !r.ContainsKey(Word(d, g))) r.Add(Word(d, g), text);
                        }
                    }
                }
            }
            return r;
        }

        static List<int> Coverage(byte[] d, int at)
        {
            List<int> r = new List<int>();
            int n = Word(d, at + 2);
            if (Word(d, at) == 1) for (int i = 0; i < n; i++) r.Add(Word(d, at + 4 + 2 * i));
            else for (int i = 0; i < n; i++) for (int g = Word(d, at + 4 + 6 * i); g <= Word(d, at + 6 + 6 * i); g++) r.Add(g);
            return r;
        }

        static int Word(byte[] d, int i) { return d[i] << 8 | d[i + 1]; }
        static int Short(byte[] d, int i) { return (short)(d[i] << 8 | d[i + 1]); }
        static int Long(byte[] d, int i) { return d[i] << 24 | d[i + 1] << 16 | d[i + 2] << 8 | d[i + 3]; }
    }
}
