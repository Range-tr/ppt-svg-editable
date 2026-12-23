// 直接读写 pptx 压缩包：取回原始 SVG 的画布原点，以及生成带指定东亚字体的格式模板。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    static class Package
    {
        const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        public static string TempPptx()
        {
            return Path.Combine(Path.GetTempPath(), "PptSvgEditable-" + Guid.NewGuid().ToString("N") + ".pptx");
        }

        public static void TryDelete(string path)
        {
            try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        /// <summary>返回 SVG 的 viewBox（x, y, 宽, 高）；没有 viewBox 时返回 null。</summary>
        public static float[] ViewBox(Stream svg)
        {
            XmlReaderSettings set = new XmlReaderSettings();
            set.DtdProcessing = DtdProcessing.Ignore; set.XmlResolver = null;
            using (XmlReader r = XmlReader.Create(svg, set))
            {
                r.MoveToContent();
                string v = r.GetAttribute("viewBox");
                if (v == null) return null;
                string[] p = v.Split(new char[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                if (p.Length != 4) return null;
                float[] n = new float[4];
                for (int i = 0; i < 4; i++)
                    if (!float.TryParse(p[i], NumberStyles.Float, CultureInfo.InvariantCulture, out n[i])) return null;
                return n[2] > 0 && n[3] > 0 ? n : null;
            }
        }

        /// <summary>从演示文稿里找到指定图形的原始 SVG，读取它的 viewBox。</summary>
        public static float[] ViewBox(PPT.Slide slide, int shapeId)
        {
            string tmp = TempPptx();
            try
            {
                ((PPT.Presentation)slide.Parent).SaveCopyAs(tmp, PPT.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
                using (ZipArchive z = ZipFile.OpenRead(tmp))
                {
                    XmlElement s = (XmlElement)Load(z, "ppt/presentation.xml").SelectSingleNode("//*[local-name()='sldId'][@id='" + slide.SlideID + "']");
                    if (s == null) return null;
                    string part = Target(z, "ppt/presentation.xml", s.GetAttribute("id", Rel));
                    XmlElement b = (XmlElement)Load(z, part).SelectSingleNode("//*[local-name()='pic'][*/*[local-name()='cNvPr'][@id='" + shapeId + "']]//*[local-name()='svgBlip']");
                    if (b == null) return null;
                    using (Stream svg = z.GetEntry(Target(z, part, b.GetAttribute("embed", Rel))).Open()) return ViewBox(svg);
                }
            }
            finally { TryDelete(tmp); }
        }

        static XmlDocument Load(ZipArchive z, string part)
        {
            XmlDocument d = new XmlDocument(); d.XmlResolver = null;
            using (Stream s = z.GetEntry(part).Open()) d.Load(s);
            return d;
        }

        static string Target(ZipArchive z, string part, string id)
        {
            int i = part.LastIndexOf('/');
            string dir = part.Substring(0, i + 1);
            XmlElement r = (XmlElement)Load(z, dir + "_rels/" + part.Substring(i + 1) + ".rels").SelectSingleNode("//*[@Id='" + id + "']");
            return new Uri(new Uri("http://x/" + dir), r.GetAttribute("Target")).AbsolutePath.TrimStart('/');
        }

        /// <summary>生成模板文稿：第 i 个文本框的东亚字体等于 fonts[i]（PowerPoint 的接口不允许直接设置西文字体）。</summary>
        public static PPT.Presentation Template(PPT.Application app, List<string> fonts)
        {
            string raw = TempPptx(), done = TempPptx();
            PPT.Presentation p = app.Presentations.Add(Office.MsoTriState.msoFalse);
            try
            {
                PPT.Slide s = p.Slides.Add(1, PPT.PpSlideLayout.ppLayoutBlank);
                foreach (string f in fonts)
                {
                    PPT.Shape b = s.Shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 0, 0, 50, 20);
                    b.TextFrame.WordWrap = Office.MsoTriState.msoFalse;
                    b.TextFrame.AutoSize = PPT.PpAutoSize.ppAutoSizeShapeToFitText;
                    b.TextFrame2.TextRange.Text = "x";
                    b.TextFrame2.TextRange.Font.Name = f;
                }
                p.SaveCopyAs(raw, PPT.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
            }
            finally { p.Saved = Office.MsoTriState.msoTrue; p.Close(); }
            try
            {
                using (ZipArchive a = ZipFile.OpenRead(raw))
                using (ZipArchive b = ZipFile.Open(done, ZipArchiveMode.Create))
                    foreach (ZipArchiveEntry e in a.Entries)
                        using (Stream i = e.Open())
                        using (Stream o = b.CreateEntry(e.FullName).Open())
                        {
                            if (e.FullName != "ppt/slides/slide1.xml") { i.CopyTo(o); continue; }
                            string x = new StreamReader(i, Encoding.UTF8).ReadToEnd();
                            x = Regex.Replace(x, "<a:latin typeface=\"([^\"]*)\"[^>]*/>", "$0<a:ea typeface=\"$1\"/>");
                            byte[] n = new UTF8Encoding(false).GetBytes(x);
                            o.Write(n, 0, n.Length);
                        }
                // 用“无标题”方式打开，之后临时文件即可删除
                return app.Presentations.Open(done, Office.MsoTriState.msoTrue, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse);
            }
            finally { TryDelete(raw); TryDelete(done); }
        }
    }
}
