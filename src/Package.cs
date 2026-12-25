// 直接读写 pptx 压缩包：取回原始 SVG 的画布原点，以及生成带指定东亚字体的格式模板。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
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

        /// <summary>PowerPoint 意外关闭时会留下临时文件。启动时在后台删掉自己一天以前留下的，不碰别的文件。</summary>
        public static void Tidy()
        {
            System.Threading.ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    foreach (string f in Directory.GetFiles(Path.GetTempPath(), "PptSvgEditable-*.*"))
                        if (System.Text.RegularExpressions.Regex.IsMatch(Path.GetFileName(f), @"^PptSvgEditable-[0-9a-f]{32}\.(svg|png|pptx)$") && File.GetLastWriteTimeUtc(f) < DateTime.UtcNow.AddDays(-1)) TryDelete(f);
                }
                catch (IOException) { } catch (UnauthorizedAccessException) { }
            });
        }

        public static void TryDelete(string path)
        {
            try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        /// <summary>返回 SVG 的 viewBox（x, y, 宽, 高）；没有 viewBox 时返回 null。</summary>
        public static float[] ViewBox(Stream svg)
        {
            XmlReaderSettings set = new XmlReaderSettings();
            set.DtdProcessing = DtdProcessing.Parse; set.XmlResolver = null; set.MaxCharactersFromEntities = 1000000; // Illustrator 会在文件头定义实体
            try
            {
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
            catch (XmlException) { return null; }
        }

        /// <summary>从演示文稿里取出指定图形的原始 SVG；找不到时返回 null。</summary>
        public static byte[] Svg(PPT.Slide slide, int shapeId)
        {
            return Read<byte[]>(slide, delegate(ZipArchive z, string part)
            {
                XmlElement b = (XmlElement)Load(z, part).SelectSingleNode("//*[local-name()='pic'][*/*[local-name()='cNvPr'][@id='" + shapeId + "']]//*[local-name()='svgBlip']");
                if (b == null) return null;
                using (Stream svg = z.GetEntry(Target(z, part, b.GetAttribute("embed", Rel))).Open())
                using (MemoryStream m = new MemoryStream()) { svg.CopyTo(m); return m.ToArray(); }
            });
        }

        /// <summary>当前页用到的全部图片（PNG、JPG 等），一个字节也没有改过。</summary>
        public static List<byte[]> Pictures(PPT.Slide slide)
        {
            return Read<List<byte[]>>(slide, delegate(ZipArchive z, string part)
            {
                List<byte[]> r = new List<byte[]>();
                HashSet<string> had = new HashSet<string>();
                int i = part.LastIndexOf('/') + 1;
                foreach (XmlElement e in Load(z, part.Substring(0, i) + "_rels/" + part.Substring(i) + ".rels").SelectNodes("//*[contains(@Type,'/image')][not(@TargetMode='External')]"))
                {
                    string at = new Uri(new Uri("http://x/" + part), e.GetAttribute("Target")).AbsolutePath.TrimStart('/');
                    ZipArchiveEntry file = z.GetEntry(at);
                    if (file == null || !had.Add(at) || at.EndsWith(".svg", StringComparison.OrdinalIgnoreCase) || at.EndsWith("mf", StringComparison.OrdinalIgnoreCase)) continue; // emf、wmf 是矢量图
                    using (Stream s = file.Open())
                    using (MemoryStream m = new MemoryStream()) { s.CopyTo(m); r.Add(m.ToArray()); }
                }
                return r;
            });
        }

        /// <summary>当前页在文件里的内容。有些格式（例如渐变的圆心）接口读不到，只能这样取。</summary>
        public static XmlDocument SlideXml(PPT.Slide slide) { return Read<XmlDocument>(slide, Load); }

        delegate T Reader<T>(ZipArchive z, string part);

        static T Read<T>(PPT.Slide slide, Reader<T> read) where T : class
        {
            string tmp = TempPptx();
            try
            {
                ((PPT.Presentation)slide.Parent).SaveCopyAs(tmp, PPT.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
                using (ZipArchive z = ZipFile.OpenRead(tmp))
                {
                    XmlElement s = (XmlElement)Load(z, "ppt/presentation.xml").SelectSingleNode("//*[local-name()='sldId'][@id='" + slide.SlideID + "']");
                    return s == null ? null : read(z, Target(z, "ppt/presentation.xml", s.GetAttribute("id", Rel)));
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
            return Template(app, delegate(PPT.Slide s)
            {
                foreach (string f in fonts)
                {
                    PPT.Shape b = s.Shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 0, 0, 50, 20);
                    b.TextFrame.WordWrap = Office.MsoTriState.msoFalse;
                    b.TextFrame.AutoSize = PPT.PpAutoSize.ppAutoSizeShapeToFitText;
                    b.TextFrame2.TextRange.Text = "x";
                    b.TextFrame2.TextRange.Font.Name = f;
                }
            }, delegate(XmlDocument d)
            {
                foreach (XmlElement e in d.SelectNodes("//*[local-name()='latin']"))
                {
                    XmlElement ea = d.CreateElement(e.Prefix, "ea", e.NamespaceURI);
                    ea.SetAttribute("typeface", e.GetAttribute("typeface"));
                    e.ParentNode.InsertAfter(ea, e);
                }
            });
        }

        /// <summary>生成模板文稿：第 i 个形状就是 looks[i]。图片填充里的 index 指 pictures 里的第几张。</summary>
        public static PPT.Presentation Template(PPT.Application app, List<XmlElement> looks, List<string> pictures)
        {
            return Template(app, delegate(PPT.Slide s)
            {
                foreach (string f in pictures) s.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 0, 0, 50, 50).Fill.UserPicture(f);
            }, delegate(XmlDocument d)
            {
                List<string> ids = new List<string>();
                XmlNode tree = d.SelectSingleNode("//*[local-name()='spTree']");
                foreach (XmlElement e in tree.SelectNodes("*[local-name()='sp']"))
                {
                    ids.Add(((XmlElement)e.SelectSingleNode(".//*[local-name()='blip']")).GetAttribute("embed", Rel));
                    tree.RemoveChild(e);
                }
                foreach (XmlElement look in looks)
                {
                    XmlElement e = (XmlElement)tree.AppendChild(d.ImportNode(look, true));
                    foreach (XmlElement b in e.SelectNodes(".//*[local-name()='blip'][@index]"))
                    {
                        b.SetAttribute("embed", Rel, ids[int.Parse(b.GetAttribute("index"), CultureInfo.InvariantCulture)]);
                        b.RemoveAttribute("index");
                    }
                }
            });
        }

        delegate void Fill(PPT.Slide s);
        delegate void Edit(XmlDocument d);

        static PPT.Presentation Template(PPT.Application app, Fill fill, Edit edit)
        {
            string raw = TempPptx(), done = TempPptx();
            PPT.Presentation p = app.Presentations.Add(Office.MsoTriState.msoFalse);
            try
            {
                fill(p.Slides.Add(1, PPT.PpSlideLayout.ppLayoutBlank));
                p.SaveCopyAs(raw, PPT.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
            }
            finally { p.Saved = Office.MsoTriState.msoTrue; p.Close(); }
            try
            {
                using (ZipArchive a = ZipFile.OpenRead(raw))
                using (ZipArchive b = ZipFile.Open(done, ZipArchiveMode.Create))
                    foreach (ZipArchiveEntry e in a.Entries)
                        using (Stream o = b.CreateEntry(e.FullName).Open())
                        {
                            if (e.FullName != "ppt/slides/slide1.xml") { using (Stream i = e.Open()) i.CopyTo(o); continue; }
                            XmlDocument d = Load(a, e.FullName);
                            edit(d);
                            using (XmlWriter w = XmlWriter.Create(o)) d.Save(w);
                        }
                // 用“无标题”方式打开，之后临时文件即可删除
                return app.Presentations.Open(done, Office.MsoTriState.msoTrue, Office.MsoTriState.msoTrue, Office.MsoTriState.msoFalse);
            }
            finally { TryDelete(raw); TryDelete(done); }
        }
    }
}
