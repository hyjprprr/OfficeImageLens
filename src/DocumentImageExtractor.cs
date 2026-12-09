using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace ImageLens
{
    /// <summary>
    /// Word .docx 原图提取器。
    /// Word 的 InlineShape / Shape 都不暴露原始图片字节，但 .docx 本身是 OpenXML 包，
    /// 图片就在 word/media/ 里。本类从 document.xml 定位到图片关系，再读原始字节，
    /// 全程只读，不碰剪贴板、不修改文档。
    ///
    /// 浮动 Shape 链路：
    ///   Shape.Name -> wp:docPr/@name -> a:blip/@r:embed
    ///   -> word/_rels/document.xml.rels -> word/media/imageN.*
    /// 内嵌 InlineShape 链路：
    ///   ActiveDocument.InlineShapes 的 1-based 序号 -> 第 N 个 wp:inline 内的首个 a:blip
    ///   -> 同上关系表 -> word/media/imageN.*
    ///
    /// 限制：只处理主文档 part，页眉/页脚/文本框里的图片会回退剪贴板；
    /// 老式 .doc（二进制）无法用 ZipArchive 打开，也会回退。
    /// </summary>
    internal static class DocumentImageExtractor
    {
        private const string RelAttrNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string WpNs = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /// <summary>浮动 Shape：按 COM 形状名找原图字节，失败返回 null。</summary>
        public static byte[] TryExtractFloating(string docPath, string shapeName)
        {
            return TryExtract(docPath, false, shapeName, 0);
        }

        /// <summary>内嵌 InlineShape：按 1-based 序号找原图字节，失败返回 null。</summary>
        public static byte[] TryExtractInline(string docPath, int inlineIndex)
        {
            return TryExtract(docPath, true, null, inlineIndex);
        }

        private static byte[] TryExtract(string docPath, bool inline, string shapeName, int inlineIndex)
        {
            if (string.IsNullOrEmpty(docPath) || !File.Exists(docPath))
            {
                Log("miss: docx not found: " + docPath);
                return null;
            }

            try
            {
                // OneDrive 同步文件可能带独占锁，ReadWrite|Delete 覆盖常见共享场景。
                using (FileStream stream = new FileStream(docPath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete))
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    Dictionary<string, string> rels = LoadImageRels(zip);
                    if (rels.Count == 0)
                    {
                        Log("miss: no image rels in word/_rels/document.xml.rels");
                        return null;
                    }

                    ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                    if (docEntry == null)
                    {
                        Log("miss: no word/document.xml");
                        return null;
                    }

                    string embedId = FindEmbedId(docEntry, inline, shapeName, inlineIndex);
                    if (embedId == null)
                    {
                        Log("miss: no blip embed (inline=" + inline
                            + " name=" + shapeName + " index=" + inlineIndex + ")");
                        return null;
                    }

                    string mediaPath;
                    if (!rels.TryGetValue(embedId, out mediaPath))
                    {
                        Log("miss: rel " + embedId + " is not an image relationship");
                        return null;
                    }

                    ZipArchiveEntry media = zip.GetEntry(mediaPath);
                    if (media == null)
                    {
                        Log("miss: media entry not found: " + mediaPath);
                        return null;
                    }

                    using (MemoryStream ms = new MemoryStream())
                    using (Stream es = media.Open())
                    {
                        es.CopyTo(ms);
                        Log("HIT: " + (inline ? "inline#" + inlineIndex : "shape=" + shapeName)
                            + " embed=" + embedId + " -> " + mediaPath + " bytes=" + ms.Length);
                        return ms.ToArray();
                    }
                }
            }
            catch (Exception ex)
            {
                Log("ERROR: " + ex.GetType().Name + " " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 在 document.xml 里找目标图片的 r:embed。
        /// 浮动图按 wp:docPr 的 name 匹配；名字对不上时退化为首个 wp:anchor 的 blip
        /// （与 Excel 原图提取器同样的兜底，单图场景安全）。
        /// </summary>
        private static string FindEmbedId(ZipArchiveEntry docEntry, bool inline,
            string shapeName, int inlineIndex)
        {
            string chosen = null;
            string firstName = null;
            string firstEmbed = null;
            bool inInline = false;
            bool inAnchor = false;
            int inlineCounter = 0;
            string pendingName = null;

            using (XmlReader reader = XmlReader.Create(docEntry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element) continue;
                    string local = reader.LocalName;

                    if (local == "inline" && reader.NamespaceURI == WpNs)
                    {
                        inInline = true;
                        inAnchor = false;
                        inlineCounter++;
                        pendingName = null;
                    }
                    else if (local == "anchor" && reader.NamespaceURI == WpNs)
                    {
                        inAnchor = true;
                        inInline = false;
                        pendingName = null;
                    }
                    else if (local == "docPr" && reader.NamespaceURI == WpNs)
                    {
                        pendingName = reader.GetAttribute("name");
                    }
                    else if (local == "blip" && reader.NamespaceURI == ANs)
                    {
                        string embed = reader.GetAttribute("embed", RelAttrNs);
                        if (embed == null) continue;

                        if (inline)
                        {
                            if (inInline && inlineCounter == inlineIndex && chosen == null)
                                chosen = embed;
                        }
                        else
                        {
                            if (firstEmbed == null)
                            {
                                firstEmbed = embed;
                                firstName = pendingName;
                            }
                            if (inAnchor && !string.IsNullOrEmpty(pendingName)
                                && string.Equals(pendingName, shapeName, StringComparison.OrdinalIgnoreCase))
                                return embed;
                        }
                    }
                }
            }

            if (inline) return chosen;

            if (firstEmbed != null)
            {
                Log("shape name mismatch (COM=" + shapeName + " XML=" + firstName
                    + "), fallback to first blip");
            }
            return firstEmbed;
        }

        /// <summary>只读 image 类型的关系，避免把超链接等 rId 误当成图片。</summary>
        private static Dictionary<string, string> LoadImageRels(ZipArchive zip)
        {
            var rels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            ZipArchiveEntry entry = zip.GetEntry("word/_rels/document.xml.rels");
            if (entry == null) return rels;

            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") continue;
                    string type = reader.GetAttribute("Type");
                    if (type == null || !type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)) continue;

                    string id = reader.GetAttribute("Id");
                    string target = reader.GetAttribute("Target");
                    if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
                    rels[id] = NormalizePartPath(target);
                }
            }
            return rels;
        }

        /// <summary>把相对 Target 拼到 word/ 目录并归一化 ../ 与 /。</summary>
        private static string NormalizePartPath(string target)
        {
            string s = (target ?? "").Replace('\\', '/');
            string raw = s.StartsWith("/") ? s.Substring(1) : "word/" + s;
            var stack = new List<string>();
            foreach (string part in raw.Split('/'))
            {
                if (string.IsNullOrEmpty(part) || part == ".") continue;
                if (part == "..")
                {
                    if (stack.Count > 0) stack.RemoveAt(stack.Count - 1);
                    continue;
                }
                stack.Add(part);
            }
            return string.Join("/", stack.ToArray());
        }

        private static void Log(string message)
        {
            Logger.WriteThrottled("W_DOCIMG", "W doc extract " + message);
        }
    }
}
