using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace ImageLens
{
    /// <summary>
    /// PowerPoint .pptx 原图提取器。全程只读，不碰剪贴板、不修改演示文稿。
    ///
    /// 链路：
    ///   Slide.SlideIndex (1-based)
    ///     -> presentation.xml 的 sldIdLst 第 N 个 p:sldId 的 r:id
    ///     -> ppt/_rels/presentation.xml.rels -> ppt/slides/slideN.xml
    ///     -> p:pic 的 p:cNvPr/@name 匹配 shape.Name
    ///     -> p:blipFill/a:blip/@r:embed
    ///     -> ppt/slides/_rels/slideN.xml.rels -> ppt/media/imageN.*
    ///
    /// 限制：只处理真正的 p:pic。形状填充图片、组合内图片、SmartArt / 图表
    /// 不是顶层 p:pic，会回退剪贴板；老式二进制 .ppt 同理。
    /// </summary>
    internal static class PresentationImageExtractor
    {
        private const string RelAttrNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PNs = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /// <summary>
        /// 按幻灯片序号 + 形状 ID 取原图字节，失败返回 null。
        /// shapeId 来自 COM 的 Shape.Id，对应 OOXML 的 p:cNvPr/@id，是本方案的主键；
        /// shapeName 仅作名字精确匹配与尾号兜底——PowerPoint 的 COM 名字可能是英文
        /// （Picture 6），而文件里存的是本地化名字（图片 6），单靠名字会全军覆没。
        /// </summary>
        public static byte[] TryExtract(string pptxPath, int slideIndex, string shapeName, int shapeId)
        {
            if (string.IsNullOrEmpty(pptxPath) || !File.Exists(pptxPath))
            {
                Log("miss: pptx not found: " + pptxPath);
                return null;
            }
            if (slideIndex < 1 || (string.IsNullOrEmpty(shapeName) && shapeId < 1))
            {
                Log("miss: bad slideIndex=" + slideIndex + " shapeName=" + shapeName + " shapeId=" + shapeId);
                return null;
            }

            try
            {
                using (FileStream stream = new FileStream(pptxPath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete))
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    string slidePart = ResolveSlidePart(zip, slideIndex);
                    if (slidePart == null)
                    {
                        Log("miss: no slide part for index " + slideIndex);
                        return null;
                    }

                    ZipArchiveEntry slideEntry = zip.GetEntry(slidePart);
                    if (slideEntry == null)
                    {
                        Log("miss: slide entry not found: " + slidePart);
                        return null;
                    }

                    MatchResult match = FindEmbedId(slideEntry, shapeName, shapeId);
                    if (match == null || match.EmbedId == null)
                    {
                        Log("miss: no matching blip for id=" + shapeId + " name=" + shapeName
                            + " in " + slidePart + " (" + (match == null ? "no pics" : match.Detail) + ")");
                        return null;
                    }
                    string embedId = match.EmbedId;

                    Dictionary<string, string> rels = LoadImageRels(zip, slidePart);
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
                        Log("HIT: slide=" + slideIndex + " shape=" + shapeName + " id=" + shapeId
                            + " by=" + match.Method + " embed=" + embedId
                            + " -> " + mediaPath + " bytes=" + ms.Length);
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
        /// 优先按演示顺序映射真实 slide part；失败时退回 slideN.xml 命名约定。
        /// 幻灯片被拖动重排后，part 名和 SlideIndex 不一定同号，映射更可靠。
        /// </summary>
        private static string ResolveSlidePart(ZipArchive zip, int slideIndex)
        {
            string mapped = ResolveSlidePartByPresentationOrder(zip, slideIndex);
            if (mapped != null) return mapped;

            string fallback = "ppt/slides/slide" + slideIndex + ".xml";
            return zip.GetEntry(fallback) != null ? fallback : null;
        }

        private static string ResolveSlidePartByPresentationOrder(ZipArchive zip, int slideIndex)
        {
            try
            {
                ZipArchiveEntry pres = zip.GetEntry("ppt/presentation.xml");
                ZipArchiveEntry relsEntry = zip.GetEntry("ppt/_rels/presentation.xml.rels");
                if (pres == null || relsEntry == null) return null;

                var rels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using (XmlReader reader = XmlReader.Create(relsEntry.Open()))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") continue;
                        string type = reader.GetAttribute("Type");
                        // 只收 slide，排除 slideMaster / slideLayout / notesSlide
                        if (type == null || !type.EndsWith("/slide", StringComparison.OrdinalIgnoreCase)) continue;

                        string id = reader.GetAttribute("Id");
                        string target = reader.GetAttribute("Target");
                        if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                            rels[id] = NormalizePartPath("ppt", target);
                    }
                }

                int counter = 0;
                using (XmlReader reader = XmlReader.Create(pres.Open()))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sldId") continue;
                        counter++;
                        if (counter != slideIndex) continue;

                        string rid = reader.GetAttribute("id", RelAttrNs);
                        string part;
                        if (rid != null && rels.TryGetValue(rid, out part)) return part;
                    }
                }
            }
            catch (Exception ex)
            {
                Log("slide map error: " + ex.GetType().Name + " " + ex.Message);
            }
            return null;
        }

        private sealed class MatchResult
        {
            public string EmbedId;
            public string Method;
            public string Detail;
        }

        /// <summary>
        /// 在 slide XML 里给目标图片找 a:blip 的 r:embed。
        /// 优先级：名字精确 > 名字尾号 > 形状 ID（COM Shape.Id == p:cNvPr/@id） > 单图兜底。
        /// 只统计 p:pic；形状填充里的 blip 不算。多图且所有键都对不上时不猜，
        /// 免得把隔壁那张图的原图塞进看板。
        /// </summary>
        private static MatchResult FindEmbedId(ZipArchiveEntry slideEntry, string shapeName, int shapeId)
        {
            var pics = new List<PicInfo>();
            bool inPic = false;
            int picDepth = -1;
            string pendingName = null;
            int pendingId = 0;

            using (XmlReader reader = XmlReader.Create(slideEntry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.EndElement && picDepth >= 0
                        && reader.Depth == picDepth)
                    {
                        inPic = false;
                        picDepth = -1;
                        continue;
                    }

                    if (reader.NodeType != XmlNodeType.Element) continue;

                    if (reader.LocalName == "pic" && reader.NamespaceURI == PNs)
                    {
                        inPic = true;
                        picDepth = reader.Depth;
                        pendingName = null;
                        pendingId = 0;
                        continue;
                    }

                    if (!inPic) continue;

                    if (reader.LocalName == "cNvPr" && reader.NamespaceURI == PNs)
                    {
                        pendingName = reader.GetAttribute("name");
                        string idText = reader.GetAttribute("id");
                        int parsed;
                        pendingId = int.TryParse(idText, out parsed) ? parsed : 0;
                    }
                    else if (reader.LocalName == "blip" && reader.NamespaceURI == ANs)
                    {
                        string embed = reader.GetAttribute("embed", RelAttrNs);
                        if (embed == null) continue;
                        if (pics.Exists(delegate(PicInfo p) { return p.EmbedId == embed; })) continue;
                        pics.Add(new PicInfo(pendingId, pendingName, embed));
                    }
                }
            }

            string detail = DescribePics(pics);

            // 1) 名字精确匹配（部分版本 COM 名与 XML 名一致）。
            if (!string.IsNullOrEmpty(shapeName))
            {
                PicInfo hit = pics.Find(delegate(PicInfo p)
                {
                    return string.Equals(p.Name, shapeName, StringComparison.OrdinalIgnoreCase);
                });
                if (hit != null)
                    return new MatchResult { EmbedId = hit.EmbedId, Method = "name=" + shapeName, Detail = detail };
            }

            // 2) 尾号兜底：COM "Picture 6" 对 XML "图片 6"。仅当唯一命中才采用。
            int comSuffix = TrailingNumber(shapeName);
            if (comSuffix > 0)
            {
                var candidates = pics.FindAll(delegate(PicInfo p) { return TrailingNumber(p.Name) == comSuffix; });
                if (candidates.Count == 1)
                    return new MatchResult
                    {
                        EmbedId = candidates[0].EmbedId,
                        Method = "suffix=" + comSuffix,
                        Detail = detail
                    };
                if (candidates.Count > 1)
                    Log("ambiguous suffix " + comSuffix + ", " + detail);
            }

            // 3) COM Shape.Id 对应 p:cNvPr/@id，本地化名字对不上时的稳定主键。
            if (shapeId > 0)
            {
                PicInfo hit = pics.Find(delegate(PicInfo p) { return p.Id == shapeId; });
                if (hit != null)
                    return new MatchResult { EmbedId = hit.EmbedId, Method = "id=" + shapeId, Detail = detail };
            }

            // 4) 单图兜底：一页只有一张图时，名字/ID 全错也只能是它。
            if (pics.Count == 1)
            {
                Log("single pic fallback (COM id=" + shapeId + " name=" + shapeName + "), " + detail);
                return new MatchResult { EmbedId = pics[0].EmbedId, Method = "single-pic", Detail = detail };
            }

            return new MatchResult { EmbedId = null, Method = "none", Detail = detail };
        }

        private sealed class PicInfo
        {
            public int Id;
            public string Name;
            public string EmbedId;

            public PicInfo(int id, string name, string embedId)
            {
                Id = id;
                Name = name;
                EmbedId = embedId;
            }
        }

        private static int TrailingNumber(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int end = text.Length;
            while (end > 0 && char.IsWhiteSpace(text[end - 1])) end--;
            int start = end;
            while (start > 0 && char.IsDigit(text[start - 1])) start--;
            if (start == end) return 0;
            int value;
            return int.TryParse(text.Substring(start, end - start), out value) ? value : 0;
        }

        private static string DescribePics(List<PicInfo> pics)
        {
            var parts = new List<string>();
            foreach (PicInfo p in pics)
                parts.Add("id=" + p.Id + "/name=" + (p.Name ?? "") + "/" + p.EmbedId);
            return "pics[" + pics.Count + "]: " + string.Join("; ", parts.ToArray());
        }

        /// <summary>只读 image 类型的关系，避免把超链接等 rId 误当图片。</summary>
        private static Dictionary<string, string> LoadImageRels(ZipArchive zip, string slidePart)
        {
            var rels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string relsPart = GetRelsPartPath(slidePart);
            ZipArchiveEntry entry = zip.GetEntry(relsPart);
            if (entry == null) return rels;

            int slash = slidePart.LastIndexOf('/');
            string baseDir = slash >= 0 ? slidePart.Substring(0, slash) : "ppt/slides";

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
                    rels[id] = NormalizePartPath(baseDir, target);
                }
            }
            return rels;
        }

        private static string GetRelsPartPath(string partPath)
        {
            int slash = partPath.LastIndexOf('/');
            if (slash < 0) return "_rels/" + partPath + ".rels";
            return partPath.Substring(0, slash + 1) + "_rels/"
                + partPath.Substring(slash + 1) + ".rels";
        }

        /// <summary>把相对 Target 拼到基目录并归一化 ../ 与 /。</summary>
        private static string NormalizePartPath(string baseDir, string target)
        {
            string s = (target ?? "").Replace('\\', '/');
            string raw = s.StartsWith("/") ? s.Substring(1) : baseDir + "/" + s;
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
            Logger.WriteThrottled("P_PPTIMG", "P ppt extract " + message);
        }
    }
}
