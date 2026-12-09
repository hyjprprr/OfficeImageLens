using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace ImageLens
{
    /// <summary>
    /// Excel 365「图片置于单元格中」的原图提取器。
    /// 这类图片不在 Shapes 集合，只有 CopyPicture 能拿到显示尺寸的缩略图；
    /// 原图实际存放在 xlsx 的 xl/media/ 里，通过一套 richValue 关系表关联到单元格。
    /// 完整链路：
    ///   sheet.xml 单元格 vm 属性 (1-based)
    ///     -> metadata.xml valueMetadata[vm-1] 的 &lt;rc t="X" v="N"/&gt;
    ///     -> rdrichvalue.xml 第 N 个 &lt;rv&gt; 的第一个 &lt;v&gt; (LocalImageIdentifier)
    ///     -> richValueRel.xml 第 L 个 &lt;rel&gt; 的 r:id
    ///     -> richValueRel.xml.rels 的 Target -> xl/media/imageN.png
    /// 全程只读，不修改工作簿。
    /// </summary>
    internal static class CellImageExtractor
    {
        private const string RelAttrNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string RichDataNs = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

        /// <summary>从工作簿里提取指定单元格的原图字节，失败返回 null。</summary>
        public static byte[] TryExtract(string workbookPath, string sheetName, string cellAddress)
        {
            if (string.IsNullOrEmpty(workbookPath) || !File.Exists(workbookPath))
            {
                Log("miss: workbook not found: " + workbookPath);
                return null;
            }
            string addr = NormalizeAddress(cellAddress);
            if (string.IsNullOrEmpty(addr))
            {
                Log("miss: empty address");
                return null;
            }

            try
            {
                // OneDrive 同步文件需要 FileShare.Delete；缺这个位即使 Excel 没独占也会报
                // "文件正被另一个进程使用"。ReadWrite|Delete 覆盖所有共享场景。
                using (FileStream stream = new FileStream(workbookPath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete))
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    string sheetPart = ResolveSheetPart(zip, sheetName);
                    if (sheetPart == null)
                    {
                        Log("miss: sheet part for " + sheetName);
                        return null;
                    }

                    int vm = FindCellVm(zip, sheetPart, addr);
                    if (vm < 1)
                    {
                        Log("miss: no vm for " + addr + " in " + sheetPart);
                        return null;
                    }

                    // 主线：vm -> metadata -> richvalue -> richvaluerel -> media
                    string relId = ResolveRelIdFullChain(zip, vm);
                    string chain = "full";
                    if (relId == null)
                    {
                        // 兜底：多数工作簿里索引是天然对齐的，vm 直接就是第 vm 个 rel。
                        relId = ResolveRelIdByIndex(zip, vm);
                        chain = "index-fallback";
                    }
                    if (relId == null)
                    {
                        Log("miss: vm=" + vm + " -> no rel id");
                        return null;
                    }

                    string mediaPath = ResolveMediaPath(zip, relId);
                    if (mediaPath == null)
                    {
                        Log("miss: rel=" + relId + " -> no media target");
                        return null;
                    }

                    ZipArchiveEntry entry = zip.GetEntry(mediaPath);
                    if (entry == null)
                    {
                        Log("miss: media entry not found: " + mediaPath);
                        return null;
                    }

                    using (MemoryStream ms = new MemoryStream())
                    using (Stream es = entry.Open())
                    {
                        es.CopyTo(ms);
                        Log("HIT: " + addr + " vm=" + vm + " chain=" + chain
                            + " rel=" + relId + " -> " + mediaPath + " bytes=" + ms.Length);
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
        /// 提取浮动图片（Shapes 集合里的 Picture）的原图字节。
        /// 链路：sheet rels -> drawing part -> pic[cNvPr name] 的 a:blip r:embed
        ///   -> drawing rels -> xl/media/imageN.png
        /// 全程不走剪贴板，避免 Copy() 让 Excel 进入复制模式、隐藏布局按钮。
        /// </summary>
        public static byte[] TryExtractShape(string workbookPath, string sheetName, string shapeName)
        {
            if (string.IsNullOrEmpty(workbookPath) || !File.Exists(workbookPath)) return null;
            if (string.IsNullOrEmpty(shapeName)) return null;

            try
            {
                using (FileStream stream = new FileStream(workbookPath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete))
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    string sheetPart = ResolveSheetPart(zip, sheetName);
                    if (sheetPart == null) return null;

                    // sheet1.xml -> sheet1.xml.rels -> drawing part
                    string relsPart = GetRelsPartPath(sheetPart);
                    string drawingPart = ResolveTargetByType(zip, relsPart, "/drawing");
                    if (drawingPart == null)
                    {
                        Log("shape miss: no drawing part for " + sheetName);
                        return null;
                    }

                    // drawing part 里按 name 找 pic 的 a:blip r:embed
                    string embedId = FindShapeEmbedId(zip, drawingPart, shapeName);
                    if (embedId == null)
                    {
                        Log("shape miss: no blip embed for name=" + shapeName + " in " + drawingPart);
                        return null;
                    }

                    string mediaPath = ResolveDrawingImagePath(zip, drawingPart, embedId);
                    if (mediaPath == null)
                    {
                        Log("shape miss: embed=" + embedId + " -> no media target");
                        return null;
                    }

                    ZipArchiveEntry entry = zip.GetEntry(mediaPath);
                    if (entry == null) return null;

                    using (MemoryStream ms = new MemoryStream())
                    using (Stream es = entry.Open())
                    {
                        es.CopyTo(ms);
                        Log("shape HIT: " + shapeName + " -> " + mediaPath + " bytes=" + ms.Length);
                        return ms.ToArray();
                    }
                }
            }
            catch (Exception ex)
            {
                Log("shape ERROR: " + ex.GetType().Name + " " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 把相对 Target 拼到基目录并归一化 ".."/"."。
        /// 用分段栈处理，避免字符串删除多删/少删斜杠（曾经把
        /// xl/worksheets/../drawings/... 错算成 xldrawings/... 导致原图提取失败）。
        /// </summary>
        private static string CombinePartPath(string baseDir, string target)
        {
            string s = target == null ? "" : target.Replace('\\', '/');
            if (s.StartsWith("/")) s = s.Substring(1);
            else s = baseDir + "/" + s;

            string[] parts = s.Split('/');
            var stack = new List<string>();
            foreach (string part in parts)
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

        /// <summary>xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels。</summary>
        private static string GetRelsPartPath(string partPath)
        {
            int slash = partPath.LastIndexOf('/');
            if (slash < 0) return "_rels/" + partPath + ".rels";
            return partPath.Substring(0, slash + 1) + "_rels/"
                + partPath.Substring(slash + 1) + ".rels";
        }

        /// <summary>在 rels part 里按 Type 后缀找第一个 Target，归一化成完整 part 路径。</summary>
        private static string ResolveTargetByType(ZipArchive zip, string relsPart, string typeSuffix)
        {
            ZipArchiveEntry entry = zip.GetEntry(relsPart);
            if (entry == null) return null;
            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
                    {
                        string type = reader.GetAttribute("Type");
                        if (type == null || !type.EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase)) continue;
                        string target = reader.GetAttribute("Target");
                        if (target == null) continue;
                        int slash = relsPart.IndexOf("/_rels/");
                        string baseDir = slash >= 0 ? relsPart.Substring(0, slash) : "xl";
                        return CombinePartPath(baseDir, target);
                    }
                }
            }
            return null;
        }

        /// <summary>
        /// 在 drawing XML 里按 cNvPr 的 name 找 pic 的 a:blip r:embed。
        /// Excel COM 的 shape.Name 可能是本地化名（"Picture 1"）而 XML 存的是作者名
        /// （"图片 1"），两者对不上；因此先按 name 精确匹配，找不到再取第一个 blip。
        /// 单个浮动图片时取第一个是安全的；多个图片时优先名字匹配。
        /// </summary>
        private static string FindShapeEmbedId(ZipArchive zip, string drawingPart, string shapeName)
        {
            ZipArchiveEntry entry = zip.GetEntry(drawingPart);
            if (entry == null) return null;

            string firstName = null;
            string firstEmbed = null;

            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "cNvPr") continue;
                    string name = reader.GetAttribute("name");

                    // 往后扫到相邻的 blip 读取 r:embed
                    string embed = null;
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "blip")
                        {
                            embed = reader.GetAttribute("embed", RelAttrNs);
                            break;
                        }
                        // 遇到下一个 pic 就停
                        if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "cNvPr") break;
                    }

                    if (firstEmbed == null && embed != null)
                    {
                        firstEmbed = embed;
                        firstName = name;
                    }

                    if (embed != null && !string.IsNullOrEmpty(name)
                        && string.Equals(name, shapeName, StringComparison.OrdinalIgnoreCase))
                    {
                        return embed;
                    }
                }
            }

            if (firstEmbed != null)
            {
                Log("shape name mismatch (COM=" + shapeName + " XML=" + firstName
                    + "), fallback to first blip");
            }
            return firstEmbed;
        }

        /// <summary>drawing rels 里 embedId -> media part 路径。</summary>
        private static string ResolveDrawingImagePath(ZipArchive zip, string drawingPart, string embedId)
        {
            string relsPart = GetRelsPartPath(drawingPart);
            ZipArchiveEntry entry = zip.GetEntry(relsPart);
            if (entry == null) return null;
            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") continue;
                    string id = reader.GetAttribute("Id");
                    if (!string.Equals(id, embedId, StringComparison.OrdinalIgnoreCase)) continue;
                    string target = reader.GetAttribute("Target");
                    if (target == null) return null;
                    int slash = relsPart.IndexOf("/_rels/");
                    string baseDir = slash >= 0 ? relsPart.Substring(0, slash) : "xl";
                    return CombinePartPath(baseDir, target);
                }
            }
            return null;
        }

        /// <summary>去掉 Selection.Address() 带来的 $ 绝对引用符号：$I$22 -> I22。</summary>
        private static string NormalizeAddress(string address)
        {
            if (string.IsNullOrEmpty(address)) return null;
            // 多区域地址只取第一段逗号前的部分
            int comma = address.IndexOf(',');
            if (comma >= 0) address = address.Substring(0, comma);
            return address.Replace("$", "").Trim();
        }

        /// <summary>工作表名字 -> xlsx 内的 part 路径（按 workbook.xml 的映射）。</summary>
        private static string ResolveSheetPart(ZipArchive zip, string sheetName)
        {
            string fallback = "xl/worksheets/sheet1.xml";
            if (string.IsNullOrEmpty(sheetName)) return fallback;

            try
            {
                ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
                ZipArchiveEntry wbRelEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                if (wbEntry == null) return fallback;

                var rels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                if (wbRelEntry != null)
                {
                    using (XmlReader reader = XmlReader.Create(wbRelEntry.Open()))
                    {
                        while (reader.Read())
                        {
                            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
                            {
                                string id = reader.GetAttribute("Id");
                                string target = reader.GetAttribute("Target");
                                string type = reader.GetAttribute("Type");
                                if (id != null && target != null && type != null
                                    && type.EndsWith("/worksheet", StringComparison.OrdinalIgnoreCase))
                                {
                                    rels[id] = NormalizePartPath(target);
                                }
                            }
                        }
                    }
                }

                using (XmlReader reader = XmlReader.Create(wbEntry.Open()))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet")
                        {
                            string name = reader.GetAttribute("name");
                            if (!string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase)) continue;
                            // GetAttribute 带命名空间时第一个参数是本地名 "id"，不能写 "r:id"。
                            string rid = reader.GetAttribute("id", RelAttrNs);
                            if (rid != null && rels.ContainsKey(rid)) return rels[rid];
                        }
                    }
                }
            }
            catch
            {
                // 解析映射失败时退回默认第一个工作表
            }
            return fallback;
        }

        /// <summary>在 sheet XML 里找指定单元格的 vm 属性。</summary>
        private static int FindCellVm(ZipArchive zip, string sheetPart, string cellAddress)
        {
            ZipArchiveEntry entry = zip.GetEntry(sheetPart);
            if (entry == null) return -1;

            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
                    {
                        string r = reader.GetAttribute("r");
                        if (!string.Equals(r, cellAddress, StringComparison.OrdinalIgnoreCase)) continue;
                        string vm = reader.GetAttribute("vm");
                        int value;
                        if (int.TryParse(vm, out value)) return value;
                        return -1;
                    }
                }
            }
            return -1;
        }

        /// <summary>
        /// 完整映射链：vm(1-based) -> metadata.xml valueMetadata[vm-1] 的 rc v
        ///   -> rdrichvalue.xml 第 v 个 rv 的第一个 v (LocalImageIdentifier)
        ///   -> richValueRel.xml 第 L 个 rel 的 r:id
        /// </summary>
        private static string ResolveRelIdFullChain(ZipArchive zip, int vm)
        {
            try
            {
                int richTypeIndex = -1;
                int metadataTypeIndex = 0;
                int bkIndex = 0;
                int rvIndex = -1;

                ZipArchiveEntry metaEntry = zip.GetEntry("xl/metadata.xml");
                if (metaEntry == null) return null;
                using (XmlReader reader = XmlReader.Create(metaEntry.Open()))
                {
                    bool inValueMetadata = false;
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element) continue;
                        switch (reader.LocalName)
                        {
                            case "metadataType":
                                metadataTypeIndex++;
                                string mtName = reader.GetAttribute("name");
                                if (string.Equals(mtName, "XLRICHVALUE", StringComparison.OrdinalIgnoreCase))
                                    richTypeIndex = metadataTypeIndex;
                                break;
                            case "valueMetadata":
                                inValueMetadata = true;
                                break;
                            case "bk":
                                if (!inValueMetadata) break;
                                bkIndex++;
                                if (bkIndex == vm && reader.IsEmptyElement)
                                {
                                    // 空 bk，没有 rc
                                }
                                break;
                            case "rc":
                                if (!inValueMetadata || bkIndex != vm || richTypeIndex < 0) break;
                                int t, v;
                                if (int.TryParse(reader.GetAttribute("t"), out t)
                                    && t == richTypeIndex
                                    && int.TryParse(reader.GetAttribute("v"), out v))
                                {
                                    rvIndex = v;
                                }
                                break;
                        }
                    }
                }
                if (rvIndex < 0) return null;

                ZipArchiveEntry rvEntry = zip.GetEntry("xl/richData/rdrichvalue.xml");
                if (rvEntry == null) return null;
                int localImageId = -1;
                int rvCounter = 0;
                bool firstValue = false;
                using (XmlReader reader = XmlReader.Create(rvEntry.Open()))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "rv")
                        {
                            if (rvCounter == rvIndex) firstValue = true;
                            rvCounter++;
                        }
                        else if (firstValue && reader.NodeType == XmlNodeType.Element
                                 && reader.LocalName == "v" && reader.NamespaceURI == RichDataNs)
                        {
                            int id;
                            if (int.TryParse(reader.ReadElementContentAsString(), out id)) localImageId = id;
                            firstValue = false;
                        }
                    }
                }
                if (localImageId < 0) return null;

                return ResolveRelIdByIndex(zip, localImageId + 1);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>vm / localImageId -> richValueRel.xml 里第 index 个 &lt;rel&gt; 的 r:id（1-based）。</summary>
        private static string ResolveRelIdByIndex(ZipArchive zip, int index)
        {
            ZipArchiveEntry entry = zip.GetEntry("xl/richData/richValueRel.xml");
            if (entry == null || index < 1) return null;

            int counter = 0;
            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "rel")
                    {
                        counter++;
                        if (counter == index) return reader.GetAttribute("id", RelAttrNs);
                    }
                }
            }
            return null;
        }

        /// <summary>rId -> media 文件路径。</summary>
        private static string ResolveMediaPath(ZipArchive zip, string relId)
        {
            ZipArchiveEntry entry = zip.GetEntry("xl/richData/_rels/richValueRel.xml.rels");
            if (entry == null || relId == null) return null;

            using (XmlReader reader = XmlReader.Create(entry.Open()))
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
                    {
                        string id = reader.GetAttribute("Id");
                        if (!string.Equals(id, relId, StringComparison.OrdinalIgnoreCase)) continue;
                        string target = reader.GetAttribute("Target");
                        if (target == null) return null;
                        return NormalizeMediaPath(target);
                    }
                }
            }
            return null;
        }

        private static string NormalizePartPath(string target)
        {
            if (string.IsNullOrEmpty(target)) return target;
            string s = target.StartsWith("/") ? target.Substring(1) : "xl/" + target;
            return s.Replace('\\', '/');
        }

        private static string NormalizeMediaPath(string target)
        {
            if (string.IsNullOrEmpty(target)) return target;
            string s = target.Replace('\\', '/');
            // ../media/image14.png -> xl/richData/../media/image14.png -> xl/media/image14.png
            if (s.StartsWith("../")) s = "xl/richData/" + s;
            int idx;
            while ((idx = s.IndexOf("richData/../", StringComparison.Ordinal)) >= 0)
                s = s.Remove(idx, "richData/../".Length);
            return s;
        }

        private static void Log(string message)
        {
            Logger.WriteThrottled("CELLIMG", "cell extract " + message);
        }
    }
}
