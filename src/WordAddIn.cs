using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using Extensibility;

namespace ImageLens
{
    [ComVisible(true)]
    [Guid("D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D10")]
    [ProgId("ImageLens.WordAddin")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class WordAddin : IDTExtensibility2
    {
        private WordHost _host;

        public WordAddin()
        {
            _host = new WordHost();
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                if (_host != null) _host.Connect(application);
            }
            catch (Exception ex)
            {
                Logger.Error("Word OnConnection", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            if (_host != null) _host.Disconnect();
            _host = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            if (_host != null) _host.Disconnect();
            _host = null;
        }
    }

    internal sealed class WordHost : AddInBase
    {
        public WordHost() : base("Word") { }

        protected override SelectionInfo ProbeSelection(dynamic application)
        {
            if (application == null) return null;

            dynamic selection = null;
            try { selection = application.Selection; }
            catch { return null; }
            if (selection == null) return null;

            // 嵌入型图片：InlineShapes
            try
            {
                if ((int)selection.InlineShapes.Count == 1)
                {
                    dynamic shape = selection.InlineShapes[1];
                    int type = (int)shape.Type;
                    if (type == OfficeShapeType.WdInlineShapePicture
                        || type == OfficeShapeType.WdInlineShapeLinkedPicture)
                    {
                        string key = "W:I:" + (int)shape.Range.Start;
                        Rectangle bounds = GetBounds(application, shape.Range);

                        // 链接图片没有内嵌媒体字节，只能走剪贴板；
                        // 真正的嵌入型图片按 InlineShapes 序号去 docx 里找原图。
                        Func<string, byte[]> extract = null;
                        if (type == OfficeShapeType.WdInlineShapePicture)
                        {
                            int inlineIndex = FindInlineIndex(application, shape);
                            extract = delegate(string path)
                            {
                                return DocumentImageExtractor.TryExtractInline(path, inlineIndex);
                            };
                        }
                        return new SelectionInfo(key, bounds, WordCapture(application, shape, extract));
                    }
                }
            }
            catch { }

            // 浮动型图片：ShapeRange
            try
            {
                if ((int)selection.ShapeRange.Count == 1)
                {
                    dynamic shape = selection.ShapeRange[1];
                    int type = (int)shape.Type;
                    if (type == OfficeShapeType.MsoPicture || type == OfficeShapeType.MsoLinkedPicture)
                    {
                        string key = "W:S:" + (string)shape.Name;
                        Rectangle bounds = GetBounds(application, shape);

                        // 链接图片没有内嵌媒体字节，只能走剪贴板。
                        Func<string, byte[]> extract = null;
                        if (type == OfficeShapeType.MsoPicture)
                        {
                            string shapeName = (string)shape.Name;
                            extract = delegate(string path)
                            {
                                return DocumentImageExtractor.TryExtractFloating(path, shapeName);
                            };
                        }
                        return new SelectionInfo(key, bounds, WordCapture(application, shape, extract));
                    }
                }
            }
            catch { }

            return null;
        }

        /// <summary>
        /// 原图优先：先试 docx 的 word/media 原始字节；失败才退回 CopyAsPicture。
        /// 两条路径都打 ORIGINAL / THUMB 标记，日志里一眼能看出拿到的是哪种图。
        /// </summary>
        private static Func<Image> WordCapture(dynamic application, dynamic shape,
            Func<string, byte[]> extractOriginal)
        {
            return delegate
            {
                Image img = LoadOriginal(application, extractOriginal);
                if (img != null)
                {
                    Logger.WriteThrottled("W_CAPTURE",
                        "W capture: ORIGINAL " + img.Width + "x" + img.Height);
                    return img;
                }

                // InlineShape 没有 Copy 方法，只能选中后用 Selection.CopyAsPicture。
                img = ClipboardImage.Capture(delegate
                {
                    shape.Select();
                    application.Selection.CopyAsPicture();
                });
                Logger.WriteThrottled("W_CAPTURE",
                    "W capture: THUMB " + (img == null ? "NULL" : img.Width + "x" + img.Height));
                return img;
            };
        }

        /// <summary>
        /// 先直读磁盘上的 docx；文档被独占、未保存或刚插入新图时，
        /// 让 Word 自己 SaveCopyAs 一份临时副本再解析，用完删除。
        /// </summary>
        private static Image LoadOriginal(dynamic application, Func<string, byte[]> extractOriginal)
        {
            if (extractOriginal == null) return null;

            string docPath = ResolveLocalDocumentPath(application);
            Image img = BytesToImage(extractOriginal(docPath));
            if (img != null) return img;

            string tempPath = null;
            try
            {
                dynamic doc = application.ActiveDocument;
                if (doc == null) return null;

                tempPath = Path.Combine(Path.GetTempPath(),
                    "imagelens_doc_" + Guid.NewGuid().ToString("N") + ".docx");
                doc.SaveCopyAs(tempPath);
                Logger.WriteThrottled("W_SAVECOPY", "W saved document copy: " + tempPath);
                return BytesToImage(extractOriginal(tempPath));
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("W_SAVECOPY_ERR", "W SaveCopyAs failed: " + ex.Message);
                return null;
            }
            finally
            {
                if (tempPath != null)
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); }
                    catch { }
                }
            }
        }

        private static Image BytesToImage(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0) return null;
            try
            {
                using (MemoryStream stream = new MemoryStream(bytes))
                {
                    return new Bitmap(stream);
                }
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("W_ORIGIMG", "W original image decode failed: " + ex.Message);
                return null;
            }
        }

        /// <summary>用 Range.Start 在 ActiveDocument.InlineShapes 里反查 1-based 序号。</summary>
        private static int FindInlineIndex(dynamic application, dynamic shape)
        {
            try
            {
                int start = (int)shape.Range.Start;
                dynamic shapes = application.ActiveDocument.InlineShapes;
                int count = (int)shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic candidate = shapes.Item(i);
                    if ((int)candidate.Range.Start == start) return i;
                }
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("W_INLINEIDX", "W inline index failed: " + ex.Message);
            }
            return -1;
        }

        /// <summary>OneDrive 文档的 FullName 可能是网页 URL，需换成本地同步副本路径。</summary>
        private static string ResolveLocalDocumentPath(dynamic application)
        {
            string fullName = null;
            string name = null;
            try
            {
                dynamic doc = application.ActiveDocument;
                fullName = (string)doc.FullName;
                name = (string)doc.Name;
            }
            catch { }

            if (!string.IsNullOrEmpty(fullName)
                && !fullName.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                && !fullName.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                && File.Exists(fullName))
                return fullName;

            if (string.IsNullOrEmpty(name)) return null;

            string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            string[] roots = new string[]
            {
                Path.Combine(profile, "OneDrive"),
                Path.Combine(profile, "OneDrive - Personal"),
                Environment.GetEnvironmentVariable("OneDrive"),
                Environment.GetEnvironmentVariable("OneDriveConsumer")
            };

            foreach (string root in roots)
            {
                if (string.IsNullOrEmpty(root)) continue;
                try
                {
                    string[] found = Directory.GetFiles(root, name, SearchOption.AllDirectories);
                    if (found.Length > 0)
                    {
                        Logger.WriteThrottled("W_DOCFOUND", "W docx local: " + found[0]);
                        return found[0];
                    }
                }
                catch { }
            }
            return null;
        }

        /// <summary>Word 的 GetPoint 在图形没完整露出时会抛异常，交给上层隐藏浮层。</summary>
        private static Rectangle GetBounds(dynamic application, dynamic target)
        {
            dynamic window = application.ActiveWindow;
            int left = 0;
            int top = 0;
            int width = 0;
            int height = 0;

            window.GetPoint(ref left, ref top, ref width, ref height, target);

            // GetPoint 本身已按当前视图缩放返回屏幕像素；记录 Zoom 便于复现时区分
            // 「坐标换算错」和「布局按钮偏移错」两类问题。
            double zoom = 100.0;
            try { zoom = (double)window.View.Zoom.Percentage; }
            catch { }
            Logger.WriteThrottled("W_BOUNDS",
                "W bounds: rect=" + left + "/" + top + "/" + width + "/" + height
                + " zoom=" + zoom.ToString("F0") + "%");
            return new Rectangle(left, top, width, height);
        }
    }
}
