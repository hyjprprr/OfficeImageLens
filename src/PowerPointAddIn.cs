using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using Extensibility;

namespace ImageLens
{
    [ComVisible(true)]
    [Guid("D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D12")]
    [ProgId("ImageLens.PowerPointAddin")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class PowerPointAddin : IDTExtensibility2
    {
        private PowerPointHost _host;

        public PowerPointAddin()
        {
            _host = new PowerPointHost();
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                if (_host != null) _host.Connect(application);
            }
            catch (Exception ex)
            {
                Logger.Error("PowerPoint OnConnection", ex);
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

    internal sealed class PowerPointHost : AddInBase
    {
        public PowerPointHost() : base("PowerPoint") { }

        protected override SelectionInfo ProbeSelection(dynamic application)
        {
            if (application == null) return null;

            dynamic window = null;
            dynamic selection = null;
            try
            {
                window = application.ActiveWindow;
                selection = window.Selection;
            }
            catch { return null; }
            if (window == null || selection == null) return null;

            dynamic shape = null;
            try
            {
                if ((int)selection.Type == OfficeShapeType.PpSelectionShapes
                    && (int)selection.ShapeRange.Count == 1)
                {
                    dynamic candidate = selection.ShapeRange[1];
                    int type = (int)candidate.Type;
                    if (type == OfficeShapeType.MsoPicture || type == OfficeShapeType.MsoLinkedPicture)
                    {
                        shape = candidate;
                    }
                }
            }
            catch { }

            if (shape == null) return null;

            string key;
            Rectangle bounds;
            int slideIndex = 0;
            string shapeName = null;
            int shapeType = 0;
            int shapeId = 0;
            try
            {
                dynamic parent = shape.Parent;
                slideIndex = (int)parent.SlideIndex;
                shapeName = (string)shape.Name;
                shapeType = (int)shape.Type;
                shapeId = (int)shape.Id;
                string slideName = (string)parent.Name;
                key = "P:" + slideName + ":" + shapeName + ":" + shapeId;
                bounds = GetBounds(window, shape);
            }
            catch
            {
                return null;
            }

            // 链接图片没有内嵌媒体字节，只能走剪贴板。
            Func<string, byte[]> extract = null;
            if (shapeType == OfficeShapeType.MsoPicture && slideIndex > 0
                && (!string.IsNullOrEmpty(shapeName) || shapeId > 0))
            {
                extract = delegate(string path)
                {
                    return PresentationImageExtractor.TryExtract(path, slideIndex, shapeName, shapeId);
                };
            }

            dynamic capturedShape = shape;
            return new SelectionInfo(key, bounds, PptCapture(application, capturedShape, extract));
        }

        /// <summary>
        /// 原图优先：先试 pptx 的 ppt/media 原始字节；失败才退回 Shape.Copy()。
        /// 两条路径都打 ORIGINAL / THUMB 标记。
        /// </summary>
        private static Func<Image> PptCapture(dynamic application, dynamic shape,
            Func<string, byte[]> extractOriginal)
        {
            return delegate
            {
                Image img = LoadOriginal(application, extractOriginal);
                if (img != null)
                {
                    Logger.WriteThrottled("P_CAPTURE",
                        "P capture: ORIGINAL " + img.Width + "x" + img.Height);
                    return img;
                }

                img = ClipboardImage.Capture(delegate { shape.Copy(); });
                Logger.WriteThrottled("P_CAPTURE",
                    "P capture: THUMB " + (img == null ? "NULL" : img.Width + "x" + img.Height));
                return img;
            };
        }

        /// <summary>
        /// 先直读磁盘上的 pptx；文档被独占或未保存时，
        /// 让 PowerPoint 自己 SaveCopyAs 一份临时副本再解析，用完删除。
        /// </summary>
        private static Image LoadOriginal(dynamic application, Func<string, byte[]> extractOriginal)
        {
            if (extractOriginal == null) return null;

            string pptxPath = ResolveLocalPresentationPath(application);
            Image img = BytesToImage(extractOriginal(pptxPath));
            if (img != null) return img;

            string tempPath = null;
            try
            {
                dynamic pres = application.ActivePresentation;
                if (pres == null) return null;

                tempPath = Path.Combine(Path.GetTempPath(),
                    "imagelens_ppt_" + Guid.NewGuid().ToString("N") + ".pptx");
                pres.SaveCopyAs(tempPath);
                Logger.WriteThrottled("P_SAVECOPY", "P saved presentation copy: " + tempPath);
                return BytesToImage(extractOriginal(tempPath));
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("P_SAVECOPY_ERR", "P SaveCopyAs failed: " + ex.Message);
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
                Logger.WriteThrottled("P_ORIGIMG", "P original image decode failed: " + ex.Message);
                return null;
            }
        }

        /// <summary>OneDrive 文档的 FullName 可能是网页 URL，需换成本地同步副本路径。</summary>
        private static string ResolveLocalPresentationPath(dynamic application)
        {
            string fullName = null;
            string name = null;
            try
            {
                dynamic pres = application.ActivePresentation;
                fullName = (string)pres.FullName;
                name = (string)pres.Name;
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
                        Logger.WriteThrottled("P_PPTFOUND", "P pptx local: " + found[0]);
                        return found[0];
                    }
                }
                catch { }
            }
            return null;
        }

        private static Rectangle GetBounds(dynamic window, dynamic shape)
        {
            float left = (float)shape.Left;
            float top = (float)shape.Top;
            float width = (float)shape.Width;
            float height = (float)shape.Height;

            int x = (int)window.PointsToScreenPixelsX(left);
            int y = (int)window.PointsToScreenPixelsY(top);
            int right = (int)window.PointsToScreenPixelsX(left + width);
            int bottom = (int)window.PointsToScreenPixelsY(top + height);

            // PPT 的 PointsToScreenPixelsX/Y 会随视图缩放返回屏幕坐标；
            // 把 Zoom 写进日志，缩放后若仍错位就能一眼看出不是换算漏项。
            double zoom = 100.0;
            try { zoom = (double)window.View.Zoom; }
            catch { }
            Rectangle bounds = new Rectangle(x, y, right - x, bottom - y);
            Logger.WriteThrottled("P_BOUNDS",
                "P bounds: L/T=" + left + "/" + top + " W/H=" + width + "/" + height
                + " zoom=" + zoom.ToString("F0") + "% => " + bounds);
            return bounds;
        }
    }
}
