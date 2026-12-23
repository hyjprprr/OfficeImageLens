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
                        double widthPt = 0, heightPt = 0;
                        try { widthPt = (double)shape.Width; heightPt = (double)shape.Height; }
                        catch { }
                        Rectangle bounds = GetBounds(application, shape.Range, widthPt, heightPt);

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
                        double widthPt = 0, heightPt = 0;
                        try { widthPt = (double)shape.Width; heightPt = (double)shape.Height; }
                        catch { }
                        Rectangle bounds = GetBounds(application, shape, widthPt, heightPt);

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

        [StructLayout(LayoutKind.Sequential)]
        private struct WinRect
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WinPoint
        {
            public int X, Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WinMonitorInfo
        {
            public int cbSize;
            public WinRect rcMonitor;
            public WinRect rcWork;
            public uint dwFlags;
        }

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out WinRect rect);

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hWnd, uint dwFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromPoint(WinPoint pt, uint dwFlags);

        [DllImport("user32.dll")]
        private static extern bool GetMonitorInfo(IntPtr hMonitor, ref WinMonitorInfo info);

        /// <summary>
        /// Word 的 GetPoint 在图形没完整露出时会抛异常，交给上层隐藏浮层。
        ///
        /// 双屏不同缩放比时，GetPoint 返回的是「对象所在显示器的物理像素」（实测大屏 175%
        /// 下同一张图 969px，2K 屏 125% 下 692px，与截图量到的选区宽度一致），而浮层
        /// Form.Location / GetWindowRect / GetMonitorInfo 用的是宿主进程的系统 DPI 坐标系
        /// （120 DPI）。因此必须把 GetPoint 的物理坐标换算回宿主坐标系：
        ///
        ///   ratio = GetPoint 宽度 / (对象 point 宽 × Zoom × 系统 DPI / 72)
        ///   x_host = 屏起点_host + (x_phys - 屏起点_phys) / ratio
        ///
        /// 关键是「相对显示器起点」换算，不能把绝对坐标直接除以 ratio：大屏从 x=2560 开始，
        /// 直接乘 0.714 会把整个锚点左移 2560×(1-0.714)≈732px，按钮就会跑到图片左上角。
        /// ratio 由对象自身尺寸反推，不受 GetDpiForMonitor 在系统 DPI 感知进程里被虚拟化
        /// 成 120 的影响。
        /// </summary>
        private static Rectangle GetBounds(dynamic application, dynamic target,
            double widthPt, double heightPt)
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
            if (zoom <= 0) zoom = 100.0;

            int rawLeft = left, rawTop = top, rawWidth = width, rawHeight = height;
            IntPtr hwnd = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
            WinRect wr;
            string wrText = "none";
            if (hwnd != IntPtr.Zero && GetWindowRect(hwnd, out wr))
            {
                wrText = wr.Left + "/" + wr.Top + "/"
                    + (wr.Right - wr.Left) + "/" + (wr.Bottom - wr.Top);
            }

            if (widthPt > 15 && heightPt > 15 && width > 0 && height > 0)
            {
                int systemDpi = AddInBase.GetWindowDpi();
                double expectedW = widthPt * systemDpi / 72.0 * zoom / 100.0;
                double expectedH = heightPt * systemDpi / 72.0 * zoom / 100.0;

                if (expectedW > 20 && expectedH > 20)
                {
                    double ratio = width / expectedW;
                    double ratioH = height / expectedH;
                    if (ratio >= 0.5 && ratio <= 3.0 && Math.Abs(ratioH / ratio - 1.0) <= 0.20)
                    {
                        if (Math.Abs(ratio - 1.0) > 0.02)
                            ConvertPhysicalToHost(hwnd, ratio, ref left, ref top, ref width, ref height,
                                rawLeft, rawTop, rawWidth, rawHeight);
                    }
                    else
                    {
                        Logger.WriteThrottled("W_BOUNDS_STALE",
                            "W bounds REJECT: rect=" + rawLeft + "/" + rawTop + "/" + rawWidth + "/" + rawHeight
                            + " expected=" + expectedW.ToString("F0") + "/" + expectedH.ToString("F0")
                            + " ratio=" + ratio.ToString("F3") + " ratioH=" + ratioH.ToString("F3")
                            + " pt=" + widthPt.ToString("F1") + "/" + heightPt.ToString("F1")
                            + " zoom=" + zoom.ToString("F0") + "% systemDpi=" + systemDpi
                            + " winRect=" + wrText);
                        throw new InvalidOperationException("Word GetPoint coordinate scale is invalid");
                    }
                }
            }

            Logger.WriteThrottled("W_BOUNDS",
                "W bounds: rect=" + left + "/" + top + "/" + width + "/" + height
                + (rawLeft != left || rawTop != top || rawWidth != width
                    ? " raw=" + rawLeft + "/" + rawTop + "/" + rawWidth + "/" + rawHeight
                    : "")
                + " zoom=" + zoom.ToString("F0") + "% dpi=" + AddInBase.GetWindowDpi()
                + " pt=" + widthPt.ToString("F1") + "/" + heightPt.ToString("F1")
                + " winRect=" + wrText);
            return new Rectangle(left, top, width, height);
        }

        /// <summary>把 GetPoint 的物理像素坐标换算回宿主进程的系统 DPI 坐标空间。</summary>
        private static void ConvertPhysicalToHost(IntPtr hwnd, double ratio,
            ref int left, ref int top, ref int width, ref int height,
            int rawLeft, int rawTop, int rawWidth, int rawHeight)
        {
            IntPtr monitor = hwnd != IntPtr.Zero ? MonitorFromWindow(hwnd, 2) : IntPtr.Zero;
            IntPtr primary = MonitorFromPoint(new WinPoint { X = 0, Y = 0 }, 1);
            WinMonitorInfo mi = new WinMonitorInfo();
            WinMonitorInfo pi = new WinMonitorInfo();
            mi.cbSize = Marshal.SizeOf(typeof(WinMonitorInfo));
            pi.cbSize = mi.cbSize;

            if (monitor == IntPtr.Zero || primary == IntPtr.Zero
                || !GetMonitorInfo(monitor, ref mi) || !GetMonitorInfo(primary, ref pi))
            {
                Logger.WriteThrottled("W_BOUNDS_SCALE",
                    "W bounds SCALE skipped (no monitor info) ratio=" + ratio.ToString("F3"));
                return;
            }

            // Windows 在系统 DPI 感知进程的虚拟桌面里，把每块屏相对主屏的偏移按自身
            // DPI 比例放大到物理像素空间；这里按所在方位选主屏的对应边作为锚点还原。
            int anchorX = mi.rcMonitor.Left >= pi.rcMonitor.Right ? pi.rcMonitor.Right : pi.rcMonitor.Left;
            int anchorY = mi.rcMonitor.Top >= pi.rcMonitor.Bottom ? pi.rcMonitor.Bottom : pi.rcMonitor.Top;
            double originX = anchorX + (mi.rcMonitor.Left - anchorX) * ratio;
            // 纵向不能照搬同一套比例：实测副屏相对主屏下移 181 宿主像素时，GetPoint 的
            // 物理 Y 起点按 1.4 放大到 253，而浮层窗口落点仍以 181 为基准，两者差
            // (ratio-1)×181 ≈ 72 物理像素，正是按钮看起来「偏高」的原因。
            double originY = anchorY + (mi.rcMonitor.Top - anchorY);

            left = (int)Math.Round(mi.rcMonitor.Left + (rawLeft - originX) / ratio);
            top = (int)Math.Round(mi.rcMonitor.Top + (rawTop - originY) / ratio);
            width = (int)Math.Round(rawWidth / ratio);
            height = (int)Math.Round(rawHeight / ratio);

            Logger.WriteThrottled("W_BOUNDS_SCALE",
                "W bounds SCALE ratio=" + ratio.ToString("F3")
                + " monHost=" + mi.rcMonitor.Left + "/" + mi.rcMonitor.Top
                + " monPhysOrigin=" + originX.ToString("F0") + "/" + originY.ToString("F0")
                + " raw=" + rawLeft + "/" + rawTop + "/" + rawWidth + "/" + rawHeight
                + " => " + left + "/" + top + "/" + width + "/" + height);
        }
    }
}
