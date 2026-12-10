using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using Extensibility;

namespace ImageLens
{
    [ComVisible(true)]
    [Guid("D7A9C3E1-4F62-4B1A-9E88-2C6F1A3B7D11")]
    [ProgId("ImageLens.ExcelAddin")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class ExcelAddin : IDTExtensibility2
    {
        private ExcelHost _host;

        public ExcelAddin()
        {
            _host = new ExcelHost();
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                if (_host != null) _host.Connect(application);
            }
            catch (Exception ex)
            {
                Logger.Error("Excel OnConnection", ex);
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

    internal sealed class ExcelHost : AddInBase
    {
        public ExcelHost() : base("Excel") { }

        // Excel 的 Range/Shape.Left/Top 是「文档 point」，ActiveWindow.Zoom 是百分比。
        // 屏幕像素偏移必须同时乘 DPI 和 Zoom；旧代码只按 100% 的 4/3 算，
        // 用户一缩放页面，锚点就会按 Zoom 比例整体偏移（200% 时差一倍）。
        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hDc, int index);

        private const int LogPixelsX = 88;
        private const int LogPixelsY = 90;

        private static double GetZoomPercent(dynamic application)
        {
            try
            {
                double zoom = (double)application.ActiveWindow.Zoom;
                return zoom > 0 ? zoom : 100.0;
            }
            catch
            {
                return 100.0;
            }
        }

        private static double GetPixelsPerPoint(double zoomPercent, bool vertical)
        {
            int dpi = 96;
            try
            {
                IntPtr dc = GetDC(IntPtr.Zero);
                if (dc != IntPtr.Zero)
                {
                    int value = GetDeviceCaps(dc, vertical ? LogPixelsY : LogPixelsX);
                    ReleaseDC(IntPtr.Zero, dc);
                    if (value > 0) dpi = value;
                }
            }
            catch { }
            return dpi / 72.0 * zoomPercent / 100.0;
        }

        protected override SelectionInfo ProbeSelection(dynamic application)
        {
            if (application == null)
            {
                Logger.WriteThrottled("E_NULLAPP", "E probe: application null");
                return null;
            }

            dynamic selection = null;
            try { selection = application.Selection; }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_SELERR", "E probe: get Selection failed: " + ex.Message);
                return null;
            }
            if (selection == null)
            {
                Logger.WriteThrottled("E_SELNULL", "E probe: Selection null");
                return null;
            }

            // 诊断：认清 Selection 的真实身份，避免再靠猜。
            // 用 GetType().FullName + 尝试读几个特征属性，拼出身份描述。
            string identity = DescribeSelection(selection);
            Logger.WriteThrottled("E_IDENT", "E probe: selection identity: " + identity);

            dynamic shape = null;
            string typeDesc = "?";

            // 路线一：ShapeRange 场景，有 Name，从 Shapes 集合解析真 Shape
            string selName = null;
            try { selName = (string)selection.Name; }
            catch { }
            if (!string.IsNullOrEmpty(selName))
            {
                try { shape = application.ActiveSheet.Shapes.Item(selName); }
                catch { }
            }

            // 路线二：Selection 本身就是 Picture/Shape（少数 Excel 版本直接返回 Shape）
            if (shape == null)
            {
                try
                {
                    int maybeType = (int)selection.Type;
                    if (maybeType == OfficeShapeType.MsoPicture || maybeType == OfficeShapeType.MsoLinkedPicture)
                    {
                        shape = selection;
                    }
                }
                catch { }
            }

            // 路线三：Selection 是 Range（Excel 常把选中的图片上报为单元格），
            // 扫描 Shapes，找出与选中区域重叠面积最大的图片。
            if (shape == null)
            {
                shape = FindPictureAtRange(application, selection);
            }

            if (shape != null)
            {
                try
                {
                    int type = (int)shape.Type;
                    typeDesc = type.ToString();
                    if (type != OfficeShapeType.MsoPicture && type != OfficeShapeType.MsoLinkedPicture)
                    {
                        shape = null;
                    }
                }
                catch (Exception ex)
                {
                    Logger.WriteThrottled("E_SHAPETYPE", "E probe: shape.Type failed: " + ex.Message);
                    shape = null;
                }
            }

            if (shape == null)
            {
                // 路线四：Excel 365「图片置于单元格中」(Picture in Cell)。
                // 这类图片不存在 Shapes 集合里，Selection 是 Range，
                // 单元格 Formula 通常返回 "图片"（中文版）/"Picture"，Value2 是错误值。
                SelectionInfo cellPicture = ProbeCellPicture(application, selection);
                if (cellPicture != null) return cellPicture;

                Logger.WriteThrottled("E_NOPIC", "E probe: not a picture, Shape.Type=" + typeDesc);
                return null;
            }

            string key;
            Rectangle bounds;
            string sheetName;
            string shapeName;
            try
            {
                sheetName = (string)application.ActiveSheet.Name;
                shapeName = (string)shape.Name;
                key = "E:" + sheetName + ":" + shapeName;
                bounds = GetBounds(application, shape);
                Logger.WriteThrottled("E_HIT", "E probe: picture hit key=" + key + " bounds=" + bounds);
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_BOUNDS", "E probe: key/bounds failed: " + ex.GetType().Name + " " + ex.Message);
                return null;
            }

            string captureSheet = sheetName;
            string captureShape = shapeName;
            string capturePath = ResolveLocalWorkbookPath(application, sheetName);
            Logger.WriteThrottled("E_SHAPEPATH", "E shape capture path: " + (capturePath ?? "NULL"));
            return new SelectionInfo(
                key,
                bounds,
                delegate
                {
                    // 先走 OpenXML 抠原图，完全不碰剪贴板——Copy() 会让 Excel 进入
                    // 复制模式，从而隐藏它自己的「布局选项」浮动按钮。
                    Image img = LoadShapeOriginal(application, capturePath, captureSheet, captureShape);
                    if (img != null)
                    {
                        Logger.WriteThrottled("E_CAPTURE",
                            "E capture: ORIGINAL " + img.Width + "x" + img.Height);
                        return img;
                    }

                    // 兜底：原图提取失败才走剪贴板
                    img = ClipboardImage.Capture(delegate { shape.Copy(); });
                    // Copy() 会让 Excel 进入复制模式，布局选项按钮会一直收起；
                    // 图已经读出来了，立刻清掉复制模式恢复按钮。
                    ClearCopyMode(application);
                    Logger.WriteThrottled("E_CAPTURE",
                        "E capture: THUMB " + (img == null ? "NULL" : img.Width + "x" + img.Height));
                    return img;
                },
                true); // 浮动图片：布局按钮顶部与图片顶部齐平
        }

        /// <summary>
        /// Excel 365「图片置于单元格中」：图片存在单元格值里，不在 Shapes 集合。
        /// 判据：Formula 是 "图片"/"Picture" 之类的占位文本，且 Text 为空。
        /// 取图只能用 Range.CopyPicture（渲染位图，受单元格显示尺寸限制）。
        /// 注意：切 Sheet 后 Excel 常把 Selection 报成多格区域（如 I7:I8），
        /// 此时 Formula 返回 object[,] 二维数组、Text 也可能带值，单格判据会落空；
        /// 因此先按整块判，再逐格兜底，避免"图片就在选中区域里却看不见"。
        /// </summary>
        private static SelectionInfo ProbeCellPicture(dynamic application, dynamic selection)
        {
            try
            {
                // 路线一：整块 Selection 本身就是图片格（常见单格点击）
                SelectionInfo hit = ProbeSingleCellPicture(application, selection);
                if (hit != null) return hit;

                // 路线二：多格区域逐格找图片格。
                // 上限 256 格，避免用户全选整列时每 200ms 扫上百万格把 Office 拖死。
                dynamic cells = null;
                int count = 0;
                try { cells = selection.Cells; count = (int)cells.Count; }
                catch { return null; }
                if (cells == null || count < 2 || count > 256) return null;

                for (int i = 1; i <= count; i++)
                {
                    dynamic cell = null;
                    try { cell = cells.Item(i); } catch { continue; }
                    hit = ProbeSingleCellPicture(application, cell);
                    if (hit != null)
                    {
                        Logger.WriteThrottled("E_CELLMULTI",
                            "E cell picture found in multi-cell selection: cell=" + i + "/" + count);
                        return hit;
                    }
                }
                return null;
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_CELLPICERR", "E cell picture probe failed: " + ex.Message);
                return null;
            }
        }

        /// <summary>判断单个单元格是否为「图片置于单元格中」，命中则构造 SelectionInfo。</summary>
        private static SelectionInfo ProbeSingleCellPicture(dynamic application, dynamic cell)
        {
            object formulaObj = null;
            try { formulaObj = cell.Formula; }
            catch { return null; }

            string formula = formulaObj as string;
            if (string.IsNullOrEmpty(formula)) return null;

            // 中文版 Excel 显示 "图片"，英文版可能是 "Picture"；
            // 单元格图片在 OpenXML 里是 t="e" + v="#VALUE!"，COM 侧也可能直接暴露这个错误值。
            bool isPictureCell =
                formula == "图片" ||
                formula == "Picture" ||
                formula == "#VALUE!" ||
                (formula.StartsWith("=") && formula.IndexOf("IMAGE", StringComparison.OrdinalIgnoreCase) >= 0);
            if (!isPictureCell) return null;

            string text = "";
            try { text = (string)cell.Text; }
            catch { }
            if (!string.IsNullOrEmpty(text)) return null;

            string sheetName = (string)application.ActiveSheet.Name;
            string addr = (string)cell.Address();
            string key = "E:C:" + sheetName + ":" + addr;

            Rectangle bounds = GetRangeBounds(application, cell);
            if (bounds.Width < 8 || bounds.Height < 8) return null;

            // 提前拿到工作簿路径，供原图提取器使用（保留在闭包里）。
            // OneDrive 文件的 FullName 是 https://d.docs.live.net/... 网页 URL，
            // 不是本地文件路径，必须换成 OneDrive 本地同步副本。
            string workbookPath = ResolveLocalWorkbookPath(application, sheetName);

            Logger.WriteThrottled("E_CELLPIC",
                "E cell picture: formula=" + formula + " addr=" + addr + " bounds=" + bounds
                + " wb=" + workbookPath);

            dynamic capturedRange = cell;
            return new SelectionInfo(
                key,
                bounds,
                delegate
                {
                    // 路线一：从 xlsx 里抠原图（真正的原始分辨率）。
                    // Excel 打开 OneDrive 文件时对本地副本是独占锁，外部 FileStream 读不了，
                    // 所以先让 Excel 自己 SaveCopyAs 一份临时副本，再从副本解析，用完删除。
                    Image img = LoadOriginalImageViaCopy(application, workbookPath, sheetName, addr);
                    if (img != null)
                    {
                        Logger.WriteThrottled("E_CELLCAP",
                            "E cell capture: ORIGINAL " + img.Width + "x" + img.Height);
                        return img;
                    }

                    // 路线二：回退到 CopyPicture 缩略图
                    img = ClipboardImage.Capture(delegate
                    {
                        // xlScreen=1, xlBitmap=2
                        capturedRange.CopyPicture(1, 2);
                    });
                    // 同上：CopyPicture 也会让 Excel 进入复制模式，读完图就清掉。
                    ClearCopyMode(application);
                    Logger.WriteThrottled("E_CELLCAP",
                        "E cell capture: THUMB " + (img == null ? "NULL" : img.Width + "x" + img.Height));
                    return img;
                });
        }

        /// <summary>
        /// 清掉 Excel 的复制/剪切模式（CutCopyMode=0）。
        /// Copy()/CopyPicture() 之后 Excel 会进入复制模式，浮动「布局选项」按钮会收起，
        /// 必须显式清除才恢复。读剪贴板已经完成，清除不会影响取到的图。
        /// </summary>
        private static void ClearCopyMode(dynamic application)
        {
            try { application.CutCopyMode = 0; }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_CUTCOPY", "E clear CutCopyMode failed: " + ex.Message);
            }
        }

        /// <summary>
        /// 拿到工作簿的本地文件路径。OneDrive 同步文件的 FullName 是网页 URL，
        /// 需要换成 %USERPROFILE%\OneDrive 下的本地同步副本。
        /// </summary>
        private static string ResolveLocalWorkbookPath(dynamic application, string sheetName)
        {
            string fullName = null;
            string name = null;
            try
            {
                dynamic wb = application.ActiveWorkbook;
                fullName = (string)wb.FullName;
                name = (string)wb.Name;
            }
            catch { }

            if (!string.IsNullOrEmpty(fullName)
                && !fullName.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                && !fullName.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                && File.Exists(fullName))
            {
                return fullName;
            }

            if (string.IsNullOrEmpty(name)) return null;

            // 常见 OneDrive 本地目录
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
                    string direct = Path.Combine(root, "桌面", name);
                    if (File.Exists(direct)) return direct;
                    direct = Path.Combine(root, "Desktop", name);
                    if (File.Exists(direct)) return direct;

                    string[] found = Directory.GetFiles(root, name, SearchOption.AllDirectories);
                    if (found.Length > 0)
                    {
                        Logger.WriteThrottled("E_WBFOUND", "E workbook local: " + found[0]);
                        return found[0];
                    }
                }
                catch { }
            }
            return null;
        }

        /// <summary>
        /// 先让 Excel 把当前工作簿另存一份临时副本（绕开它对源文件的独占锁），
        /// 再从副本里抠原图。用完删除临时文件。
        /// </summary>
        private static Image LoadOriginalImageViaCopy(dynamic application, string workbookPath,
            string sheetName, string addr)
        {
            if (workbookPath == null && application == null) return null;

            // 先试直接读（本地非独占文件能走通，省一次另存）
            Image img = LoadOriginalImage(workbookPath, sheetName, addr);
            if (img != null) return img;

            string tempPath = null;
            try
            {
                dynamic wb = application.ActiveWorkbook;
                if (wb == null) return null;

                tempPath = Path.Combine(Path.GetTempPath(),
                    "imagelens_" + Guid.NewGuid().ToString("N") + ".xlsx");
                // xlOpenXMLWorkbook = 51
                wb.SaveCopyAs(tempPath);
                Logger.WriteThrottled("E_SAVECOPY", "E saved workbook copy: " + tempPath);

                return LoadOriginalImage(tempPath, sheetName, addr);
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_SAVECOPY_ERR", "E SaveCopyAs failed: " + ex.Message);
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

        /// <summary>
        /// 提取浮动图片原图。先直读本地文件；被 Excel 独占时 SaveCopyAs 临时副本再读。
        /// </summary>
        private static Image LoadShapeOriginal(dynamic application, string workbookPath,
            string sheetName, string shapeName)
        {
            Image img = LoadShapeOriginalFromFile(workbookPath, sheetName, shapeName);
            if (img != null) return img;
            if (application == null) return null;

            string tempPath = null;
            try
            {
                dynamic wb = application.ActiveWorkbook;
                if (wb == null) return null;
                tempPath = Path.Combine(Path.GetTempPath(),
                    "imagelens_shape_" + Guid.NewGuid().ToString("N") + ".xlsx");
                wb.SaveCopyAs(tempPath);
                return LoadShapeOriginalFromFile(tempPath, sheetName, shapeName);
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_SHAPECOPY",
                    "E shape SaveCopyAs failed: " + ex.Message);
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

        private static Image LoadShapeOriginalFromFile(string workbookPath, string sheetName, string shapeName)
        {
            if (string.IsNullOrEmpty(workbookPath)) return null;
            try
            {
                byte[] bytes = CellImageExtractor.TryExtractShape(workbookPath, sheetName, shapeName);
                if (bytes == null || bytes.Length == 0) return null;
                using (MemoryStream stream = new MemoryStream(bytes))
                {
                    return new Bitmap(stream);
                }
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_SHAPEIMG", "E shape original load failed: " + ex.Message);
                return null;
            }
        }

        /// <summary>从工作簿里提取单元格原图，转成 Image。失败返回 null。</summary>
        private static Image LoadOriginalImage(string workbookPath, string sheetName, string addr)
        {
            if (string.IsNullOrEmpty(workbookPath)) return null;
            try
            {
                byte[] bytes = CellImageExtractor.TryExtract(workbookPath, sheetName, addr);
                if (bytes == null || bytes.Length == 0) return null;
                using (MemoryStream stream = new MemoryStream(bytes))
                {
                    return new Bitmap(stream);
                }
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_ORIGIMG", "E original image load failed: " + ex.Message);
                return null;
            }
        }

        private static Rectangle GetRangeBounds(dynamic application, dynamic selection)
        {
            dynamic window = application.ActiveWindow;
            double left = (double)selection.Left;
            double top = (double)selection.Top;
            double width = (double)selection.Width;
            double height = (double)selection.Height;

            // PointsToScreenPixelsX/Y(0) 是工作表原点(A1左上角)的屏幕坐标，滚动后可为负。
            // 关键坑：P2S 的参数 m 是「像素」，而 Range.Left/Top 是「文档 point」。
            // 实测 P2S(m) = P2S(0) + m，所以必须先把 point 按 DPI × Zoom 换算成像素。
            // 旧代码漏掉 Zoom，200% 缩放时锚点会偏出一倍距离。
            double zoom = GetZoomPercent(application);
            double scaleX = GetPixelsPerPoint(zoom, false);
            double scaleY = GetPixelsPerPoint(zoom, true);
            int originX = window.PointsToScreenPixelsX(0);
            int originY = window.PointsToScreenPixelsY(0);

            int pxLeft = (int)Math.Round(left * scaleX);
            int pxTop = (int)Math.Round(top * scaleY);
            int pxWidth = (int)Math.Round(width * scaleX);
            int pxHeight = (int)Math.Round(height * scaleY);

            int x = originX + pxLeft;
            int y = originY + pxTop;
            int right = x + pxWidth;
            int bottom = y + pxHeight;

            Rectangle bounds = new Rectangle(x, y, right - x, bottom - y);
            Logger.WriteThrottled("E_BOUNDS", "E bounds: sel L/T=" + left + "/" + top
                + " px=" + pxLeft + "/" + pxTop + " origin=" + originX + "/" + originY
                + " zoom=" + zoom.ToString("F0") + "% scale=" + scaleX.ToString("F3") + "/" + scaleY.ToString("F3")
                + " => " + bounds);
            return bounds;
        }

        /// <summary>
        /// 当 Selection 是单元格 Range 时，扫描工作表上的图片，
        /// 找出与选中区域重叠面积最大的那张（Excel 常把选中的图片上报成单元格）。
        /// </summary>
        private static dynamic FindPictureAtRange(dynamic application, dynamic selection)
        {
            try
            {
                double selLeft = (double)selection.Left;
                double selTop = (double)selection.Top;
                double selRight = selLeft + (double)selection.Width;
                double selBottom = selTop + (double)selection.Height;
                double selArea = (selRight - selLeft) * (selBottom - selTop);
                if (selArea <= 0) return null;

                dynamic shapes = application.ActiveSheet.Shapes;
                int count = (int)shapes.Count;
                dynamic best = null;
                double bestRatio = 0;

                for (int i = 1; i <= count; i++)
                {
                    dynamic shp = shapes.Item(i);
                    int type;
                    try { type = (int)shp.Type; }
                    catch { continue; }
                    if (type != OfficeShapeType.MsoPicture && type != OfficeShapeType.MsoLinkedPicture) continue;

                    double l = (double)shp.Left;
                    double t = (double)shp.Top;
                    double r = l + (double)shp.Width;
                    double b = t + (double)shp.Height;

                    double ix = Math.Max(l, selLeft);
                    double iy = Math.Max(t, selTop);
                    double ir = Math.Min(r, selRight);
                    double ib = Math.Min(b, selBottom);
                    if (ir <= ix || ib <= iy) continue;

                    double overlap = (ir - ix) * (ib - iy);
                    double ratio = overlap / selArea;
                    if (ratio > bestRatio)
                    {
                        bestRatio = ratio;
                        best = shp;
                    }
                }

                if (bestRatio >= 0.3)
                {
                    Logger.WriteThrottled("E_RANGEHIT",
                        "E scan: found picture by range overlap ratio=" + bestRatio.ToString("F2")
                        + " shape=" + (string)best.Name);
                    return best;
                }

                Logger.WriteThrottled("E_RANGEMISS",
                    "E scan: no overlapping picture, shapes=" + count + " bestRatio=" + bestRatio.ToString("F2"));
                return null;
            }
            catch (Exception ex)
            {
                Logger.WriteThrottled("E_SCAN", "E scan failed: " + ex.Message);
                return null;
            }
        }

        /// <summary>拼出 Selection 的身份描述，仅用于诊断日志。</summary>
        private static string DescribeSelection(dynamic selection)
        {
            if (selection == null) return "null";
            string desc = "comType=" + selection.GetType().FullName;

            try
            {
                object typeName = Microsoft.VisualBasic.Information.TypeName(selection);
                desc += " vbType=" + typeName;
            }
            catch { }

            try { desc += " name=" + (string)selection.Name; }
            catch { desc += " name=<err>"; }

            try { desc += " count=" + selection.Count; }
            catch { }

            try { desc += " address=" + (string)selection.Address; }
            catch { }

            try { desc += " L/T/W/H=" + selection.Left + "/" + selection.Top + "/" + selection.Width + "/" + selection.Height; }
            catch { }

            return desc;
        }

        private static Rectangle GetBounds(dynamic application, dynamic shape)
        {
            dynamic window = application.ActiveWindow;

            double left = (double)shape.Left;
            double top = (double)shape.Top;
            double width = (double)shape.Width;
            double height = (double)shape.Height;

            // 与 GetRangeBounds 保持同一套算法：Range/Shape 的 Left/Top 是文档 point，
            // P2S 的参数要的是像素，必须先按 DPI × Zoom 换算。已用 RangeFromPoint 互逆实测确认。
            double zoom = GetZoomPercent(application);
            double scaleX = GetPixelsPerPoint(zoom, false);
            double scaleY = GetPixelsPerPoint(zoom, true);
            int originX = window.PointsToScreenPixelsX(0);
            int originY = window.PointsToScreenPixelsY(0);
            int pxLeft = (int)Math.Round(left * scaleX);
            int pxTop = (int)Math.Round(top * scaleY);
            int pxWidth = (int)Math.Round(width * scaleX);
            int pxHeight = (int)Math.Round(height * scaleY);

            int x = originX + pxLeft;
            int y = originY + pxTop;
            int right = x + pxWidth;
            int bottom = y + pxHeight;

            Rectangle bounds = new Rectangle(x, y, right - x, bottom - y);
            Logger.WriteThrottled("E_BOUNDS_SHAPE",
                "E shape bounds: L/T=" + left + "/" + top + " px=" + pxLeft + "/" + pxTop
                + " origin=" + originX + "/" + originY
                + " zoom=" + zoom.ToString("F0") + "% scale=" + scaleX.ToString("F3") + "/" + scaleY.ToString("F3")
                + " => " + bounds);
            return bounds;
        }
    }
}
