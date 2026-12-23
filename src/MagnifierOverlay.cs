using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ImageLens
{
    /// <summary>
    /// 贴在选中图片右上角的放大镜按钮。
    ///
    /// 渲染方式：逐像素 alpha 的分层窗口（UpdateLayeredWindow）+ 4 倍超采样绘制后
    /// 双三次缩小。之前用 TransparencyKey + 椭圆 Region，边缘会残留一圈 key 色的绿边，
    /// 这是「造型粗糙」的主因；分层窗口得到的是真正平滑的半透明边缘，还能带柔和投影。
    /// 完全透明的像素会自动穿透鼠标，不会挡住下面的表格。
    /// </summary>
    internal sealed class MagnifierOverlay : Form
    {
        // ——— 几何 ———
        private const int IconSize = 34;           // 画布尺寸（含投影留白）
        private const int LegacyCenter = 15;       // 旧版 30px 画布的圆心，换画布后落点保持一致
        private const int LayoutButtonWidth = 32;  // Excel 布局按钮宽
        private const int LayoutButtonHeight = 30; // Excel 布局按钮高（内嵌图片 Y 基准）
        // 两类图片的间距与高度基准不同，分开调，改一类不影响另一类。
        // 取值由截图像素实测反推（放大镜圆心 vs 布局按钮中心）。
        private const int CellGap = 8;             // 内嵌图片：水平间距
        private const int CellLift = 2;            // 内嵌图片：相对 Top-30 的下移补偿
        private const int FloatingGap = 14;        // 浮动图片：水平间距
        private const int FloatingLift = 3;        // 浮动图片：相对 Top 的上移
        private const int WordGap = 14;            // Word：水平间距（8px 太挤，22px 会压住插入批注按钮）
        private const int WordDrop = 6;            // Word：相对浮动按钮高度再下移，对齐布局按钮中心

        // ——— Win32 ———
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;
        private const int WsExLayered = 0x00080000;
        private const int GwlHwndParent = -8;
        private const int UlwAlpha = 0x00000002;

        [StructLayout(LayoutKind.Sequential)]
        private struct NativePoint { public int X; public int Y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeSize { public int CX; public int CY; }

        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        private struct BlendFunction
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hWnd, IntPtr hdcDst,
            ref NativePoint pptDst, ref NativeSize psize, IntPtr hdcSrc,
            ref NativePoint pptSrc, int crKey, ref BlendFunction pblend, int dwFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hDc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hDc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hDc, IntPtr hObject);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr hObject);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowLong(IntPtr hWnd, int nIndex, IntPtr value);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out NativeRect rect);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int x, int y, int cx, int cy, uint flags);

        private const uint SwpNoSize = 0x0001;
        private const uint SwpNoZOrder = 0x0004;
        private const uint SwpNoActivate = 0x0010;

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect
        {
            public int Left, Top, Right, Bottom;
        }

        private readonly ToolTip _tip;
        private bool _ownerAttached;
        private bool _contentReady;
        private bool _hover;
        private Point _targetLocation;
        private Point _lastPushed = new Point(int.MinValue, int.MinValue);

        public event EventHandler LensClicked;

        public MagnifierOverlay()
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            // 关键：不设 TopMost。TopMost 会进入全局置顶组，压制 Excel 自己的
            // 浮动「布局选项」按钮，导致它一出现就被收起。
            TopMost = false;
            // 不用 TransparencyKey / Region —— 透明完全交给分层窗口的 alpha 通道。
            // 关闭 WinForms 的 DPI 自动缩放：分辨率/缩放切换后，窗体不能被自动放大，
            // 否则 UpdateLayeredWindow 推入的 34x34 位图与窗体实际尺寸会错位。
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = new Size(IconSize, IconSize);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);

            _tip = new ToolTip();
            _tip.SetToolTip(this, "放大查看图片");
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams parameters = base.CreateParams;
                parameters.ExStyle |= WsExNoActivate | WsExToolWindow | WsExLayered;
                return parameters;
            }
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        // 分层窗口的内容由 UpdateLayeredWindow 直接写入，WM_PAINT 无需绘制
        protected override void OnPaint(PaintEventArgs e)
        {
        }

        /// <summary>分辨率/DPI 变化后清空位置缓存，下一次 ShowAt 强制重新推送分层窗口。</summary>
        public void InvalidatePosition()
        {
            _lastPushed = new Point(int.MinValue, int.MinValue);
            _contentReady = false;
        }

        public bool ShowAt(Rectangle imageBounds, bool floatingShape, string host)
        {
            // 两类图片的 Excel「布局选项」按钮垂直位置不同（实测）：
            //   内嵌图片：按钮底边贴近单元格顶边，按钮中心 ≈ Top - 17.5
            //   浮动图片：按钮顶边贴近图片顶边，按钮中心 ≈ Top + 11.5
            // Word 没有「单元格图片」这一类，但旧代码没给 Word 标记 floatingShape，
            // 导致它误用了 Top - 17 的 Excel 内嵌算法，比布局按钮高了约 29px。
            // Word 布局按钮中心实测比 Excel 浮动图片再低约 6px；水平间距取 14px，
            // 既能离开布局按钮，又不会压住右侧的「插入批注」按钮。
            bool isWord = string.Equals(host, "Word", StringComparison.OrdinalIgnoreCase);
            bool alignWithFloatingButton = floatingShape || isWord;
            int gap = isWord ? WordGap : (floatingShape ? FloatingGap : CellGap);
            int centerX = imageBounds.Right + LayoutButtonWidth + gap + LegacyCenter;
            int centerY = alignWithFloatingButton
                ? imageBounds.Top - FloatingLift + (isWord ? WordDrop : 0) + LegacyCenter
                : imageBounds.Top - LayoutButtonHeight - CellLift + LegacyCenter;

            int desiredX = centerX - IconSize / 2;
            int desiredY = centerY - IconSize / 2;
            int x = desiredX;
            int y = desiredY;

            // Word 不能用 WinForms 的 Screen.WorkingArea 做边界：双屏不同缩放比时，
            // GetPoint 给的是物理像素而 Screen.WorkingArea 是系统 DPI 虚拟化的，
            // 两套坐标一混就会把按钮钳到错误的屏幕边缘。改用宿主窗口的 Win32 矩形
            // 做边界（与 GetPoint 同属 Win32 屏幕坐标），留 60px 余量。
            Rectangle bound;
            if (isWord)
            {
                NativeRect hostRect;
                IntPtr owner = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
                if (owner != IntPtr.Zero && GetWindowRect(owner, out hostRect))
                {
                    bound = Rectangle.FromLTRB(
                        hostRect.Left - 60, hostRect.Top - 60,
                        hostRect.Right + 60, hostRect.Bottom + 60);
                }
                else
                {
                    bound = Screen.FromRectangle(imageBounds).WorkingArea;
                }
            }
            else
            {
                bound = Screen.FromRectangle(imageBounds).WorkingArea;
            }

            if (x < bound.Left + 2) x = bound.Left + 2;
            if (y < bound.Top + 2) y = bound.Top + 2;
            if (x > bound.Right - IconSize - 2) x = bound.Right - IconSize - 2;
            if (y > bound.Bottom - IconSize - 2) y = bound.Bottom - IconSize - 2;

            // 最后一道防线：Word 中图片必然完整可见，按钮最多只该被宿主窗口边缘挤回
            // 几十像素。若钳制量远超这个值，说明锚点本身不可信，直接隐藏。
            if (isWord && (Math.Abs(x - desiredX) > 64 || Math.Abs(y - desiredY) > 64))
            {
                Logger.WriteThrottled("OVERLAY_BOGUS",
                    "overlay: REJECT bogus anchor=" + imageBounds
                    + " desired=" + desiredX + "/" + desiredY + " clamped=" + x + "/" + y
                    + " bound=" + bound + " host=" + host);
                Hide();
                return false;
            }

            _targetLocation = new Point(x, y);

            if (!Visible)
            {
                Location = _targetLocation;
                Show();
            }

            // 把浮层挂到 Office 主窗口作为 owner：owned 窗口会跟随宿主的 z-order，
            // 在不进入全局置顶组的前提下仍然浮在工作区之上。
            if (!_ownerAttached && IsHandleCreated)
            {
                try
                {
                    IntPtr owner = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
                    if (owner != IntPtr.Zero && owner != Handle)
                    {
                        SetWindowLong(Handle, GwlHwndParent, owner);
                        _ownerAttached = true;
                    }
                }
                catch { }
            }

            bool needPush = !_contentReady || _lastPushed != _targetLocation;
            if (needPush && IsHandleCreated)
            {
                _lastPushed = _targetLocation;
                Render();
            }

            // 自校准：混合 DPI 下，WinForms/UpdateLayeredWindow 提交的坐标与窗口
            // 实际落点可能存在固定偏移。用 GetWindowRect 读回真实落点并反向补偿，
            // 保证按钮最终真的落在 _targetLocation 上，而不是"以为"落在那里。
            NativeRect actual;
            if (IsHandleCreated && GetWindowRect(Handle, out actual))
            {
                int dx = actual.Left - x;
                int dy = actual.Top - y;
                Logger.WriteThrottled("OVERLAY_RECT",
                    "overlay rect: target=" + _targetLocation
                    + " actual=" + actual.Left + "/" + actual.Top
                    + "/" + (actual.Right - actual.Left) + "/" + (actual.Bottom - actual.Top)
                    + " delta=" + dx + "/" + dy
                    + " bound=" + bound);
                if (dx != 0 || dy != 0)
                {
                    Point corrected = new Point(x - dx, y - dy);
                    SetWindowPos(Handle, IntPtr.Zero, corrected.X, corrected.Y,
                        0, 0, SwpNoSize | SwpNoZOrder | SwpNoActivate);
                    _targetLocation = corrected;
                    _lastPushed = corrected;
                    Render();
                    NativeRect after;
                    if (GetWindowRect(Handle, out after))
                    {
                        Logger.WriteThrottled("OVERLAY_RECT_FIX",
                            "overlay rect fixed: " + after.Left + "/" + after.Top
                            + "/" + (after.Right - after.Left) + "/" + (after.Bottom - after.Top));
                    }
                }
            }

            int btnY = alignWithFloatingButton ? imageBounds.Top : imageBounds.Top - LayoutButtonHeight;
            Rectangle layoutBtn = new Rectangle(
                imageBounds.Right, btnY, LayoutButtonWidth, LayoutButtonHeight);
            Logger.WriteThrottled("OVERLAY_VISIBLE",
                "overlay: visible=" + Visible + " location=" + _targetLocation
                + " anchor=" + imageBounds + " floating=" + floatingShape + " host=" + host
                + " layoutBtn=" + layoutBtn
                + " overlap=" + layoutBtn.IntersectsWith(new Rectangle(_targetLocation, Size))
                + " pushed=" + needPush + " owner=" + _ownerAttached + " handle=" + Handle);
            return true;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            if (!_hover) { _hover = true; Render(); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hover) { _hover = false; Render(); }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);

            if (e.Button != MouseButtons.Left) return;

            // 只有落在方块按钮内才响应；外围透明/投影区不该触发
            const float box = 26f;
            float bx = (IconSize - box) / 2f;
            float by = (IconSize - box) / 2f - 0.5f;
            RectangleF boxRect = new RectangleF(bx, by, box, box);
            if (!boxRect.Contains(e.X, e.Y)) return;

            EventHandler handler = LensClicked;
            if (handler != null) handler(this, EventArgs.Empty);
        }

        // ——————————————————————————————————————————————
        // 渲染
        // ——————————————————————————————————————————————

        /// <summary>按 4 倍尺寸绘制后双三次缩小，得到平滑的圆形边缘与投影。</summary>
        private void Render()
        {
            if (!IsHandleCreated) return;

            const int super = 4;
            int big = IconSize * super;
            Bitmap hi = null;
            Bitmap lo = null;

            try
            {
                hi = new Bitmap(big, big, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(hi))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.Clear(Color.Transparent);
                    g.ScaleTransform(super, super);
                    DrawIcon(g, _hover);
                }

                lo = new Bitmap(IconSize, IconSize, PixelFormat.Format32bppPArgb);
                using (Graphics g = Graphics.FromImage(lo))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.CompositingMode = CompositingMode.SourceCopy;
                    g.DrawImage(hi, new Rectangle(0, 0, IconSize, IconSize),
                        0, 0, big, big, GraphicsUnit.Pixel);
                }

                PushLayered(lo);
                _contentReady = true;
            }
            catch (Exception ex)
            {
                Logger.Write("overlay render failed: " + ex.Message);
            }
            finally
            {
                if (lo != null) lo.Dispose();
                if (hi != null) hi.Dispose();
            }
        }

        /// <summary>
        /// 绘制与 Office「布局选项」按钮同一套视觉语言的图标：白色圆角方块 +
        /// 深灰描边 + 蓝色线性放大镜。颜色/圆角半径均按截图实测。
        /// </summary>
        internal static void DrawIcon(Graphics g, bool hover)
        {
            // 与布局按钮一致的几何：约 26px 方块、4px 圆角、深灰边、Office 蓝图标
            const float box = 26f;
            const float corner = 5.5f;
            float bx = (IconSize - box) / 2f;
            float by = (IconSize - box) / 2f - 0.5f;
            RectangleF boxRect = new RectangleF(bx, by, box, box);

            Color border = Color.FromArgb(64, 64, 62);          // 实测边框色
            Color iconBlue = Color.FromArgb(17, 110, 183);      // 实测图标蓝

            // 1) 极淡的落影，和布局按钮那种轻投影一致
            RectangleF shadowRect = boxRect;
            shadowRect.Offset(0f, 1f);
            shadowRect.Inflate(0.5f, 0.5f);
            using (GraphicsPath shadowPath = RoundedRectangle(shadowRect, corner + 1f))
            using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(38, 0, 0, 0)))
            {
                g.FillPath(shadowBrush, shadowPath);
            }

            // 2) 白色圆角底 + 深灰描边
            using (GraphicsPath boxPath = RoundedRectangle(boxRect, corner))
            {
                Color fill = hover
                    ? Color.FromArgb(255, 246, 249, 252)
                    : Color.FromArgb(255, 255, 255, 255);
                using (SolidBrush fillBrush = new SolidBrush(fill))
                {
                    g.FillPath(fillBrush, boxPath);
                }
                using (Pen borderPen = new Pen(border, 1.2f))
                {
                    g.DrawPath(borderPen, boxPath);
                }
            }

            // 3) 蓝色线性放大镜：圆镜片 + 右下手柄，笔画粗细对齐布局按钮图标
            const float lensCx = 15.0f;
            const float lensCy = 14.6f;
            const float lensR = 5.0f;
            RectangleF ring = new RectangleF(
                lensCx - lensR, lensCy - lensR, lensR * 2f, lensR * 2f);

            PointF handleFrom = new PointF(
                lensCx + lensR * 0.707f, lensCy + lensR * 0.707f);
            PointF handleTo = new PointF(
                handleFrom.X + 3.8f, handleFrom.Y + 3.8f);

            using (Pen iconPen = new Pen(iconBlue, 1.9f))
            {
                iconPen.StartCap = LineCap.Round;
                iconPen.EndCap = LineCap.Round;
                g.DrawEllipse(iconPen, ring);
                g.DrawLine(iconPen, handleFrom, handleTo);
            }

            // 4) 镜片内的 "+" 号：一眼就能看出是「放大」而不是别的图标。
            //    臂长明显小于圆框内半径，四周留出可见间隙，绝不与圆框碰触；
            //    笔画比外圈细一档，圆心相对手柄方向略偏左上稳住视觉重心。
            const float plusArm = 2.0f;
            float plusCx = lensCx - 0.2f;
            float plusCy = lensCy - 0.2f;
            using (Pen plusPen = new Pen(iconBlue, 1.4f))
            {
                plusPen.StartCap = LineCap.Round;
                plusPen.EndCap = LineCap.Round;
                g.DrawLine(plusPen,
                    plusCx - plusArm, plusCy, plusCx + plusArm, plusCy);
                g.DrawLine(plusPen,
                    plusCx, plusCy - plusArm, plusCx, plusCy + plusArm);
            }
        }

        /// <summary>生成圆角矩形路径（GDI+ 没有内置的 AddRoundedRectangle）。</summary>
        private static GraphicsPath RoundedRectangle(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float diameter = radius * 2f;
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180f, 90f);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270f, 90f);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0f, 90f);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        private void PushLayered(Bitmap bitmap)
        {
            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr hBitmap = IntPtr.Zero;
            IntPtr oldBitmap = IntPtr.Zero;

            try
            {
                hBitmap = bitmap.GetHbitmap(Color.FromArgb(0));
                oldBitmap = SelectObject(memDc, hBitmap);

                NativeSize size = new NativeSize();
                size.CX = bitmap.Width;
                size.CY = bitmap.Height;

                NativePoint src = new NativePoint();
                NativePoint dst = new NativePoint();
                dst.X = _targetLocation.X;
                dst.Y = _targetLocation.Y;

                BlendFunction blend = new BlendFunction();
                blend.BlendOp = 0;               // AC_SRC_OVER
                blend.BlendFlags = 0;
                blend.SourceConstantAlpha = 255;
                blend.AlphaFormat = 1;           // AC_SRC_ALPHA

                UpdateLayeredWindow(Handle, screenDc, ref dst, ref size, memDc, ref src, 0, ref blend, UlwAlpha);
            }
            finally
            {
                if (hBitmap != IntPtr.Zero)
                {
                    SelectObject(memDc, oldBitmap);
                    DeleteObject(hBitmap);
                }
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }
    }
}
