using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

namespace ImageLens
{
    /// <summary>
    /// 三个 Office 组件共用的调度逻辑：轮询选中项、维护浮层、打开看板。
    /// UI 和定时器推迟到 OnConnection 才创建，避免 Office 启动阶段重入。
    /// </summary>
    internal abstract class AddInBase
    {
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int GetWindowThreadProcessId(IntPtr hWnd, out int processId);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hDc, int index);

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hWnd, uint dwFlags);

        [DllImport("shcore.dll")]
        private static extern int GetDpiForMonitor(IntPtr hMonitor, int dpiType,
            out uint dpiX, out uint dpiY);

        private const int LogPixelsX = 88;
        private const int LogPixelsY = 90;
        private const int MonitorDefaultToNearest = 2;

        /// <summary>宿主主窗口当前所在的显示器句柄（用于感知跨屏拖动）。</summary>
        internal static IntPtr GetHostMonitor()
        {
            try
            {
                IntPtr hwnd = Process.GetCurrentProcess().MainWindowHandle;
                return hwnd == IntPtr.Zero
                    ? IntPtr.Zero
                    : MonitorFromWindow(hwnd, MonitorDefaultToNearest);
            }
            catch { return IntPtr.Zero; }
        }

        /// <summary>
        /// 宿主进程坐标空间的有效 DPI（即 WinForms Screen / Form.Location / UpdateLayeredWindow
        /// 使用的那一套坐标系的 DPI）。Office 是系统 DPI 感知进程，跨不同缩放的显示器时，
        /// 这套坐标系不会跟着目标显示器变，而 Word 的 GetPoint 却按目标显示器 DPI 返回，
        /// 因此需要用 systemDpi / monitorDpi 做归一化（见 WordAddIn.GetBounds）。
        /// </summary>
        internal static int GetWindowDpi()
        {
            try
            {
                IntPtr monitor = GetHostMonitor();
                if (monitor != IntPtr.Zero)
                {
                    uint dpiX, dpiY;
                    if (GetDpiForMonitor(monitor, 0, out dpiX, out dpiY) >= 0 && dpiX > 0)
                        return (int)dpiX;
                }
            }
            catch { }

            try
            {
                IntPtr hwnd = Process.GetCurrentProcess().MainWindowHandle;
                if (hwnd != IntPtr.Zero)
                {
                    uint dpi = GetDpiForWindow(hwnd);
                    if (dpi > 0) return (int)dpi;
                }
            }
            catch { }

            try
            {
                IntPtr dc = GetDC(IntPtr.Zero);
                if (dc != IntPtr.Zero)
                {
                    int value = GetDeviceCaps(dc, LogPixelsX);
                    ReleaseDC(IntPtr.Zero, dc);
                    if (value > 0) return value;
                }
            }
            catch { }
            return 96;
        }

        private readonly string _appName;

        private Timer _timer;
        private MagnifierOverlay _overlay;
        private dynamic _application;
        private Image _currentImage;
        private string _currentKey;
        private string _viewerKey;
        private ImageViewerForm _viewer;
        private bool _disposed;
        private bool _warmedUp;
        private DateTime _lastErrorLog = DateTime.MinValue;
        private string _displaySignature;
        private DateTime _displayChangedAt = DateTime.MinValue;

        protected AddInBase(string appName)
        {
            _appName = appName;
        }

        public void Connect(object application)
        {
            Logger.Write(_appName + " Connect begin");
            _application = application;

            try
            {
                _overlay = new MagnifierOverlay();
                _overlay.LensClicked += OnLensClicked;
                _displaySignature = DisplaySignature();
                SystemEvents.DisplaySettingsChanged += OnDisplaySettingsChanged;

                _timer = new Timer();
                // 启动后先歇 1.5 秒，避开 Office 自己的初始化风暴
                _timer.Interval = 1500;
                _timer.Tick += OnTimerTick;
                _timer.Start();

                Logger.Write(_appName + " Connect OK");
            }
            catch (Exception ex)
            {
                Logger.Error(_appName + " Connect failed", ex);
            }
        }

        public void Disconnect()
        {
            Logger.Write(_appName + " Disconnect");
            if (_disposed) return;
            _disposed = true;

            SystemEvents.DisplaySettingsChanged -= OnDisplaySettingsChanged;

            if (_timer != null)
            {
                _timer.Stop();
                _timer.Tick -= OnTimerTick;
                _timer.Dispose();
                _timer = null;
            }

            if (_overlay != null)
            {
                _overlay.LensClicked -= OnLensClicked;
                _overlay.Hide();
                _overlay.Dispose();
                _overlay = null;
            }

            if (_viewer != null && !_viewer.IsDisposed)
            {
                _viewer.Close();
            }

            if (_currentImage != null)
            {
                _currentImage.Dispose();
                _currentImage = null;
            }
        }

        /// <summary>由各组件实现：返回当前选中的图片及其屏幕矩形。</summary>
        protected abstract SelectionInfo ProbeSelection(dynamic application);

        private static string DisplaySignature()
        {
            Rectangle v = SystemInformation.VirtualScreen;
            return v.X + "/" + v.Y + "/" + v.Width + "/" + v.Height
                + "/" + GetWindowDpi() + "/" + GetHostMonitor().ToInt64();
        }

        private void OnDisplaySettingsChanged(object sender, EventArgs e)
        {
            HandleDisplayChange("SystemEvents");
        }

        private void HandleDisplayChange(string reason)
        {
            string sig = DisplaySignature();
            if (sig == _displaySignature) return;
            _displaySignature = sig;
            _displayChangedAt = DateTime.Now;

            if (_overlay != null)
            {
                _overlay.Hide();
                _overlay.InvalidatePosition();
            }

            Logger.Write(_appName + " display changed (" + reason + "): " + sig
                + " virtual=" + SystemInformation.VirtualScreen
                + " primary=" + Screen.PrimaryScreen.Bounds
                + " work=" + Screen.PrimaryScreen.WorkingArea
                + " dpi=" + GetWindowDpi());
        }

        private void OnTimerTick(object sender, EventArgs e)
        {
            if (_disposed || _overlay == null || _timer == null) return;

            if (!_warmedUp)
            {
                _warmedUp = true;
                _timer.Interval = 200;
                Logger.Write(_appName + " timer warmed up");
            }

            // 远程桌面/虚拟显示器切分辨率时，SystemEvents 不一定报得上来，
            // 每次 tick 顺手比对虚拟桌面尺寸与 DPI，确保能立刻发现切换。
            if (DisplaySignature() != _displaySignature)
            {
                HandleDisplayChange("poll");
            }

            // 分辨率刚变的瞬间，Office 的屏幕坐标会短暂沿用旧 DPI 缓存
            // （Word 实测可出现 1.75 倍的坐标，持续约 1~3 秒）。
            // 先让浮层收起，等宿主校准完再重新定位，避免它一瞬间飞到屏幕边缘。
            if (DateTime.Now - _displayChangedAt < TimeSpan.FromMilliseconds(600))
            {
                _overlay.Hide();
                return;
            }

            // Office 最小化、或者用户切到别的程序时，浮层必须收起来，
            // 否则一个 TopMost 小圆钮会一直飘在别人的窗口上
            bool hostActive = HostIsActive();
            bool viewerFocused = _viewer != null && !_viewer.IsDisposed && _viewer.ContainsFocus;
            if (!hostActive || viewerFocused)
            {
                Logger.WriteThrottled(_appName + "_INACTIVE",
                    _appName + " tick: hostActive=" + hostActive + " viewerFocused=" + viewerFocused);
                _overlay.Hide();
                return;
            }

            SelectionInfo info = null;
            try
            {
                info = ProbeSelection(_application);
            }
            catch (Exception ex)
            {
                LogThrottled(_appName + " ProbeSelection", ex);
            }

            if (info == null || string.IsNullOrEmpty(info.Key))
            {
                // ProbeSelection 内部已记录具体原因，这里不再刷日志
                _overlay.Hide();
                return;
            }

            Image image = EnsureImage(info);
            if (image == null || info.ScreenBounds.Width < 8 || info.ScreenBounds.Height < 8)
            {
                Logger.WriteThrottled(_appName + "_NOIMG",
                    _appName + " tick: image=" + (image == null ? "null" : image.Width + "x" + image.Height)
                    + " bounds=" + info.ScreenBounds);
                _overlay.Hide();
                return;
            }

            // 布局按钮的锚点是选中对象本身的矩形：
            //   - 浮动图片 -> 图片矩形
            //   - 单元格图片 -> 整个单元格矩形（不是图片在单元格里居中后的显示区）
            // 之前按图片宽高比收缩会算错锚点，导致放大镜压到布局按钮上。
            Logger.WriteThrottled(_appName + "_SHOW",
                _appName + " tick: SHOW overlay at " + info.ScreenBounds + " floating=" + info.FloatingShape);
            _overlay.ShowAt(info.ScreenBounds, info.FloatingShape, _appName);
        }

        private void LogThrottled(string context, Exception ex)
        {
            if (DateTime.Now - _lastErrorLog < TimeSpan.FromSeconds(10)) return;
            _lastErrorLog = DateTime.Now;
            Logger.Error(context, ex);
        }

        private Image EnsureImage(SelectionInfo info)
        {
            if (_currentKey == info.Key && _currentImage != null)
            {
                return _currentImage;
            }

            Image image = null;
            try
            {
                if (info.Capture != null) image = info.Capture();
            }
            catch (Exception ex)
            {
                LogThrottled(_appName + " Capture", ex);
                image = null;
            }

            if (_currentImage != null)
            {
                _currentImage.Dispose();
                _currentImage = null;
            }

            _currentKey = null;
            if (image != null)
            {
                _currentImage = image;
                _currentKey = info.Key;
            }

            return image;
        }

        private void OnLensClicked(object sender, EventArgs e)
        {
            if (_disposed || _currentImage == null || string.IsNullOrEmpty(_currentKey)) return;

            try
            {
                if (_viewer == null || _viewer.IsDisposed)
                {
                    _viewer = new ImageViewerForm(_currentImage, Title);
                    _viewerKey = _currentKey;
                    _viewer.Show();
                }
                else
                {
                    if (_viewerKey != _currentKey)
                    {
                        _viewer.UpdateImage(_currentImage, Title);
                        _viewerKey = _currentKey;
                    }

                    if (_viewer.WindowState == FormWindowState.Minimized)
                    {
                        _viewer.WindowState = FormWindowState.Normal;
                    }
                    _viewer.BringToFront();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(_appName + " Viewer", ex);
            }
        }

        private static bool HostIsActive()
        {
            try
            {
                // 只要宿主窗口没最小化就算"在场"。
                // 不再要求宿主是前台窗口——否则用户一切去截图工具，浮层立刻隐藏，
                // 看起来就像放大镜根本没出现（实测踩过这个坑）。
                IntPtr mainWindow = Process.GetCurrentProcess().MainWindowHandle;
                if (mainWindow == IntPtr.Zero) return true;
                return !IsIconic(mainWindow);
            }
            catch
            {
                return true;
            }
        }

        private string Title
        {
            get { return "图片放大镜 - " + _appName; }
        }
    }
}
