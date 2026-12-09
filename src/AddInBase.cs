using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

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

        private void OnTimerTick(object sender, EventArgs e)
        {
            if (_disposed || _overlay == null || _timer == null) return;

            if (!_warmedUp)
            {
                _warmedUp = true;
                _timer.Interval = 200;
                Logger.Write(_appName + " timer warmed up");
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
