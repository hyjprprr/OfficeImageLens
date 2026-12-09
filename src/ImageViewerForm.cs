using System;
using System.Drawing;
using System.Windows.Forms;

namespace ImageLens
{
    /// <summary>
    /// 图片看板。初始尺寸取图片实际像素，超过屏幕时收敛到可用工作区；
    /// 支持旋转、缩放、拖拽平移、滚轮缩放和 Esc 关闭。
    /// </summary>
    internal sealed class ImageViewerForm : Form
    {
        private const float MinZoom = 0.1f;
        private const float MaxZoom = 8f;
        private const float ZoomStep = 1.2f;

        private Image _source;
        private Image _rotated;
        private int _quarterTurns;
        private float _zoom = 1f;
        private bool _dragging;
        private Point _dragStart;
        private Point _scrollStart;

        private readonly Panel _canvas;
        private readonly PictureBox _picture;
        private readonly ToolStrip _toolbar;
        private readonly StatusStrip _statusBar;
        private readonly ToolStripStatusLabel _statusLabel;

        public ImageViewerForm(Image image, string title)
        {
            _source = new Bitmap(image);
            _rotated = new Bitmap(_source);

            Text = string.IsNullOrEmpty(title) ? "图片放大镜" : title;
            StartPosition = FormStartPosition.Manual;
            MinimumSize = new Size(320, 240);
            KeyPreview = true;
            ShowInTaskbar = true;
            BackColor = Color.FromArgb(245, 245, 245);

            _toolbar = new ToolStrip();
            _toolbar.GripStyle = ToolStripGripStyle.Hidden;
            _toolbar.RenderMode = ToolStripRenderMode.System;
            _toolbar.Items.Add(new ToolStripButton("缩小", null, OnZoomOutClick));
            _toolbar.Items.Add(new ToolStripButton("放大", null, OnZoomInClick));
            _toolbar.Items.Add(new ToolStripSeparator());
            _toolbar.Items.Add(new ToolStripButton("实际大小", null, OnActualSizeClick));
            _toolbar.Items.Add(new ToolStripButton("适应窗口", null, OnFitClick));
            _toolbar.Items.Add(new ToolStripSeparator());
            _toolbar.Items.Add(new ToolStripButton("左转 90°", null, OnRotateLeftClick));
            _toolbar.Items.Add(new ToolStripButton("右转 90°", null, OnRotateRightClick));
            _toolbar.Items.Add(new ToolStripSeparator());
            _toolbar.Items.Add(new ToolStripButton("关闭", null, OnCloseClick));

            _statusBar = new StatusStrip();
            _statusLabel = new ToolStripStatusLabel();
            _statusLabel.Spring = true;
            _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            _statusBar.Items.Add(_statusLabel);

            _canvas = new Panel();
            _canvas.Dock = DockStyle.Fill;
            _canvas.AutoScroll = true;
            _canvas.BackColor = Color.FromArgb(38, 38, 42);
            _canvas.MouseWheel += CanvasMouseWheel;
            _canvas.MouseDown += CanvasMouseDown;
            _canvas.MouseMove += CanvasMouseMove;
            _canvas.MouseUp += CanvasMouseUp;
            _canvas.Resize += CanvasResize;

            _picture = new PictureBox();
            _picture.SizeMode = PictureBoxSizeMode.Normal;
            _picture.BackColor = _canvas.BackColor;
            _picture.MouseWheel += CanvasMouseWheel;
            _picture.MouseDown += CanvasMouseDown;
            _picture.MouseMove += CanvasMouseMove;
            _picture.MouseUp += CanvasMouseUp;
            _picture.DoubleClick += PictureDoubleClick;
            _canvas.Controls.Add(_picture);

            Controls.Add(_canvas);
            Controls.Add(_toolbar);
            Controls.Add(_statusBar);

            ApplyImage();
            SizeWindowToImage();
        }

        /// <summary>选中另一张图片时复用同一个看板，避免窗口满屏乱飞。</summary>
        public void UpdateImage(Image image, string title)
        {
            Image fresh = new Bitmap(image);
            _source.Dispose();
            _source = fresh;
            _quarterTurns = 0;
            _zoom = 1f;
            Text = string.IsNullOrEmpty(title) ? "图片放大镜" : title;
            ApplyImage();
            SizeWindowToImage();
        }

        private void ApplyImage()
        {
            if (_rotated != null && !ReferenceEquals(_rotated, _source))
            {
                _rotated.Dispose();
            }

            _rotated = new Bitmap(_source);
            for (int i = 0; i < _quarterTurns; i++)
            {
                _rotated.RotateFlip(RotateFlipType.Rotate90FlipNone);
            }

            UpdatePictureSize();
        }

        private void UpdatePictureSize()
        {
            // 关键：PictureBox 必须真正绑定图像，否则只剩画布底色（看起来像黑屏）。
            if (!ReferenceEquals(_picture.Image, _rotated))
            {
                _picture.Image = _rotated;
            }

            int width = Math.Max(1, (int)Math.Round(_rotated.Width * _zoom));
            int height = Math.Max(1, (int)Math.Round(_rotated.Height * _zoom));
            _picture.SizeMode = PictureBoxSizeMode.StretchImage;
            _picture.Size = new Size(width, height);
            CenterPicture();
            UpdateStatus();
        }

        private void CenterPicture()
        {
            int x = _canvas.ClientSize.Width >= _picture.Width
                ? (_canvas.ClientSize.Width - _picture.Width) / 2
                : 0;
            int y = _canvas.ClientSize.Height >= _picture.Height
                ? (_canvas.ClientSize.Height - _picture.Height) / 2
                : 0;
            _picture.Location = new Point(x, y);
        }

        private void SizeWindowToImage()
        {
            Rectangle work = Screen.FromPoint(Cursor.Position).WorkingArea;
            int chromeHeight = _toolbar.Height + _statusBar.Height + 10;

            int clientWidth = Math.Min(
                Math.Max(_rotated.Width, MinimumSize.Width),
                Math.Max(MinimumSize.Width, work.Width - 40));

            int clientHeight = Math.Min(
                Math.Max(_rotated.Height + chromeHeight, MinimumSize.Height),
                Math.Max(MinimumSize.Height, work.Height - 40));

            ClientSize = new Size(clientWidth, clientHeight);
            Location = new Point(
                work.Left + (work.Width - clientWidth) / 2,
                work.Top + (work.Height - clientHeight) / 2);
        }

        private void UpdateStatus()
        {
            _statusLabel.Text = string.Format(
                "原始 {0}×{1}   缩放 {2}%   旋转 {3}°   滚轮缩放 · 拖动平移 · Esc 关闭",
                _source.Width,
                _source.Height,
                Math.Round(_zoom * 100),
                _quarterTurns * 90);
        }

        private void SetZoom(float value)
        {
            float next = value;
            if (next < MinZoom) next = MinZoom;
            if (next > MaxZoom) next = MaxZoom;
            if (Math.Abs(next - _zoom) < 0.0001f) return;

            _zoom = next;
            UpdatePictureSize();
        }

        private void ZoomFit()
        {
            float scaleX = (float)_canvas.ClientSize.Width / _rotated.Width;
            float scaleY = (float)_canvas.ClientSize.Height / _rotated.Height;
            float scale = Math.Min(scaleX, scaleY) * 0.96f;
            if (scale <= 0) scale = 1f;

            _zoom = 1f;
            SetZoom(scale);
            CenterPicture();
        }

        private void OnZoomInClick(object sender, EventArgs e) { SetZoom(_zoom * ZoomStep); }

        private void OnZoomOutClick(object sender, EventArgs e) { SetZoom(_zoom / ZoomStep); }

        private void OnActualSizeClick(object sender, EventArgs e) { SetZoom(1f); CenterPicture(); }

        private void OnFitClick(object sender, EventArgs e) { ZoomFit(); }

        private void OnRotateLeftClick(object sender, EventArgs e)
        {
            _quarterTurns = (_quarterTurns + 3) % 4;
            ApplyImage();
        }

        private void OnRotateRightClick(object sender, EventArgs e)
        {
            _quarterTurns = (_quarterTurns + 1) % 4;
            ApplyImage();
        }

        private void OnCloseClick(object sender, EventArgs e) { Close(); }

        private void PictureDoubleClick(object sender, EventArgs e)
        {
            _quarterTurns = 0;
            _zoom = 1f;
            ApplyImage();
        }

        private void CanvasResize(object sender, EventArgs e) { CenterPicture(); }

        private void CanvasMouseWheel(object sender, MouseEventArgs e)
        {
            float factor = e.Delta > 0 ? ZoomStep : 1f / ZoomStep;
            SetZoom(_zoom * factor);
        }

        private void CanvasMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            if (_canvas.ClientSize.Width >= _picture.Width
                && _canvas.ClientSize.Height >= _picture.Height)
            {
                return;
            }

            _dragging = true;
            _dragStart = e.Location;
            _scrollStart = _canvas.AutoScrollPosition;
            _canvas.Cursor = Cursors.SizeAll;
        }

        private void CanvasMouseMove(object sender, MouseEventArgs e)
        {
            if (!_dragging) return;

            int dx = e.X - _dragStart.X;
            int dy = e.Y - _dragStart.Y;
            _canvas.AutoScrollPosition = new Point(
                -_scrollStart.X - dx,
                -_scrollStart.Y - dy);
        }

        private void CanvasMouseUp(object sender, MouseEventArgs e)
        {
            _dragging = false;
            _canvas.Cursor = Cursors.Default;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);

            if (e.KeyCode == Keys.Escape)
            {
                Close();
            }
            else if (e.KeyCode == Keys.Add || e.KeyCode == Keys.Oemplus)
            {
                SetZoom(_zoom * ZoomStep);
            }
            else if (e.KeyCode == Keys.Subtract || e.KeyCode == Keys.OemMinus)
            {
                SetZoom(_zoom / ZoomStep);
            }
            else if (e.KeyCode == Keys.R)
            {
                _quarterTurns = (_quarterTurns + 1) % 4;
                ApplyImage();
            }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);

            if (_rotated != null && !ReferenceEquals(_rotated, _source))
            {
                _rotated.Dispose();
            }
            if (_source != null)
            {
                _source.Dispose();
            }
        }
    }
}
