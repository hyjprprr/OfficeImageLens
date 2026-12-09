using System;
using System.Drawing;

namespace ImageLens
{
    /// <summary>
    /// 一次探测的结果。图片本身用懒加载：只有选中项变化时才去动剪贴板，
    /// 否则每 200 毫秒复制一次图片会把用户剪贴板折腾坏。
    /// </summary>
    internal sealed class SelectionInfo
    {
        public SelectionInfo(string key, Rectangle screenBounds, Func<Image> capture, bool floatingShape = false)
        {
            Key = key;
            ScreenBounds = screenBounds;
            Capture = capture;
            FloatingShape = floatingShape;
        }

        public string Key { get; private set; }

        public Rectangle ScreenBounds { get; private set; }

        public Func<Image> Capture { get; private set; }

        /// <summary>
        /// true = 浮动图片（Shapes 集合里的 Picture），false = 单元格内图片或 Word 图片。
        /// 两类图片的 Excel「布局选项」按钮垂直位置不同，浮层据此调整高度；
        /// Word 图片虽为 false，但浮层会按宿主名改用浮动按钮高度，避免上下错位。
        /// </summary>
        public bool FloatingShape { get; private set; }
    }
}
