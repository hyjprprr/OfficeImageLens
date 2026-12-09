using System;
using System.Drawing;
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
                        return new SelectionInfo(key, bounds, WordCapture(application, shape));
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
                        return new SelectionInfo(key, bounds, WordCapture(application, shape));
                    }
                }
            }
            catch { }

            return null;
        }

        /// <summary>
        /// Word 的 InlineShape 没有 Copy 方法，只能先选中再用 Selection.CopyAsPicture。
        /// 浮动 Shape 也走同一条路，保证拿到的是纯图片。
        /// </summary>
        private static Func<Image> WordCapture(dynamic application, dynamic shape)
        {
            return delegate
            {
                return ClipboardImage.Capture(delegate
                {
                    shape.Select();
                    application.Selection.CopyAsPicture();
                });
            };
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
            return new Rectangle(left, top, width, height);
        }
    }
}
