using System;
using System.Drawing;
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
            try
            {
                string slideName = (string)shape.Parent.Name;
                key = "P:" + slideName + ":" + (string)shape.Name;
                bounds = GetBounds(window, shape);
            }
            catch
            {
                return null;
            }

            dynamic capturedShape = shape;
            return new SelectionInfo(
                key,
                bounds,
                delegate { return ClipboardImage.Capture(delegate { capturedShape.Copy(); }); });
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

            return new Rectangle(x, y, right - x, bottom - y);
        }
    }
}
