using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace ImageLens
{
    /// <summary>
    /// 从 Office 选中的图片形状里取图。Interop 没有直接暴露原始图片字节，
    /// 所以走「复制形状 -&gt; 读剪贴板 PNG/Bitmap -&gt; 还原剪贴板」这条路。
    /// </summary>
    internal static class ClipboardImage
    {
        public static Image Capture(Action copyAction)
        {
            IDataObject previous = null;
            bool hasPrevious = false;

            try
            {
                previous = Clipboard.GetDataObject();
                hasPrevious = previous != null;
            }
            catch
            {
                // 剪贴板被别的进程锁住时不影响主流程
            }

            try
            {
                copyAction();
                return ReadImage();
            }
            catch
            {
                return null;
            }
            finally
            {
                if (hasPrevious)
                {
                    try { Clipboard.SetDataObject(previous, true); }
                    catch { /* 还原失败就算了，不能因为剪贴板挂掉插件 */ }
                }
            }
        }

        private static Image ReadImage()
        {
            IDataObject data = null;
            try { data = Clipboard.GetDataObject(); }
            catch { return null; }
            if (data == null) return null;

            // PNG 是无损格式，优先拿它
            Image image = ToImage(TryGet(data, "PNG"));
            if (image != null) return image;

            image = ToImage(TryGet(data, DataFormats.Bitmap));
            if (image != null) return image;

            try
            {
                if (Clipboard.ContainsImage())
                {
                    Image raw = Clipboard.GetImage();
                    if (raw != null) return new Bitmap(raw);
                }
            }
            catch { }

            return null;
        }

        private static object TryGet(IDataObject data, string format)
        {
            try
            {
                if (!data.GetDataPresent(format)) return null;
                return data.GetData(format, true);
            }
            catch
            {
                return null;
            }
        }

        private static Image ToImage(object value)
        {
            if (value == null) return null;

            Image image = value as Image;
            if (image != null) return new Bitmap(image);

            byte[] bytes = value as byte[];
            if (bytes != null && bytes.Length > 0)
            {
                try
                {
                    using (MemoryStream stream = new MemoryStream(bytes))
                    {
                        return new Bitmap(stream);
                    }
                }
                catch
                {
                    return null;
                }
            }

            MemoryStream memoryStream = value as MemoryStream;
            if (memoryStream != null && memoryStream.Length > 0)
            {
                try
                {
                    memoryStream.Position = 0;
                    return new Bitmap(memoryStream);
                }
                catch
                {
                    return null;
                }
            }

            return null;
        }
    }
}
