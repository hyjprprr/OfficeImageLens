namespace ImageLens
{
    /// <summary>
    /// COM 加载项接口直接使用 Office 官方的 Extensibility.IDTExtensibility2，
    /// 不再自己声明，避免 COM vtable 签名不一致导致的 fail-fast 崩溃。
    /// </summary>
    internal static class OfficeShapeType
    {
        // Office.MsoShapeType
        internal const int MsoPicture = 13;
        internal const int MsoLinkedPicture = 11;
        internal const int MsoFillPicture = 6;

        // Word.WdInlineShapeType
        internal const int WdInlineShapePicture = 3;
        internal const int WdInlineShapeLinkedPicture = 4;

        // PowerPoint.PpSelectionType
        internal const int PpSelectionShapes = 2;
    }
}
