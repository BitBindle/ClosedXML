using System;

namespace ClosedXML.Excel.Drawings
{
    /// <summary>
    /// The anchor that a picture has in the drawing part of the last load or save.
    /// </summary>
    /// <param name="Index">The index of the anchor in the drawing part.</param>
    /// <param name="Layout">The layout of the picture. If the picture has another layout, it needs a new anchor.</param>
    /// <param name="CellSizes">The sizes of the cells. If the cells have other sizes, the picture needs a new anchor.</param>
    internal sealed record XLSavedAnchor(Int32 Index, XLPictureLayout Layout, XLAnchorCellSizes? CellSizes);
}
