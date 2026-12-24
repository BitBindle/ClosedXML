using System;

namespace ClosedXML.Excel.Drawings
{
    /// <summary>
    /// The position and the size of a picture. Two pictures with an equal layout have the same anchor.
    /// </summary>
    internal sealed record XLPictureLayout(
        XLPicturePlacement Placement,
        Int32 Width,
        Int32 Height,
        (Int32 Row, Int32 Column, System.Drawing.Point Offset)? TopLeft,
        (Int32 Row, Int32 Column, System.Drawing.Point Offset)? BottomRight);
}
