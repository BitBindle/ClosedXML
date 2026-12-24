// Keep this file CodeMaid organised and cleaned
using System;
using System.IO;

namespace ClosedXML.Excel.Drawings
{
    public interface IXLPicture
    {
        /// <summary>
        /// The cell of the bottom right anchor. Value is null when the picture has no bottom right anchor.
        /// Only a picture with <see cref="XLPicturePlacement.MoveAndSize"/> placement has it.
        /// </summary>
        IXLCell? BottomRightCell { get; }

        /// <summary>
        /// Type of image. The supported formats are defined by OpenXML's ImagePartType.
        /// Default value is "jpeg"
        /// </summary>
        XLPictureFormat Format { get; }

        /// <summary>
        /// Current width of the picture in pixels.
        /// </summary>
        Int32 Width { get; set; }

        /// <summary>
        /// Current height of the picture in pixels.
        /// </summary>
        Int32 Height { get; set; }

        Int32 Id { get; }

        MemoryStream ImageStream { get; }

        Int32 Left { get; set; }

        /// <summary>
        /// Set the name of a picture.
        /// </summary>
        /// <exception cref="ArgumentException">Name is already used in the sheet, is null or empty.</exception>
        String Name { get; set; }

        /// <summary>
        /// Original height of the picture in pixels.
        /// </summary>
        Int32 OriginalHeight { get; }

        /// <summary>
        /// Original width of the picture in pixels.
        /// </summary>
        Int32 OriginalWidth { get; }

        XLPicturePlacement Placement { get; set; }

        Int32 Top { get; set; }

        /// <summary>
        /// The cell of the top left anchor. Value is null when the picture has no top left anchor yet.
        /// </summary>
        IXLCell? TopLeftCell { get; }

        IXLWorksheet Worksheet { get; }

        /// <summary>
        /// Create a copy of the picture on a different worksheet. The copy also keeps the other
        /// properties of a loaded picture. Examples are a crop, a rotation, an alternative text and a link.
        /// </summary>
        /// <param name="targetSheet">The worksheet to which the picture will be copied.</param>
        /// <returns>A created copy of the picture.</returns>
        IXLPicture CopyTo(IXLWorksheet targetSheet);

        /// <summary>
        /// Deletes this picture.
        /// </summary>
        void Delete();

        /// <summary>
        /// Create a copy of the picture on the same worksheet. The copy also keeps the other properties of
        /// a loaded picture. Examples are a crop, a rotation, an alternative text and a link.
        /// </summary>
        /// <returns>A created copy of the picture.</returns>
        IXLPicture Duplicate();

        System.Drawing.Point GetOffset(XLMarkerPosition position);

        IXLPicture MoveTo(Int32 left, Int32 top);

        IXLPicture MoveTo(IXLCell cell);

        IXLPicture MoveTo(IXLCell cell, Int32 xOffset, Int32 yOffset);

        IXLPicture MoveTo(IXLCell cell, System.Drawing.Point offset);

        IXLPicture MoveTo(IXLCell fromCell, IXLCell toCell);

        IXLPicture MoveTo(IXLCell fromCell, Int32 fromCellXOffset, Int32 fromCellYOffset, IXLCell toCell, Int32 toCellXOffset, Int32 toCellYOffset);

        IXLPicture MoveTo(IXLCell fromCell, System.Drawing.Point fromOffset, IXLCell toCell, System.Drawing.Point toOffset);

        IXLPicture Scale(Double factor, Boolean relativeToOriginal = false);

        IXLPicture ScaleHeight(Double factor, Boolean relativeToOriginal = false);

        IXLPicture ScaleWidth(Double factor, Boolean relativeToOriginal = false);

        IXLPicture WithPlacement(XLPicturePlacement value);

        IXLPicture WithSize(Int32 width, Int32 height);
    }
}
