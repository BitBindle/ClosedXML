using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Spreadsheet;
using System;

using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel
{
    public partial class XLWorkbook
    {
        /// <summary>
        /// Gets the picture of an anchor. A picture in a group shape or in another container is a part of
        /// that container. ClosedXML does not load it, so the save keeps the container without a change.
        /// </summary>
        internal static Xdr.Picture? GetPictureFromAnchor(OpenXmlElement anchor)
        {
            return anchor is AbsoluteAnchor or OneCellAnchor or TwoCellAnchor
                ? anchor.GetFirstChild<Xdr.Picture>()
                : null;
        }

        internal static String? GetImageRelIdFromAnchor(OpenXmlElement anchor)
        {
            return GetPictureFromAnchor(anchor)?.BlipFill?.Blip?.Embed?.Value;
        }
    }
}
