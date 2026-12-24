using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel.Drawings
{
    /// <summary>
    /// The widths of the columns and the heights of the rows that give a picture its size or its position. An anchor with
    /// two cells can say that the picture does not change with the cells (<c>editAs</c>). But the anchor has no size, so
    /// it is correct only for these widths and heights.
    /// </summary>
    internal sealed class XLAnchorCellSizes : IEquatable<XLAnchorCellSizes>
    {
        private readonly (Double Column, Double Row) _defaultSizes;
        private readonly List<(Int32 Number, Double Size)> _columns;
        private readonly List<(Int32 Number, Double Size)> _rows;

        private XLAnchorCellSizes(XLWorksheet sheet, Area area)
        {
            _defaultSizes = (sheet.ColumnWidth, sheet.RowHeight);
            _columns = GetSizes(sheet.Internals.ColumnsCollection, area.LeftColumn, area.RightColumn, column => column.IsHidden ? 0 : column.Width, sheet.ColumnWidth);
            _rows = GetSizes(sheet.Internals.RowsCollection, area.TopRow, area.BottomRow, row => row.IsHidden ? 0 : row.Height, sheet.RowHeight);
        }

        /// <summary>
        /// Gets the sizes that are different from the default size, in the order of the numbers.
        /// </summary>
        private static List<(Int32 Number, Double Size)> GetSizes<T>(IDictionary<Int32, T> items, Int32 first, Int32 last, Func<T, Double> getSize, Double defaultSize)
        {
            // An area can have many more numbers than the sheet has items, and the sheet can have many more items than the area.
            var numbers = last - first < items.Count
                ? Enumerable.Range(first, last - first + 1)
                : items.Keys.Where(number => number >= first && number <= last).Order();

            var sizes = new List<(Int32 Number, Double Size)>();
            foreach (var number in numbers)
            {
                if (items.TryGetValue(number, out var item) && getSize(item) is var size && size != defaultSize)
                    sizes.Add((number, size));
            }

            return sizes;
        }

        /// <summary>
        /// Gets the current sizes for the anchor.
        /// </summary>
        /// <returns><c>null</c>, if the anchor is correct for all widths and heights.</returns>
        internal static XLAnchorCellSizes? Create(XLWorksheet sheet, OpenXmlElement anchor)
        {
            if (anchor is not Xdr.TwoCellAnchor { EditAs: { HasValue: true } editAs } twoCellAnchor || editAs.Value == Xdr.EditAsValues.TwoCell)
                return null;

            var from = GetCell(twoCellAnchor.FromMarker);
            var to = GetCell(twoCellAnchor.ToMarker);

            // The position in the sheet depends on all the columns and rows before the picture.
            var isAbsolute = editAs.Value == Xdr.EditAsValues.Absolute;
            return new XLAnchorCellSizes(sheet, new Area(
                isAbsolute ? XLHelper.MinRowNumber : Math.Min(from.Row, to.Row),
                isAbsolute ? XLHelper.MinColumnNumber : Math.Min(from.Column, to.Column),
                Math.Max(from.Row, to.Row),
                Math.Max(from.Column, to.Column)));

            static Point GetCell(Xdr.MarkerType? marker)
            {
                return new Point(
                    GetNumber(marker?.RowId, XLHelper.MaxRowNumber),
                    GetNumber(marker?.ColumnId, XLHelper.MaxColumnNumber));
            }

            static Int32 GetNumber(OpenXmlLeafTextElement? index, Int32 last)
            {
                _ = Int32.TryParse(index?.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value);
                return Math.Clamp(value, 0, last - 1) + 1;
            }
        }

        public Boolean Equals(XLAnchorCellSizes? other)
        {
            return other is not null &&
                   _defaultSizes == other._defaultSizes &&
                   _columns.SequenceEqual(other._columns) &&
                   _rows.SequenceEqual(other._rows);
        }

        public override Boolean Equals(Object? obj) => Equals(obj as XLAnchorCellSizes);

        public override Int32 GetHashCode() => HashCode.Combine(_defaultSizes, _columns.Count, _rows.Count);
    }
}
