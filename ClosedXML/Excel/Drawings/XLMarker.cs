// Keep this file CodeMaid organised and cleaned
using System;
using System.Diagnostics;
using System.Drawing;

namespace ClosedXML.Excel.Drawings
{
    [DebuggerDisplay("{Address} {Offset}")]
    internal class XLMarker
    {
        // Using a range to store the location so that it gets added to the range repository
        // and hence will be adjusted when there are insertions / deletions
        private IXLRange rangeCell;

        internal XLMarker(IXLCell cell)
                    : this(cell.AsRange(), new System.Drawing.Point(0, 0))
        { }

        internal XLMarker(IXLCell cell, System.Drawing.Point offset)
            : this(cell.AsRange(), offset)
        { }

        private XLMarker(IXLRange rangeCell, System.Drawing.Point offset)
        {
            if (rangeCell.RowCount() != 1 || rangeCell.ColumnCount() != 1)
                throw new ArgumentException("Range should contain only one cell.", nameof(rangeCell));

            this.rangeCell = rangeCell;
            this.Offset = offset;
        }

        /// <summary>
        /// Use a different range object for the position if the marker uses <paramref name="oldRange"/>.
        /// </summary>
        internal void ReplaceRange(IXLRange oldRange, IXLRange newRange)
        {
            if (ReferenceEquals(rangeCell, oldRange))
                rangeCell = newRange;
        }

        public IXLCell Cell { get => rangeCell.FirstCell(); }
        public Int32 ColumnNumber { get => rangeCell.RangeAddress.FirstAddress.ColumnNumber; }
        public System.Drawing.Point Offset { get; set; }
        public Int32 RowNumber { get => rangeCell.RangeAddress.FirstAddress.RowNumber; }

        internal void MoveTo(IXLCell cell, System.Drawing.Point offset)
        {
            rangeCell = cell.AsRange();
            Offset = offset;
        }
    }
}
