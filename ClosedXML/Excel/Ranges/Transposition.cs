using System;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The moves of the cells in a transpose of a range. An insert or a clear makes the space for the square of the longer
    /// side. The cells of the square change their places. Then a delete removes the part of the square outside the new range.
    /// </summary>
    internal sealed class Transposition
    {
        private readonly Area _range;
        private readonly Area _square;
        private readonly XLCellShift? _insert;
        private readonly XLCellShift? _delete;

        internal Transposition(XLWorksheet sheet, Area range, XLTransposeOptions option)
        {
            _range = range;
            var side = Math.Max(range.Width, range.Height);
            _square = new Area(range.TopRow, range.LeftColumn, range.TopRow + side - 1, range.LeftColumn + side - 1);
            NewRange = new Area(range.TopRow, range.LeftColumn, range.TopRow + range.Width - 1, range.LeftColumn + range.Height - 1);
            if (range.Width == range.Height)
                return;

            var isInsertOfRows = range.Width > range.Height;
            if (option == XLTransposeOptions.MoveCells)
                _insert = new XLCellShift(sheet, GetRest(range, isInsertOfRows), IsInsert: true, IsRowShift: isInsertOfRows);

            _delete = new XLCellShift(sheet, GetRest(NewRange, !isInsertOfRows), IsInsert: false, IsRowShift: !isInsertOfRows);
        }

        /// <summary>
        /// The range after the transpose.
        /// </summary>
        internal Area NewRange { get; }

        /// <summary>
        /// Get the area of a table after the insert and the delete.
        /// </summary>
        /// <returns>The area, or <c>null</c> if the sheet no longer has the cells.</returns>
        internal Area? ShiftTable(Area area)
        {
            return Shift(area, _insert) is { } shifted ? Shift(shifted, _delete) : null;

            // A table keeps its area if only a part of it moves.
            static Area? Shift(Area area, XLCellShift? shift) => shift is { } change && change.MovesFullWidthOf(area) ? change.Apply(area) : area;
        }

        /// <summary>
        /// Does the transpose remove the totals row of a table? The last row of the table is then a data row. The insert can move
        /// the row out of the sheet, or the delete can remove it.
        /// </summary>
        /// <param name="tableArea">The area of the table with the totals row.</param>
        internal bool RemovesTotalsRowOf(Area tableArea)
        {
            var area = _insert is { } insert && insert.MovesFullWidthOf(tableArea) ? insert.Apply(tableArea) : tableArea;
            if (area is not { } shiftedArea)
                return false;

            return shiftedArea.Height < tableArea.Height ||
                   (_delete is { IsRowShift: true } delete && delete.Area.Covers(shiftedArea.SliceFromBottom(1)));
        }

        /// <summary>
        /// Get the old place of the content of a cell.
        /// </summary>
        /// <returns>The old place, or <c>null</c> if the cell is empty after the transpose.</returns>
        internal Point? GetSource(Point point)
        {
            // Go through the steps from the last to the first.
            if (_delete is { } delete)
            {
                if (GetSourceOfDelete(point, delete) is not { } deleteSource)
                    return null;

                point = deleteSource;
            }

            if (_square.Contains(point))
            {
                var source = new Point(_square.TopRow + point.Column - _square.LeftColumn, _square.LeftColumn + point.Row - _square.TopRow);
                return _range.Contains(source) ? source : null;
            }

            return _insert is { } insert ? GetSourceOfInsert(point, insert) : point;
        }

        private Area GetRest(Area range, bool isBelow)
        {
            return isBelow
                ? new Area(range.BottomRow + 1, _square.LeftColumn, _square.BottomRow, range.RightColumn)
                : new Area(_square.TopRow, range.RightColumn + 1, range.BottomRow, _square.RightColumn);
        }

        private static Point? GetSourceOfDelete(Point point, XLCellShift delete)
        {
            var area = delete.Area;
            var (row, column) = (point.Row, point.Column);
            if (delete.IsRowShift && IsColumnIn(point, area) && row >= area.TopRow)
                row += area.Height;
            else if (!delete.IsRowShift && IsRowIn(point, area) && column >= area.LeftColumn)
                column += area.Width;

            // The delete puts empty cells at the end of the sheet.
            return row <= XLHelper.MaxRowNumber && column <= XLHelper.MaxColumnNumber ? new Point(row, column) : null;
        }

        /// <summary>
        /// The point is not in the inserted area, because the square has this area.
        /// </summary>
        private static Point GetSourceOfInsert(Point point, XLCellShift insert)
        {
            var area = insert.Area;
            if (insert.IsRowShift)
                return IsColumnIn(point, area) && point.Row > area.BottomRow ? new Point(point.Row - area.Height, point.Column) : point;

            return IsRowIn(point, area) && point.Column > area.RightColumn ? new Point(point.Row, point.Column - area.Width) : point;
        }

        private static bool IsColumnIn(Point point, Area area) => point.Column >= area.LeftColumn && point.Column <= area.RightColumn;

        private static bool IsRowIn(Point point, Area area) => point.Row >= area.TopRow && point.Row <= area.BottomRow;
    }
}
