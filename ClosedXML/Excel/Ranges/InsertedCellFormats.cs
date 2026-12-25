using System.Collections.Generic;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The formats of cells after an insert of cells that shifts other cells. A cell without its own format shows the
    /// format of its row, its column or the sheet. The insert does not move the rows and the columns, so such a cell can
    /// have a different visible format at its new address.
    /// </summary>
    internal static class InsertedCellFormats
    {
        /// <summary>
        /// Keep the visible formats of the cells that moved down. The formats of the rows are at their old positions.
        /// </summary>
        internal static void KeepMovedDown(XLWorksheet sheet, Area insertedArea)
        {
            var rows = sheet.Internals.RowsCollection;
            var height = insertedArea.Height;
            var changedRows = new HashSet<int>();
            foreach (var (rowNumber, row) in rows)
            {
                if (row.FormatValue is null)
                    continue;

                AddChangedRow(rowNumber);
                AddChangedRow(rowNumber + height);
            }

            foreach (var row in changedRows)
            {
                for (var column = insertedArea.LeftColumn; column <= insertedArea.RightColumn; ++column)
                    KeepInheritedFormat(sheet, new Point(row - height, column), new Point(row, column));
            }

            void AddChangedRow(int row)
            {
                if (row > insertedArea.BottomRow && row <= XLHelper.MaxRowNumber && !Equals(GetFormat(row - height), GetFormat(row)))
                    changedRows.Add(row);
            }

            XLCellFormatValue? GetFormat(int row) => rows.TryGetValue(row, out var xlRow) ? xlRow.FormatValue : null;
        }

        /// <summary>
        /// Keep the visible formats of the cells that moved to the right. The formats of the columns are at their old positions.
        /// </summary>
        internal static void KeepMovedRight(XLWorksheet sheet, Area insertedArea)
        {
            var columns = sheet.Internals.ColumnsCollection;
            var width = insertedArea.Width;
            var changedColumns = new HashSet<int>();
            foreach (var column in columns.Keys)
            {
                AddChangedColumn(column);
                AddChangedColumn(column + width);
            }

            // All columns of the tail have the same format, so only the cells from the columns before the tail can change.
            if (columns.Tail is { } tail)
            {
                for (var column = tail.FirstColumn; column < tail.FirstColumn + width; ++column)
                    AddChangedColumn(column);
            }

            foreach (var column in changedColumns)
            {
                for (var row = insertedArea.TopRow; row <= insertedArea.BottomRow; ++row)
                    KeepInheritedFormat(sheet, new Point(row, column - width), new Point(row, column));
            }

            void AddChangedColumn(int column)
            {
                if (column > insertedArea.RightColumn && column <= XLHelper.MaxColumnNumber && !Equals(columns.GetFormat(column - width), columns.GetFormat(column)))
                    changedColumns.Add(column);
            }
        }

        /// <summary>
        /// Give the new cells the visible formats of the cells above them.
        /// </summary>
        /// <param name="sheet">The sheet of the insert.</param>
        /// <param name="insertedArea">The area of the new cells. It is not in the first row.</param>
        /// <param name="areRowsNew">Are the new cells in new rows? The caller gives the format of the row above to them.</param>
        internal static void CopyFromAbove(XLWorksheet sheet, Area insertedArea, bool areRowsNew)
        {
            var sourceRow = insertedArea.TopRow - 1;
            var ownFormats = GetPointsWithFormat(sheet, new Area(sourceRow, insertedArea.LeftColumn, sourceRow, insertedArea.RightColumn));
            for (var row = insertedArea.TopRow; row <= insertedArea.BottomRow; ++row)
            {
                if (!areRowsNew && (HasRowFormat(sourceRow) || HasRowFormat(row)))
                {
                    for (var column = insertedArea.LeftColumn; column <= insertedArea.RightColumn; ++column)
                        KeepInheritedFormat(sheet, new Point(sourceRow, column), new Point(row, column));
                }

                foreach (var source in ownFormats)
                    CopyOwnFormat(sheet, source, new Point(row, source.Column));
            }

            bool HasRowFormat(int row) => sheet.Internals.RowsCollection.TryGetValue(row, out var xlRow) && xlRow.FormatValue is not null;
        }

        /// <summary>
        /// Give the new cells the visible formats of the cells to the left of them.
        /// </summary>
        /// <param name="sheet">The sheet of the insert.</param>
        /// <param name="insertedArea">The area of the new cells. It is not in the first column.</param>
        /// <param name="areColumnsNew">Are the new cells in new columns? The caller gives the format of the column on the left to them.</param>
        internal static void CopyFromLeft(XLWorksheet sheet, Area insertedArea, bool areColumnsNew)
        {
            var columns = sheet.Internals.ColumnsCollection;
            var sourceColumn = insertedArea.LeftColumn - 1;
            var ownFormats = GetPointsWithFormat(sheet, new Area(insertedArea.TopRow, sourceColumn, insertedArea.BottomRow, sourceColumn));
            for (var column = insertedArea.LeftColumn; column <= insertedArea.RightColumn; ++column)
            {
                if (!areColumnsNew && !Equals(columns.GetFormat(sourceColumn), columns.GetFormat(column)))
                {
                    for (var row = insertedArea.TopRow; row <= insertedArea.BottomRow; ++row)
                        KeepInheritedFormat(sheet, new Point(row, sourceColumn), new Point(row, column));
                }

                foreach (var source in ownFormats)
                    CopyOwnFormat(sheet, source, new Point(source.Row, column));
            }
        }

        private static List<Point> GetPointsWithFormat(XLWorksheet sheet, Area area)
        {
            var points = new List<Point>();
            using var enumerator = sheet.Internals.CellsCollection.FormatSlice.GetEnumerator(area);
            while (enumerator.MoveNext())
                points.Add(enumerator.Current);

            return points;
        }

        private static void CopyOwnFormat(XLWorksheet sheet, Point source, Point target)
        {
            var formats = sheet.Internals.CellsCollection.FormatSlice;
            formats.Set(target, formats.GetFormat(source));
        }

        /// <summary>
        /// Give the target the row, column or sheet format of the source, if the target has no format and shows a different one.
        /// </summary>
        private static void KeepInheritedFormat(XLWorksheet sheet, Point source, Point target)
        {
            var formats = sheet.Internals.CellsCollection.FormatSlice;
            if (formats.GetFormat(target) is not null)
                return;

            var format = sheet.GetInheritedFormat(source);
            if (!format.Equals(sheet.GetInheritedFormat(target)))
                formats.Set(target, format);
        }
    }
}
