using System;
using System.Collections.Generic;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The formats of cells after an insert or a delete of cells that shifts other cells. A cell without its own format
    /// shows the format of its row, its column or the sheet. The shift does not move the rows and the columns, so such a
    /// cell can have a different visible format at its new address.
    /// </summary>
    internal static class ShiftedCellFormats
    {
        /// <summary>
        /// Keep the visible formats of the cells that moved to other rows. The formats of the rows are at their old positions.
        /// </summary>
        /// <param name="sheet">The sheet of the cells.</param>
        /// <param name="movedArea">The area of the moved cells after the shift.</param>
        /// <param name="offset">The number of rows that the cells moved down. It is negative for a move up.</param>
        internal static void KeepMovedRows(XLWorksheet sheet, Area movedArea, int offset)
        {
            var rows = sheet.Internals.RowsCollection;
            foreach (var (rowNumber, row) in rows)
            {
                if (row.FormatValue is not { } format)
                    continue;

                // Read each other row only one time, because a sheet can have many rows with a format.
                if (IsInMovedArea(rowNumber))
                    KeepFormatsOfRow(rowNumber, GetFormat(rowNumber - offset), format);

                // If the new row also has a format, the loop finds it.
                var newRow = rowNumber + offset;
                if (IsInMovedArea(newRow) && GetFormat(newRow) is null)
                    KeepFormatsOfRow(newRow, format, null);
            }

            void KeepFormatsOfRow(int row, XLCellFormatValue? oldFormat, XLCellFormatValue? newFormat)
            {
                if (Equals(oldFormat, newFormat))
                    return;

                for (var column = movedArea.LeftColumn; column <= movedArea.RightColumn; ++column)
                    KeepInheritedFormat(sheet, new Point(row - offset, column), new Point(row, column), oldFormat, newFormat);
            }

            bool IsInMovedArea(int row) => row >= movedArea.TopRow && row <= movedArea.BottomRow;

            XLCellFormatValue? GetFormat(int row) => rows.TryGetValue(row, out var xlRow) ? xlRow.FormatValue : null;
        }

        /// <summary>
        /// Keep the visible formats of the cells that moved to other columns. The formats of the columns are at their old positions.
        /// </summary>
        /// <param name="sheet">The sheet of the cells.</param>
        /// <param name="movedArea">The area of the moved cells after the shift.</param>
        /// <param name="offset">The number of columns that the cells moved to the right. It is negative for a move to the left.</param>
        internal static void KeepMovedColumns(XLWorksheet sheet, Area movedArea, int offset)
        {
            var columns = sheet.Internals.ColumnsCollection;
            var changedColumns = new HashSet<int>();
            foreach (var column in columns.Keys)
            {
                AddChangedColumn(column);
                AddChangedColumn(column + offset);
            }

            // All columns of the tail have the same format, so only the cells that moved into the tail or out of it can change.
            if (columns.Tail is { } tail)
            {
                var firstColumn = Math.Min(tail.FirstColumn, tail.FirstColumn + offset);
                for (var column = firstColumn; column < firstColumn + Math.Abs(offset); ++column)
                    AddChangedColumn(column);
            }

            foreach (var column in changedColumns)
            {
                for (var row = movedArea.TopRow; row <= movedArea.BottomRow; ++row)
                    KeepInheritedFormat(sheet, new Point(row, column - offset), new Point(row, column));
            }

            void AddChangedColumn(int column)
            {
                if (column >= movedArea.LeftColumn && column <= movedArea.RightColumn && !Equals(columns.GetFormat(column - offset), columns.GetFormat(column)))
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

        /// <summary>
        /// Give the default format to new cells that would show the format of their row or column. The new cells in the first
        /// row or the first column have no cell before them.
        /// </summary>
        /// <param name="sheet">The sheet of the insert.</param>
        /// <param name="insertedArea">The area of the new cells.</param>
        internal static void SetDefaultFormat(XLWorksheet sheet, Area insertedArea)
        {
            var defaultFormat = sheet.Workbook.Styles.DefaultCellFormat;
            var formats = sheet.Internals.CellsCollection.FormatSlice;

            // Most rows have no format. Their cells show the same formats, so find the columns of the changed cells only one time.
            var changedColumns = new List<int>();
            for (var column = insertedArea.LeftColumn; column <= insertedArea.RightColumn; ++column)
            {
                if (!defaultFormat.Equals(sheet.Internals.ColumnsCollection.GetFormat(column) ?? sheet.FormatValue ?? defaultFormat))
                    changedColumns.Add(column);
            }

            for (var row = insertedArea.TopRow; row <= insertedArea.BottomRow; ++row)
            {
                var rowFormat = sheet.Internals.RowsCollection.TryGetValue(row, out var xlRow) ? xlRow.FormatValue : null;
                if (rowFormat is null)
                {
                    foreach (var column in changedColumns)
                        formats.Set(new Point(row, column), defaultFormat);
                }
                else if (!defaultFormat.Equals(rowFormat))
                {
                    for (var column = insertedArea.LeftColumn; column <= insertedArea.RightColumn; ++column)
                        formats.Set(new Point(row, column), defaultFormat);
                }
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
        /// <param name="sheet">The sheet of the cells.</param>
        /// <param name="source">The cell that shows the format.</param>
        /// <param name="target">The cell that gets the format.</param>
        /// <param name="sourceRowFormat">The format of the row of the source, if the caller knows it.</param>
        /// <param name="targetRowFormat">The format of the row of the target, if the caller knows it.</param>
        private static void KeepInheritedFormat(XLWorksheet sheet, Point source, Point target, XLCellFormatValue? sourceRowFormat = null, XLCellFormatValue? targetRowFormat = null)
        {
            var formats = sheet.Internals.CellsCollection.FormatSlice;
            if (formats.GetFormat(target) is not null)
                return;

            var format = sourceRowFormat ?? sheet.GetInheritedFormat(source);
            if (!format.Equals(targetRowFormat ?? sheet.GetInheritedFormat(target)))
                formats.Set(target, format);
        }
    }
}
