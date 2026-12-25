using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// An insert of cells through a range of full rows or full columns. The insert moves the rows or the columns with their
    /// properties.
    /// </summary>
    internal static class SheetLineInsert
    {
        /// <summary>
        /// Insert rows. A new row keeps the height that its address had before the insert. The height of a hidden row moves
        /// with the row, because the new row is visible.
        /// </summary>
        /// <param name="sheet">The sheet of the insert.</param>
        /// <param name="firstRow">The first row that moves.</param>
        /// <param name="numberOfRows">The number of new rows.</param>
        /// <param name="formatFromAbove">Do the new rows get the formats of the row above them?</param>
        /// <returns>The inserted range.</returns>
        internal static XLRange InsertRows(XLWorksheet sheet, int firstRow, int numberOfRows, bool formatFromAbove)
        {
            XLWorksheet.ThrowIfInsertDoesNotFit(firstRow, numberOfRows, rows: true);
            var lastRow = firstRow + numberOfRows - 1;
            var rows = sheet.Internals.RowsCollection;
            var heights = rows
                .Where(row => row.Key >= firstRow && row.Key <= lastRow && row.Value.HeightChanged && !row.Value.IsHidden)
                .Select(row => (Row: row.Key, row.Value.Height))
                .ToList();

            // Check before the rows collection changes.
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(sheet, rows: true, firstRow, numberOfRows))
            {
                rows.ShiftRowsDown(firstRow, numberOfRows);
                sheet.Range(firstRow, 1, firstRow, XLHelper.MaxColumnNumber).InsertRowsAboveVoid(true, numberOfRows, formatFromAbove);
            }

            // The new cells already have the formats that are different from the format of the row.
            foreach (var (row, height) in heights)
                sheet.Row(row, false).Height = height;

            if (formatFromAbove && firstRow > 1 && rows.TryGetValue(firstRow - 1, out var rowAbove) && rowAbove.FormatValue is { } format)
            {
                for (var row = firstRow; row <= lastRow; ++row)
                    sheet.Row(row, false).FormatValue = format;
            }

            // The comments of the first moved row are beside the last new row.
            if (lastRow < XLHelper.MaxRowNumber)
                sheet.Internals.CellsCollection.LimitRowOffsetsOfComments(lastRow + 1);

            return sheet.Range(firstRow, 1, lastRow, XLHelper.MaxColumnNumber);
        }

        /// <summary>
        /// Insert columns. A new column keeps the width that its address had before the insert. The width of a hidden column
        /// moves with the column, because the new column is visible and the width can be zero.
        /// </summary>
        /// <param name="sheet">The sheet of the insert.</param>
        /// <param name="firstColumn">The first column that moves.</param>
        /// <param name="numberOfColumns">The number of new columns.</param>
        /// <param name="formatFromLeft">Do the new columns get the formats of the column to the left of them?</param>
        /// <returns>The inserted range.</returns>
        internal static XLRange InsertColumns(XLWorksheet sheet, int firstColumn, int numberOfColumns, bool formatFromLeft)
        {
            XLWorksheet.ThrowIfInsertDoesNotFit(firstColumn, numberOfColumns, rows: false);
            var lastColumn = firstColumn + numberOfColumns - 1;
            var columns = sheet.Internals.ColumnsCollection;
            var widths = new List<(int Column, double Width)>();
            for (var column = firstColumn; column <= lastColumn; ++column)
            {
                if (GetWidth(column) is { } width)
                    widths.Add((column, width));
            }

            // Check before the columns collection changes.
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(sheet, rows: false, firstColumn, numberOfColumns))
            {
                columns.ShiftColumnsRight(firstColumn, numberOfColumns);
                sheet.Range(1, firstColumn, XLHelper.MaxRowNumber, firstColumn).InsertColumnsBeforeVoid(true, numberOfColumns, formatFromLeft);
            }

            // A new column between the last columns with a common entry would be a part of the entry.
            if (columns.Tail is { } entry && (entry.IsHidden || entry.Collapsed || entry.OutlineLevel > 0))
            {
                for (var column = Math.Max(firstColumn, entry.FirstColumn); column <= lastColumn; ++column)
                {
                    var newColumn = sheet.Column(column, false);
                    if (entry.IsHidden)
                        newColumn.Width = sheet.ColumnWidth;

                    newColumn.IsHidden = false;
                    newColumn.Collapsed = false;
                    newColumn.OutlineLevel = 0;
                }
            }

            // The new cells already have the formats that are different from the format of the column.
            foreach (var (column, width) in widths)
                sheet.Column(column, false).Width = width;

            if (formatFromLeft && firstColumn > 1 && columns.GetFormat(firstColumn - 1) is { } format)
            {
                for (var column = firstColumn; column <= lastColumn; ++column)
                    sheet.Column(column, false).FormatValue = format;
            }

            return sheet.Range(1, firstColumn, XLHelper.MaxRowNumber, lastColumn);

            double? GetWidth(int column)
            {
                if (columns.TryGetValue(column, out var xlColumn))
                    return xlColumn.IsHidden ? null : xlColumn.Width;

                return columns.Tail is { IsHidden: false } tail && tail.Contains(column) ? tail.Width : null;
            }
        }
    }
}
