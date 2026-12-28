using System;

namespace ClosedXML.Excel;

/// <summary>
/// Checks the new range of a table before <see cref="XLTable.Resize(IXLRange)"/> changes the sheet.
/// </summary>
internal static class TableResizeCheck
{
    /// <param name="table">The table before the resize.</param>
    /// <param name="newRange">The new range of the table.</param>
    /// <param name="totalsRowChange">The number of rows that the totals row moves down. It is negative if the row moves up.</param>
    /// <exception cref="InvalidOperationException">
    /// The new range has no place for the header row, a data row and the totals row. Or it overlaps a different table or the
    /// autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it moves the new header row.
    /// </exception>
    internal static void ThrowIfOtherRangeChanges(XLTable table, XLRange newRange, int totalsRowChange)
    {
        var sheet = table.Worksheet;
        sheet.CheckRangeNotOverlappingOtherEntities(newRange, resizedTable: table);

        // A loaded table without a data row can stay without it.
        var minRowCount = 1 + (table.IsLoadedWithoutData ? 0 : 1) + (table.ShowTotalsRow ? 1 : 0);
        if (newRange.RowCount() < minRowCount)
        {
            // The caller added the totals row to a range that ends above the old totals row.
            var totalsRowText = table.ShowTotalsRow ? " A range that does not end above the old totals row needs one more row." : "";
            throw new InvalidOperationException($"The new range of table '{table.Name}' must have at least {(table.IsLoadedWithoutData ? 1 : 2)} rows for the header row and the data.{totalsRowText}");
        }

        var newArea = Area.FromRangeAddress(newRange.RangeAddress);
        if (GetMovedArea(table.Area, newArea, totalsRowChange) is not { } movedArea)
            return;

        // The delete of the old totals row moves the cells below it up. A different row would then be the header row.
        if (totalsRowChange > 0 && newArea.TopRow >= table.Area.BottomRow && movedArea.LeftColumn <= newArea.RightColumn && movedArea.RightColumn >= newArea.LeftColumn)
            throw new InvalidOperationException($"The header row of the new range can't be below the data rows of table '{table.Name}', because the move of the totals row moves the new header cells.");

        foreach (XLTable otherTable in sheet.Tables)
        {
            if (otherTable != table && HasPartIn(movedArea, otherTable))
                throw new InvalidOperationException($"The totals row of table '{table.Name}' can't move, because the move changes only some cells of table '{otherTable.Name}'.");
        }

        if (sheet.AutoFilter is { IsEnabled: true, Range: XLRange filterRange } && HasPartIn(movedArea, filterRange))
            throw new InvalidOperationException($"The totals row of table '{table.Name}' can't move, because the move changes only some cells of the worksheet's autofilter.");
    }

    /// <summary>
    /// Gets the area whose cells have a new row after the resize.
    /// </summary>
    private static Area? GetMovedArea(Area oldArea, Area newArea, int totalsRowChange)
    {
        // An insert of the new totals row in the columns of the new range.
        if (totalsRowChange < 0)
            return new Area(newArea.BottomRow, newArea.LeftColumn, XLHelper.MaxRowNumber, newArea.RightColumn);

        // A delete of the old totals row and an insert of the new one. The cells below the new totals row move up and down again.
        if (totalsRowChange > 0)
            return new Area(oldArea.BottomRow + 1, oldArea.LeftColumn, newArea.BottomRow, oldArea.RightColumn);

        return null;
    }

    private static bool HasPartIn(Area movedArea, XLRange range)
    {
        if (!range.RangeAddress.IsValid)
            return false;

        var area = Area.FromRangeAddress(range.RangeAddress);
        return movedArea.Intersect(area) is { } movedPart && movedPart != area;
    }
}
