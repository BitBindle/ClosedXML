using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// Stops an insert or a delete of cells that moves only some cells of a table, as in Excel. Also stops a delete of a header row
/// without the rest of its table. Also stops a shift that puts a table on cells of a different table or of the autofilter of
/// the sheet. ClosedXML can't load a file with such tables.
/// </summary>
internal static class TableOverlapCheck
{
    /// <summary>
    /// Does the sheet have a table? In a different sheet, the check has no effect.
    /// </summary>
    internal static bool HasTable(XLWorksheet sheet) => sheet.Tables.Any<XLTable>();

    /// <summary>
    /// Check the tables before the first change of the sheet.
    /// </summary>
    /// <param name="sheet">The sheet of the change.</param>
    /// <param name="shifts">The inserts and the deletes in the order of the operation.</param>
    /// <param name="changedTable">The table that gets a new area from the operation, or <c>null</c>.</param>
    /// <param name="newArea">The new area of <paramref name="changedTable"/>. Without an area, a resize gives a new area to the table. The
    /// check then ignores the table, and <see cref="TableResizeCheck"/> finds the tables with only some moved cells.</param>
    /// <exception cref="InvalidOperationException">
    /// The operation moves only some cells of a table. Or it deletes the header row, but not the full table. Or it puts a table on
    /// cells of a different table or of the autofilter of the sheet.
    /// </exception>
    internal static void ThrowIfShiftBreaksTables(XLWorksheet sheet, IReadOnlyList<XLCellShift> shifts, XLTable? changedTable = null, Area? newArea = null)
    {
        // The delete and the insert of a resize can move only some cells of a table to a different row and back.
        var isResize = changedTable is not null && newArea is null;
        if (!isResize)
            ThrowIfDeletesHeaderRow(sheet, shifts);

        // A shift of full rows or full columns moves each table with all its cells.
        if (newArea is null && shifts.All(static shift => shift.IsRowShift ? shift.Area.HasFullRowWidth : shift.Area.HasFullColumnHeight))
            return;

        var tables = new List<MovedTable>();
        if (newArea is { } area)
            tables.Add(new MovedTable(changedTable is null ? $"new table {area}" : GetDescription(changedTable), changedTable?.Area ?? area.SliceFromTop(1), area));

        foreach (var table in sheet.Tables.Cast<XLTable>())
        {
            if (table != changedTable && table.RangeAddress.IsValid && Apply(shifts, table.Area, isResize ? null : table) is { } movedArea)
                tables.Add(new MovedTable(GetDescription(table), table.Area, movedArea));
        }

        // The filter moves by the same rules as a table.
        if (sheet.AutoFilter is { IsEnabled: true, Range: { RangeAddress.IsValid: true } filterRange })
        {
            var filterArea = Area.FromRangeAddress(filterRange.RangeAddress);
            if (Apply(shifts, filterArea) is { } movedFilterArea)
                tables.Add(new MovedTable("autofilter of the sheet", filterArea, movedFilterArea));
        }

        foreach (var moved in tables.Where(static table => table.IsChanged))
        {
            foreach (var other in tables)
            {
                // A file can have tables that overlap at blank cells. A change of the sheet does not need to correct them.
                if (other != moved && moved.NewArea.Intersects(other.NewArea) && !moved.OldArea.Intersects(other.OldArea))
                    throw new InvalidOperationException($"The operation would put the {moved.Description} on cells of the {other.Description}.");
            }
        }
    }

    /// <summary>
    /// In Excel, the command "Delete" is not available for the header row of a table. A delete of the full table removes the table.
    /// </summary>
    private static void ThrowIfDeletesHeaderRow(XLWorksheet sheet, IReadOnlyList<XLCellShift> shifts)
    {
        if (!shifts.Any(static shift => !shift.IsInsert && shift.IsRowShift))
            return;

        foreach (var table in sheet.Tables.Cast<XLTable>())
        {
            if (!table.ShowHeaderRow || !table.RangeAddress.IsValid)
                continue;

            Area? tableArea = table.Area;
            Area? headerArea = table.Area.SliceFromTop(1);
            foreach (var shift in shifts)
            {
                tableArea = tableArea is { } currentTable ? shift.MoveRange(currentTable) : null;
                headerArea = headerArea is { } currentHeader ? shift.MoveRange(currentHeader) : null;
            }

            if (tableArea is not null && headerArea is null)
                throw new InvalidOperationException($"The operation would delete the header row of the {GetDescription(table)}, but not the full table. Hide the header row or delete the full table.");
        }
    }

    private static string GetDescription(XLTable table) => $"table '{table.Name}'";

    private static Area? Apply(IReadOnlyList<XLCellShift> shifts, Area area, XLTable? table = null)
    {
        Area? moved = area;
        foreach (var shift in shifts)
        {
            if (moved is not { } current)
                return null;

            if (table is not null && shift.MovedArea.Intersects(current) && !shift.MovesFullWidthOf(current))
                throw new InvalidOperationException($"The operation would move only some cells of the {GetDescription(table)}.");

            moved = shift.MoveRange(current);
        }

        return moved;
    }

    private sealed record MovedTable(string Description, Area OldArea, Area NewArea)
    {
        internal bool IsChanged => OldArea != NewArea;
    }
}
