using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// Stops an insert or a delete of cells that puts two tables on the same cells. A shift that moves only some cells of a table
/// does not move the table, so a different table can move to its place. ClosedXML can't load a file with such tables.
/// </summary>
internal static class TableOverlapCheck
{
    /// <summary>
    /// Check the tables before the first change of the sheet.
    /// </summary>
    /// <param name="sheet">The sheet of the change.</param>
    /// <param name="shifts">The inserts and the deletes in the order of the operation.</param>
    /// <param name="changedTable">The table that gets a new area from the operation, or <c>null</c>.</param>
    /// <param name="newArea">The new area of <paramref name="changedTable"/>. Without an area, the check ignores the table.</param>
    /// <exception cref="InvalidOperationException">The operation puts a table on cells of a different table.</exception>
    internal static void ThrowIfTablesOverlap(XLWorksheet sheet, IReadOnlyList<XLCellShift> shifts, XLTable? changedTable = null, Area? newArea = null)
    {
        // A shift of full rows or full columns moves each table with all its cells.
        if (newArea is null && shifts.All(static shift => shift.IsRowShift ? shift.Area.HasFullRowWidth : shift.Area.HasFullColumnHeight))
            return;

        var tables = new List<MovedTable>();
        if (newArea is { } area)
            tables.Add(new MovedTable(changedTable, changedTable?.Area ?? area.SliceFromTop(1), area));

        foreach (var table in sheet.Tables.Cast<XLTable>())
        {
            if (table != changedTable && table.RangeAddress.IsValid && Apply(shifts, table.Area) is { } movedArea)
                tables.Add(new MovedTable(table, table.Area, movedArea));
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

    private static Area? Apply(IReadOnlyList<XLCellShift> shifts, Area area)
    {
        Area? moved = area;
        foreach (var shift in shifts)
        {
            if (moved is not { } current)
                return null;

            moved = shift.MoveRange(current);
        }

        return moved;
    }

    private sealed record MovedTable(XLTable? Table, Area OldArea, Area NewArea)
    {
        internal bool IsChanged => OldArea != NewArea;

        internal string Description => Table is null ? $"new table {NewArea}" : $"table '{Table.Name}'";
    }
}
