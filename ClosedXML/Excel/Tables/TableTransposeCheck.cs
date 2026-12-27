using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// Checks the tables of a sheet before <see cref="XLRange.Transpose"/> changes the sheet. The rules are the same as for
/// <see cref="XLTable.Resize(IXLRange)"/>. A file can have tables that overlap, so the check permits an old overlap.
/// </summary>
internal sealed class TableTransposeCheck
{
    private readonly XLRange _range;
    private readonly Transposition _transposition;
    private readonly List<(XLTable Table, Area OldArea, Area NewArea)> _tables;

    /// <param name="range">The range of the transpose. It can be a table.</param>
    /// <param name="transposition">The moves of the cells.</param>
    /// <exception cref="InvalidOperationException">A table would lose its last data row.</exception>
    internal TableTransposeCheck(XLRange range, Transposition transposition)
    {
        _range = range;
        _transposition = transposition;
        _tables = range.Worksheet.Tables
            .Where<XLTable>(table => table.RangeAddress.IsValid)
            .Select(table => (table, table.Area, GetNewAreaWithData(table)))
            .ToList();
    }

    /// <exception cref="InvalidOperationException">
    /// A table would overlap a different table or the autofilter of the sheet.
    /// </exception>
    internal void ThrowIfShiftBreaksTables()
    {
        foreach (var (table, oldArea, newArea) in _tables.Where(table => table.OldArea != table.NewArea))
        {
            foreach (var other in _tables)
            {
                if (other.Table != table && newArea.Intersects(other.NewArea) && !oldArea.Intersects(other.OldArea))
                    throw new InvalidOperationException($"The range {_range.SheetRange} can't be transposed, because table '{table.Name}' would overlap table '{other.Table.Name}'.");
            }
        }

        if (_range.Worksheet.AutoFilter is not { IsEnabled: true, Range: XLRange { RangeAddress.IsValid: true } filterRange } ||
            GetNewArea(filterRange) is not { } newFilterArea)
            return;

        var oldFilterArea = filterRange.SheetRange;
        foreach (var (table, oldArea, newArea) in _tables)
        {
            if (newArea.Intersects(newFilterArea) && !oldArea.Intersects(oldFilterArea))
                throw new InvalidOperationException($"The range {_range.SheetRange} can't be transposed, because table '{table.Name}' would overlap the worksheet's autofilter.");
        }
    }

    /// <summary>
    /// Call the method for each array formula and each data table that moves.
    /// </summary>
    /// <param name="oldArea">The cells of the formula before the transpose.</param>
    /// <param name="newArea">The cells of the formula after the transpose.</param>
    /// <exception cref="InvalidOperationException">A table would have cells of a formula with more than one cell.</exception>
    internal void ThrowIfTableGetsArrayFormula(Area oldArea, Area newArea)
    {
        if (newArea.Width == 1 && newArea.Height == 1)
            return;

        foreach (var (table, oldTableArea, newTableArea) in _tables)
        {
            if (newArea.Intersects(newTableArea) && !oldArea.Intersects(oldTableArea))
                throw new InvalidOperationException($"The range {_range.SheetRange} can't be transposed, because table '{table.Name}' would have cells of the array formula or data table in {oldArea}.");
        }
    }

    /// <summary>
    /// Get the new area of a table or of the autofilter. A range that transposes itself gets the new range. A different range
    /// only follows the shifts.
    /// </summary>
    private Area? GetNewArea(XLRange range)
    {
        return ReferenceEquals(range, _range) ? _transposition.NewRange : _transposition.ShiftTable(range.SheetRange);
    }

    private Area GetNewAreaWithData(XLTable table)
    {
        var newArea = GetNewArea(table);
        var hadDataRow = table.Area.Height > (table.ShowHeaderRow ? 1 : 0) + (table.ShowTotalsRow ? 1 : 0);
        var hasTotalsRow = table.ShowTotalsRow && (ReferenceEquals(table, _range) || !_transposition.RemovesTotalsRowOf(table.Area));
        var otherRows = (table.ShowHeaderRow ? 1 : 0) + (hasTotalsRow ? 1 : 0);

        // A table can already be without a data row, for example after a load or a delete of its rows.
        if (newArea is not { } area || (area.Height <= otherRows && hadDataRow))
            throw new InvalidOperationException($"The range {_range.SheetRange} can't be transposed, because table '{table.Name}' would have no data row.");

        return area;
    }
}
