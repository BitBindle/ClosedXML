using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine;

namespace ClosedXML.Excel;

/// <summary>
/// Tracks the spill ranges of the dynamic array formulas of a sheet.
/// </summary>
/// <remarks>
/// The value slice keeps the values of a spill range, as Excel does in a file. The tracker knows the formula that
/// owns each cell of a spill range, except the first cell, because that cell has the formula. A change of the
/// content of a spill cell removes the whole spill and marks the formula as dirty. The next calculation then puts
/// the result in the cells again, or it finds that a cell blocks the spill.
/// </remarks>
internal sealed class SpillTracker
{
    /// <summary>
    /// The largest number of cells in a spill range. It is 16 full columns. A small formula can give an array with
    /// many more elements than the memory can hold.
    /// </summary>
    internal const int MaxCells = 16 * XLHelper.MaxRowNumber;

    private readonly XLWorksheet _sheet;
    private readonly XLCalcEngine _engine;

    /// <summary>
    /// The dynamic array formulas of the sheet.
    /// </summary>
    private readonly HashSet<XLCellFormula> _formulas = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The formula of each spill cell, without the first cell of the spill range.
    /// </summary>
    private readonly Slice<XLCellFormula?> _owners = new();

    internal SpillTracker(XLWorksheet sheet, XLCalcEngine engine)
    {
        _sheet = sheet;
        _engine = engine;
    }

    /// <summary>
    /// The number of dynamic array formulas in the sheet.
    /// </summary>
    internal int Count => _formulas.Count;

    /// <summary>
    /// The last row with a spill cell, or 0. A spill cell of a formula that is not calculated can have no value.
    /// </summary>
    internal int MaxRow => _owners.MaxRow;

    /// <summary>
    /// The last column with a spill cell, or 0.
    /// </summary>
    internal int MaxColumn => _owners.MaxColumn;

    /// <summary>
    /// Does the sheet have a dynamic array formula that is not calculated?
    /// </summary>
    internal bool HasDirtyFormula
    {
        get
        {
            foreach (var formula in _formulas)
            {
                if (formula.IsDirty)
                    return true;
            }

            return false;
        }
    }

    /// <summary>
    /// Get the formula that owns a spill cell.
    /// </summary>
    /// <returns>The formula, or null when the cell is not a spill cell. The cell of the formula is not a spill cell.</returns>
    internal XLCellFormula? GetOwner(Point point)
    {
        return _formulas.Count == 0 ? null : _owners[point];
    }

    /// <summary>
    /// Can the calculation of a dynamic array formula change the value of a cell without a formula?
    /// </summary>
    internal bool NeedsCalculation(Point point, bool isBlank)
    {
        if (_formulas.Count == 0)
            return false;

        if (_owners[point] is { } owner)
            return owner.IsDirty || _engine.HasPendingChanges;

        // A value of a cell blocks a spill, so only a blank cell can get a value.
        return isBlank && !_engine.SpillsAreCurrent;
    }

    /// <summary>
    /// Call before a formula is put in a cell or is removed from it.
    /// </summary>
    internal void OnFormulaChanging(Point point, XLCellFormula? original, XLCellFormula? replacement)
    {
        if (original is { IsDynamic: true })
        {
            Retract(original);
            _formulas.Remove(original);
        }

        if (replacement is null)
            return;

        ReleaseCell(point);
        if (replacement.IsDynamic)
        {
            replacement.Range = new Area(point);
            _formulas.Add(replacement);
        }
    }

    /// <summary>
    /// Call before a clear of the formulas of an area.
    /// </summary>
    internal void RemoveFormulas(FormulaSlice formulas, Area area)
    {
        if (_formulas.Count == 0)
            return;

        using var enumerator = formulas.GetForwardEnumerator(area);
        while (enumerator.MoveNext())
        {
            if (enumerator.Current is { IsDynamic: true } formula)
                _formulas.Remove(formula);
        }
    }

    /// <summary>
    /// Find the dynamic array formulas again after a change of the cells that doesn't go through
    /// <see cref="OnFormulaChanging"/>.
    /// </summary>
    internal void Refresh(FormulaSlice formulas)
    {
        if (_formulas.Count == 0)
            return;

        _formulas.Clear();
        using var enumerator = formulas.GetForwardEnumerator(Area.Full);
        while (enumerator.MoveNext())
        {
            if (enumerator.Current is { IsDynamic: true } formula)
                _formulas.Add(formula);
        }
    }

    /// <summary>
    /// Call before the content of a cell changes. If it is a spill cell, remove the spill.
    /// </summary>
    internal void ReleaseCell(Point point)
    {
        if (GetOwner(point) is { } owner)
            Retract(owner);
    }

    /// <summary>
    /// Remove the spills that have a cell in the area. The formulas of the spills become dirty.
    /// </summary>
    internal void RetractAll(Area area)
    {
        if (_formulas.Count == 0)
            return;

        foreach (var formula in _formulas)
        {
            if (HasSpill(formula) && formula.Range.Intersects(area))
                Retract(formula);
        }
    }

    /// <summary>
    /// Get the spill cells of the source that become blank if the cells of the target change. If the formula of the
    /// spill is also in the source, its copy has its own values, so the method does not return the cells.
    /// </summary>
    internal List<Point> GetCellsRemovedByChange(Area source, Area target)
    {
        var points = new List<Point>();
        foreach (var formula in _formulas)
        {
            if (!HasSpill(formula) || !formula.Range.Intersects(target) || source.Contains(formula.Range.FirstPoint) ||
                formula.Range.Intersect(source) is not { } cells)
                continue;

            using var owners = new Slice<XLCellFormula?>.Enumerator(_owners, cells);
            while (owners.MoveNext())
            {
                if (ReferenceEquals(owners.Current, formula))
                    points.Add(owners.Point);
            }
        }

        return points;
    }

    /// <summary>
    /// Mark the formulas whose spill range has a cell in the area as dirty, also the formulas that could not
    /// spill. Call it when a merged range or a table changes.
    /// </summary>
    internal void Invalidate(Area area)
    {
        foreach (var formula in _formulas)
        {
            if (HasSpill(formula) && formula.Range.Intersects(area) && !formula.IsDirty)
            {
                formula.IsDirty = true;
                _engine.MarkDirty(_sheet, formula.Range);
            }
        }

        _engine.MarkSpillsDirty(_sheet, area);
    }

    /// <summary>
    /// Does something other than the formula use a cell of the area? The cell of the formula is not checked.
    /// </summary>
    /// <param name="origin">The cell of the formula.</param>
    /// <param name="formula">The formula.</param>
    /// <param name="area">The area that the result of the formula needs.</param>
    /// <param name="ignoredFormulas">The formulas whose spill ranges have no effect, or <c>null</c>.</param>
    internal bool IsBlocked(Point origin, XLCellFormula formula, Area area, IReadOnlyDictionary<XLCellFormula, SheetPoint>? ignoredFormulas = null)
    {
        using (var owners = new Slice<XLCellFormula?>.Enumerator(_owners, area))
        {
            while (owners.MoveNext())
            {
                if (owners.Current is { } owner && !CanUse(owner))
                    return true;
            }
        }

        var cells = _sheet.Internals.CellsCollection;
        var used = cells.ForValuesAndFormulas(area);
        while (used.MoveNext())
        {
            var point = used.Current;
            if (point == origin || (_owners[point] is { } owner && CanUse(owner)))
                continue;

            if (cells.FormulaSlice.Get(point) is not null || !cells.ValueSlice.GetCellValue(point).IsBlank)
                return true;
        }

        if (_sheet.Internals.MergedRanges.GetIntersectedRanges(XLRangeAddress.FromSheetRange(_sheet, area)).Any())
            return true;

        foreach (var table in _sheet.Tables)
        {
            if (table.RangeAddress.IsValid && table.Area.Intersects(area))
                return true;
        }

        // Only the first cell of a data table has the formula, and the other cells can be blank.
        foreach (var dataTable in cells.FormulaSlice.GetDataTables())
        {
            if (dataTable.Range.Intersects(area))
                return true;
        }

        return false;

        bool CanUse(XLCellFormula owner) => ReferenceEquals(owner, formula) || ignoredFormulas?.ContainsKey(owner) == true;
    }

    /// <summary>
    /// Put the values of a formula in the cells and remove the values of the old spill range that are outside
    /// the new one.
    /// </summary>
    /// <param name="origin">The cell of the formula.</param>
    /// <param name="formula">The formula.</param>
    /// <param name="values">The values. The size of the array is the size of the new spill range.</param>
    /// <returns>The old spill range.</returns>
    internal Area SetValues(Point origin, XLCellFormula formula, XLCellValue[,] values)
    {
        var oldRange = formula.GetSpillRange(origin);
        var newRange = new Area(origin.Row, origin.Column, origin.Row + values.GetLength(0) - 1, origin.Column + values.GetLength(1) - 1);
        ClearSpillCells(formula, oldRange, newRange);

        var cells = _sheet.Internals.CellsCollection;
        foreach (var point in newRange)
        {
            if (point != origin && !ReferenceEquals(_owners[point], formula))
                Own(point, formula);

            cells.ValueSlice.SetCellValue(point, values[point.Row - origin.Row, point.Column - origin.Column]);
            ClearValueMetadata(point);
        }

        formula.Range = newRange;
        return oldRange;
    }

    /// <summary>
    /// Set the spill range of a loaded formula. The cells already have the values.
    /// </summary>
    internal void SetLoadedRange(Point origin, XLCellFormula formula, Area range)
    {
        var cellCount = (long)range.Width * range.Height;
        if (range.FirstPoint != origin || cellCount > MaxCells || !TryGetSpillCells(out var spillCells))
        {
            // The calculation finds the correct range.
            formula.IsDirty = true;
            return;
        }

        // Excel writes a value for each cell of the range. If a value is missing, remove the other ones, because they
        // would block the spill. The range then changes at the calculation, so the dependents become dirty.
        if (spillCells.Count < cellCount - 1)
        {
            foreach (var point in spillCells)
                ClearCell(point);

            formula.IsDirty = true;
            return;
        }

        foreach (var point in spillCells)
            Own(point, formula);

        formula.Range = range;

        // The range of a file can be much larger than the number of its cells. So use only the cells with a value.
        bool TryGetSpillCells(out List<Point> spillCells)
        {
            spillCells = new List<Point>();
            var cells = _sheet.Internals.CellsCollection;
            var used = cells.ForValuesAndFormulas(range);
            while (used.MoveNext())
            {
                var point = used.Current;
                if (point == origin)
                    continue;

                if (cells.FormulaSlice.Get(point) is not null || _owners[point] is not null)
                    return false;

                if (!cells.ValueSlice.GetCellValue(point).IsBlank)
                    spillCells.Add(point);
            }

            return true;
        }
    }

    private static bool HasSpill(XLCellFormula formula) => formula.Range.Width > 1 || formula.Range.Height > 1;

    /// <summary>
    /// Remove the values of a spill, but keep the value of the formula cell. The formula becomes dirty.
    /// </summary>
    private void Retract(XLCellFormula formula)
    {
        formula.IsDirty = true;
        _engine.OnContentChanged();
        if (!HasSpill(formula))
            return;

        var range = formula.Range;
        formula.Range = new Area(range.FirstPoint);
        ClearSpillCells(formula, range, formula.Range);
        _engine.MarkDirty(_sheet, range);
    }

    private void Own(Point point, XLCellFormula formula)
    {
        _owners.Set(point, formula);

        // The sheet part keeps the text result of a formula, not the shared string table.
        _sheet.Internals.CellsCollection.ValueSlice.SetShareString(point, false);
    }

    /// <summary>
    /// Clear the spill cells of a formula, except the cells in the kept range.
    /// </summary>
    private void ClearSpillCells(XLCellFormula formula, Area range, Area keptRange)
    {
        // Most calculations don't change the size.
        if (range == keptRange)
            return;

        // A range from a file can have many more cells than spill cells.
        var points = new List<Point>();
        using (var owners = new Slice<XLCellFormula?>.Enumerator(_owners, range))
        {
            while (owners.MoveNext())
            {
                if (ReferenceEquals(owners.Current, formula) && !keptRange.Contains(owners.Point))
                    points.Add(owners.Point);
            }
        }

        foreach (var point in points)
            ClearCell(point);
    }

    private void ClearCell(Point point)
    {
        _owners.Set(point, null);
        var valueSlice = _sheet.Internals.CellsCollection.ValueSlice;
        valueSlice.SetCellValue(point, Blank.Value);
        valueSlice.SetShareString(point, true);
        ClearValueMetadata(point);
    }

    /// <summary>
    /// The value metadata belong to the old value, e.g. the reason of an error.
    /// </summary>
    private void ClearValueMetadata(Point point)
    {
        var miscSlice = _sheet.Internals.CellsCollection.MiscSlice;
        ref readonly var original = ref miscSlice[point];
        if (original.ValueMetaIndex is null)
            return;

        var modified = original;
        modified.ValueMetaIndex = null;
        miscSlice.Set(point, in modified);
    }
}
