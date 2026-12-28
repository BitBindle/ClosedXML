using ClosedXML.Excel.CalcEngine.Exceptions;
using ClosedXML.Excel.Exceptions;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The values of the cells while a data table replaces the values of its input cells. The cells of the workbook do not change.
/// </summary>
internal sealed class WhatIf
{
    private readonly XLCalcEngine _engine;
    private readonly CultureInfo _culture;
    private readonly XLWorkbook _workbook;
    private readonly XLCellFormula _table;
    private readonly string? _recalculateSheetName;
    private readonly KeyValuePair<SheetPoint, ScalarValue>[] _inputs;

    /// <summary>
    /// The formulas that can have a different result, with their first cell.
    /// </summary>
    private readonly Dictionary<XLCellFormula, SheetPoint> _dependents;

    /// <summary>
    /// The dynamic array formulas of <see cref="_dependents"/>. Their spill range can have a different size.
    /// </summary>
    private readonly KeyValuePair<XLCellFormula, SheetPoint>[] _dynamicDependents;

    private readonly Dictionary<XLCellFormula, XLCellValue[,]> _results = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The formulas whose calculation is in progress. Each one needs the result of the next one. A formula is possibly not
    /// necessary, if the one before it only reads a cell that the spill range can have.
    /// </summary>
    private readonly Stack<(XLCellFormula Formula, bool IsPossiblyNecessary)> _formulas = new();

    private readonly HashSet<XLCellFormula> _calculatedFormulas = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The results that the calculation uses for the dynamic array formulas without a result. The value <c>null</c> means that
    /// the formula has no spill range.
    /// </summary>
    private readonly Dictionary<XLCellFormula, XLCellValue[,]?> _assumedResults = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The areas that a formula read while the result of the dynamic array formula was an assumption. Some formulas only need the
    /// cells that the spill range has in the area, and not their values.
    /// </summary>
    private readonly Dictionary<XLCellFormula, HashSet<(Area Area, bool ReadsValues)>> _assumedAreas = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The formula of the last exception, if the reader only needs to know its spill range.
    /// </summary>
    private XLCellFormula? _possibleSpill;

    /// <summary>
    /// The formulas in the order of their calculation. The objects for all input values of a table use the same collection.
    /// </summary>
    private readonly OrderedDictionary<XLCellFormula, SheetPoint> _order;

    /// <summary>
    /// The area that contains all spill ranges of a formula, also the ranges that a cell blocks. The objects for all input values
    /// of a table use the same collection.
    /// </summary>
    private readonly Dictionary<XLCellFormula, SheetArea> _spillAreas;

    private bool _isStarted;

    /// <summary>
    /// A formula whose spill range needs the same cells as a different spill range.
    /// </summary>
    private SheetPoint? _overlappingSpill;

    private int _passes;

    /// <param name="engine">The engine that calculates the formulas.</param>
    /// <param name="culture">The culture of the calculation.</param>
    /// <param name="workbook">The workbook of the data table.</param>
    /// <param name="table">The formula of the data table.</param>
    /// <param name="recalculateSheetName">See <see cref="CalcContext.RecalculateSheetName"/>.</param>
    /// <param name="inputs">The input cells with their values.</param>
    /// <param name="dependents">The formulas that the input cells can change, with their first cell.</param>
    /// <param name="dynamicDependents">The dynamic array formulas of the dependents.</param>
    /// <param name="order">The order of the calculation for the other input values of the table. The object adds its formulas.</param>
    /// <param name="spillAreas">The object adds the areas that the results of the dynamic array formulas need.</param>
    internal WhatIf(XLCalcEngine engine, CultureInfo culture, XLWorkbook workbook, XLCellFormula table, string? recalculateSheetName, Dictionary<SheetPoint, ScalarValue> inputs, Dictionary<XLCellFormula, SheetPoint> dependents, KeyValuePair<XLCellFormula, SheetPoint>[] dynamicDependents, OrderedDictionary<XLCellFormula, SheetPoint> order, Dictionary<XLCellFormula, SheetArea> spillAreas)
    {
        _engine = engine;
        _culture = culture;
        _workbook = workbook;
        _table = table;
        _recalculateSheetName = recalculateSheetName;
        _inputs = inputs.ToArray();
        _dependents = dependents;
        _dynamicDependents = dynamicDependents;
        _order = order;
        _spillAreas = spillAreas;
    }

    /// <summary>
    /// Calculate the value of a cell and of all cells that it needs.
    /// </summary>
    /// <exception cref="GettingDataException">The value of a cell that the inputs do not change needs a calculation.</exception>
    internal ScalarValue Calculate(XLWorksheet sheet, Point point)
    {
        var ctx = new CalcContext(_engine, _culture, sheet.Cell(point.Row, point.Column))
        {
            RecalculateSheetName = _recalculateSheetName,
            WhatIf = this
        };
        CalculateInKnownOrder();
        while (true)
        {
            try
            {
                var value = ctx.GetCellValue(sheet, point.Row, point.Column);
                if (!CheckAssumedResults())
                    continue;

                if (_overlappingSpill is { } spill)
                    throw new NotImplementedException($"The spill range of the formula in {spill} needs the same cells as a different spill range for an input value of a data table. This is not supported.");

                return value;
            }
            catch (GettingDataException ex) when (GetPendingFormula(ex.Point) is { } formula)
            {
                CalculateFormula(formula, ReferenceEquals(formula, _possibleSpill));
            }
        }
    }

    /// <summary>
    /// Calculate the formulas that the other input values needed. A chain of formulas then does not cause an exception for each
    /// formula. A formula in a branch of <c>IF</c> is possibly not necessary, so its exception has no effect here.
    /// </summary>
    private void CalculateInKnownOrder()
    {
        // The result of a dynamic array formula can be an assumption, and a formula that is not necessary must not cause one.
        if (_isStarted || _dynamicDependents.Length > 0)
            return;

        _isStarted = true;
        foreach (var (formula, firstCell) in _order)
        {
            try
            {
                _results.Add(formula, _engine.CalculateValues(formula, firstCell.Point, GetSheet(firstCell), _recalculateSheetName, this));
            }
            catch (Exception ex) when (ex is GettingDataException or NotImplementedException or InvalidOperationException or LimitExceededException)
            {
                // If the result is necessary, the next calculation throws the exception again.
            }
        }
    }

    /// <summary>
    /// Compare the assumed results with the results of the formulas. If a formula used a different value, the next pass
    /// calculates all formulas again with the new results.
    /// </summary>
    /// <returns><c>true</c>, if all formulas used the correct values.</returns>
    private bool CheckAssumedResults()
    {
        if (_assumedAreas.Count == 0)
            return true;

        // The calculation of a formula can use more assumed results.
        while (_assumedAreas.Keys.FirstOrDefault(x => !_results.ContainsKey(x)) is { } formula)
            CalculateFormula(formula, false);

        if (_assumedAreas.All(x => IsCorrect(x.Key, x.Value)))
        {
            _assumedAreas.Clear();
            return true;
        }

        // Each other formula can change the spill range of a formula, and also free or block its cells.
        if (++_passes > 2 * _dynamicDependents.Length + 10)
            throw new InvalidOperationException($"Formula in a cell {_dependents[_assumedAreas.First(x => !IsCorrect(x.Key, x.Value)).Key]} is part of a cycle.");

        foreach (var formula in _assumedAreas.Keys)
            _assumedResults[formula] = _results[formula];

        _assumedAreas.Clear();
        _results.Clear();
        _overlappingSpill = null;
        return false;

        bool IsCorrect(XLCellFormula formula, HashSet<(Area Area, bool ReadsValues)> reads)
        {
            var origin = _dependents[formula].Point;
            var assumed = _assumedResults.GetValueOrDefault(formula);
            var result = _results[formula];
            foreach (var (area, readsValues) in reads)
            {
                // A random number is different in each pass, so compare only the cells that a formula used.
                var assumedPart = assumed is null ? null : GetArea(origin, assumed).Intersect(area);
                var part = GetArea(origin, result).Intersect(area);
                if (part != assumedPart)
                    return false;

                if (readsValues && part is { } cells && !cells.All(x => GetItem(assumed!, x).Equals(GetItem(result, x))))
                    return false;
            }

            return true;

            XLCellValue GetItem(XLCellValue[,] values, Point point) => values[point.Row - origin.Row, point.Column - origin.Column];
        }
    }

    /// <summary>
    /// Get the value of a cell that the inputs can change.
    /// </summary>
    /// <remarks>
    /// An input value replaces the value of one cell. A spill range can get this cell for an input value. Then the other cells of the
    /// range keep their values.
    /// </remarks>
    /// <returns><c>false</c>, if the cell has the same value as in the workbook.</returns>
    /// <exception cref="GettingDataException">The formula of the cell needs a calculation first.</exception>
    internal bool TryGetValue(XLWorksheet sheet, Point point, out ScalarValue value)
    {
        // A formula can read many cells, and a table has at most two inputs. So a loop is faster than a hash code.
        foreach (var (input, inputValue) in _inputs)
        {
            if (input.Point == point && IsInSheet(input, sheet))
            {
                value = inputValue;
                return true;
            }
        }

        var formulas = sheet.Internals.CellsCollection.FormulaSlice;
        var formula = formulas.Get(point);
        if (formula is null)
        {
            if (TryGetSpillValue(sheet, point, out value))
                return true;

            formula = formulas.GetOwner(point);
        }

        if (formula is null || !_dependents.TryGetValue(formula, out var firstCell))
        {
            value = default;
            return false;
        }

        if (ReferenceEquals(formula, _table))
            throw new InvalidOperationException($"Data table in {firstCell} is part of a cycle for an input value.");

        if (formula.Type == FormulaType.DataTable)
            throw new NotImplementedException("A data table that uses the results of a different data table is not supported.");

        value = GetValue(GetResult(formula, firstCell), firstCell.Point, point);
        return true;
    }

    /// <summary>
    /// Get the spill range of a dynamic array formula.
    /// </summary>
    internal Area GetSpillRange(XLCellFormula formula, Point point)
    {
        return _dependents.TryGetValue(formula, out var firstCell)
            ? GetArea(firstCell.Point, GetResult(formula, firstCell))
            : formula.GetSpillRange(point);
    }

    /// <inheritdoc cref="CalcContext.GetLastUsedRow"/>
    internal int GetLastRow(XLWorksheet sheet, Area area)
    {
        var lastRow = 0;
        foreach (var (input, _) in _inputs)
        {
            if (IsInSheet(input, sheet) && area.Contains(input.Point))
                lastRow = Math.Max(lastRow, input.Point.Row);
        }

        // A calculation can call the method for each cell of a range, so it only allocates for a dynamic array formula.
        if (_dynamicDependents.Length > 0)
        {
            foreach (var (_, firstCell, result) in GetSpills(sheet, area))
                lastRow = Math.Max(lastRow, GetArea(firstCell, result).Intersect(area)?.BottomRow ?? 0);
        }

        return lastRow;
    }

    /// <inheritdoc cref="CalcContext.GetLastUsedColumn"/>
    internal int GetLastColumn(XLWorksheet sheet, Area area)
    {
        var lastColumn = 0;
        foreach (var (input, _) in _inputs)
        {
            if (IsInSheet(input, sheet) && area.Contains(input.Point))
                lastColumn = Math.Max(lastColumn, input.Point.Column);
        }

        if (_dynamicDependents.Length > 0)
        {
            foreach (var (_, firstCell, result) in GetSpills(sheet, area))
                lastColumn = Math.Max(lastColumn, GetArea(firstCell, result).Intersect(area)?.RightColumn ?? 0);
        }

        return lastColumn;
    }

    /// <summary>
    /// Get the dynamic array formula whose spill range has the cell for the input values.
    /// </summary>
    internal XLCellFormula? GetSpillOwner(XLWorksheet sheet, Point point)
    {
        if (_dynamicDependents.Length > 0)
        {
            foreach (var (formula, firstCell, result) in GetSpills(sheet, new Area(point)))
            {
                if (GetArea(firstCell, result).Contains(point))
                    return formula;
            }
        }

        return null;
    }

    /// <inheritdoc cref="SpillTracker.IsBlocked"/>
    /// <param name="sheet">The sheet of the formula.</param>
    /// <param name="origin">The cell of the formula.</param>
    /// <param name="formula">The formula.</param>
    /// <param name="area">The area that the result of the formula needs.</param>
    internal bool IsBlocked(XLWorksheet sheet, Point origin, XLCellFormula formula, Area area)
    {
        // All spill ranges of a formula start in the same cell.
        var neededArea = _spillAreas.TryGetValue(formula, out var otherArea) ? otherArea.Area.Range(area) : area;
        _spillAreas[formula] = new SheetArea(sheet.Name, neededArea);

        var spills = sheet.Internals.CellsCollection.FormulaSlice.Spills;
        if (spills.IsBlocked(origin, formula, area, _dependents))
            return true;

        // Each spill range can have a different size for the input values, so the range in the workbook is not enough.
        foreach (var (other, firstCell, result) in GetSpills(sheet, area, exceptFormula: formula))
        {
            if (GetArea(firstCell, result).Intersect(area) is not { } overlap)
                continue;

            // The spill range that has the cells in the workbook keeps them.
            var hasCells = overlap.Any(point => ReferenceEquals(spills.GetOwner(point), formula));
            var otherHasCells = overlap.Any(point => ReferenceEquals(spills.GetOwner(point), other));
            if (hasCells && !otherHasCells)
                continue;

            // In Excel, the order of the calculation selects the formula that gets the cells.
            if (hasCells == otherHasCells)
                _overlappingSpill = new SheetPoint(sheet.Name, origin);

            return true;
        }

        return false;
    }

    /// <summary>
    /// Get the parts of the area that have an input cell or a spill range that can have a different size. The cells of a part can
    /// have a value only because of the inputs.
    /// </summary>
    internal IEnumerable<Area> GetAreas(XLWorksheet sheet, Area area)
    {
        foreach (var (input, _) in _inputs)
        {
            if (IsInSheet(input, sheet) && area.Contains(input.Point))
                yield return new Area(input.Point);
        }

        foreach (var (_, firstCell, result) in GetSpills(sheet, area))
        {
            if (GetArea(firstCell, result).Intersect(area) is { } part)
                yield return part;
        }
    }

    /// <summary>
    /// Get the results of the dynamic array formulas that can have a cell in the area.
    /// </summary>
    /// <param name="sheet">The sheet of the area.</param>
    /// <param name="area">The area.</param>
    /// <param name="readsValues"><c>false</c>, if the caller only uses the cells that the spill ranges have in the area.</param>
    /// <param name="exceptFormula">A formula that the method does not return.</param>
    private IEnumerable<(XLCellFormula Formula, Point FirstCell, XLCellValue[,] Result)> GetSpills(XLWorksheet sheet, Area area, bool readsValues = false, XLCellFormula? exceptFormula = null)
    {
        foreach (var (formula, firstCell) in _dynamicDependents)
        {
            if (ReferenceEquals(formula, exceptFormula))
                continue;

            // A spill range starts at the formula, so the formula does not change the cells above it and to the left of it.
            var origin = firstCell.Point;
            if (!IsInSheet(firstCell, sheet) || area.BottomRow < origin.Row || area.RightColumn < origin.Column)
                continue;

            if (!_results.TryGetValue(formula, out var result))
            {
                // A formula that is in calculation can read the cells around it.
                if (!_calculatedFormulas.Contains(formula) && !_assumedResults.ContainsKey(formula))
                {
                    _possibleSpill = formula;
                    throw new GettingDataException(firstCell);
                }

                if (!_assumedAreas.TryGetValue(formula, out var reads))
                    _assumedAreas.Add(formula, reads = []);

                reads.Add((area, readsValues));
                result = _assumedResults.GetValueOrDefault(formula);
            }

            if (result is not null)
                yield return (formula, origin, result);
        }
    }

    private bool TryGetSpillValue(XLWorksheet sheet, Point point, out ScalarValue value)
    {
        value = ScalarValue.Blank;
        if (_dynamicDependents.Length == 0)
            return false;

        foreach (var (_, origin, result) in GetSpills(sheet, new Area(point), readsValues: true))
        {
            if (GetArea(origin, result).Contains(point))
            {
                value = GetValue(result, origin, point);
                return true;
            }
        }

        // The spill range can be smaller than in the workbook.
        return sheet.Internals.CellsCollection.FormulaSlice.Spills.GetOwner(point) is { } owner && _dependents.ContainsKey(owner);
    }

    private XLCellValue[,] GetResult(XLCellFormula formula, SheetPoint firstCell)
    {
        if (_results.TryGetValue(formula, out var result))
            return result;

        _possibleSpill = null;
        throw new GettingDataException(firstCell);
    }

    private ScalarValue GetValue(XLCellValue[,] result, Point origin, Point point)
    {
        return ScalarValue.From(result[point.Row - origin.Row, point.Column - origin.Column], _workbook.Use1904DateSystem);
    }

    private static Area GetArea(Point origin, XLCellValue[,] result)
    {
        return new Area(origin.Row, origin.Column, origin.Row + result.GetLength(0) - 1, origin.Column + result.GetLength(1) - 1);
    }

    // The values of a different workbook have the same type, and a sheet of that workbook can have the same name.
    private bool IsInSheet(SheetPoint point, XLWorksheet sheet)
    {
        return ReferenceEquals(sheet.Workbook, _workbook) && XLHelper.SheetComparer.Equals(point.SheetName, sheet.Name);
    }

    /// <summary>
    /// Get the formula of the cell, if this object calculates its result.
    /// </summary>
    private XLCellFormula? GetPendingFormula(SheetPoint point)
    {
        var formula = GetSheet(point).Internals.CellsCollection.FormulaSlice.Get(point.Point);
        return formula is not null && formula.Type != FormulaType.DataTable && _dependents.ContainsKey(formula) && !_results.ContainsKey(formula)
            ? formula
            : null;
    }

    private XLWorksheet GetSheet(SheetPoint point) => (XLWorksheet)_workbook.WorksheetsInternal.Worksheet(point.SheetName);

    /// <summary>
    /// Calculate a formula and the formulas that it needs. The method is not recursive, because a chain of formulas can be long.
    /// </summary>
    private void CalculateFormula(XLCellFormula formula, bool isPossiblyNecessary)
    {
        Start(formula, isPossiblyNecessary);
        while (_formulas.TryPeek(out var item))
        {
            var current = item.Formula;
            try
            {
                var firstCell = _dependents[current];
                _results.Add(current, _engine.CalculateValues(current, firstCell.Point, GetSheet(firstCell), _recalculateSheetName, this));
                _calculatedFormulas.Remove(_formulas.Pop().Formula);
                _order.TryAdd(current, firstCell);
            }
            catch (GettingDataException ex) when (GetPendingFormula(ex.Point) is { } needed)
            {
                Start(needed, ReferenceEquals(needed, _possibleSpill));
            }
        }

        void Start(XLCellFormula started, bool isPossible)
        {
            if (_calculatedFormulas.Add(started))
                _formulas.Push((started, isPossible));
            else if (!TryAssumeResult(started))
                throw new InvalidOperationException($"Formula in a cell {_dependents[started]} is part of a cycle.");
        }
    }

    /// <summary>
    /// A formula needs a different formula that waits for it. If one of the formulas between them is possibly not necessary,
    /// stop its calculation. The formula before it then uses an assumed result.
    /// </summary>
    private bool TryAssumeResult(XLCellFormula waiting)
    {
        if (!_formulas.TakeWhile(x => !ReferenceEquals(x.Formula, waiting)).Any(static x => x.IsPossiblyNecessary))
            return false;

        while (true)
        {
            var (formula, isPossiblyNecessary) = _formulas.Pop();
            _calculatedFormulas.Remove(formula);
            if (isPossiblyNecessary)
            {
                _assumedResults.TryAdd(formula, null);
                return true;
            }
        }
    }
}
