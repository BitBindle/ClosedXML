using ClosedXML.Excel.CalcEngine.Exceptions;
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
    /// The areas that a formula read while the result of the dynamic array formula was an assumption.
    /// </summary>
    private readonly Dictionary<XLCellFormula, HashSet<Area>> _assumedAreas = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The formula of the last exception, if the reader only needs to know its spill range.
    /// </summary>
    private XLCellFormula? _possibleSpill;

    private int _passes;

    /// <param name="engine">The engine that calculates the formulas.</param>
    /// <param name="culture">The culture of the calculation.</param>
    /// <param name="workbook">The workbook of the data table.</param>
    /// <param name="recalculateSheetName">See <see cref="CalcContext.RecalculateSheetName"/>.</param>
    /// <param name="inputs">The input cells with their values.</param>
    /// <param name="dependents">The formulas that the input cells can change, with their first cell.</param>
    /// <param name="dynamicDependents">The dynamic array formulas of the dependents.</param>
    internal WhatIf(XLCalcEngine engine, CultureInfo culture, XLWorkbook workbook, string? recalculateSheetName, Dictionary<SheetPoint, ScalarValue> inputs, Dictionary<XLCellFormula, SheetPoint> dependents, KeyValuePair<XLCellFormula, SheetPoint>[] dynamicDependents)
    {
        _engine = engine;
        _culture = culture;
        _workbook = workbook;
        _recalculateSheetName = recalculateSheetName;
        _inputs = inputs.ToArray();
        _dependents = dependents;
        _dynamicDependents = dynamicDependents;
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
        while (true)
        {
            try
            {
                var value = ctx.GetCellValue(sheet, point.Row, point.Column);
                if (CheckAssumedResults())
                    return value;
            }
            catch (GettingDataException ex) when (GetPendingFormula(ex.Point) is { } formula)
            {
                CalculateFormula(formula, ReferenceEquals(formula, _possibleSpill));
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
        return false;

        bool IsCorrect(XLCellFormula formula, HashSet<Area> areas)
        {
            var origin = _dependents[formula].Point;
            var assumed = _assumedResults.GetValueOrDefault(formula);
            var result = _results[formula];
            if (assumed is not null && assumed.GetLength(0) == result.GetLength(0) && assumed.GetLength(1) == result.GetLength(1) &&
                assumed.Cast<XLCellValue>().SequenceEqual(result.Cast<XLCellValue>()))
                return true;

            return !areas.Any(area => IsInResult(area, assumed) || IsInResult(area, result));

            bool IsInResult(Area area, XLCellValue[,]? values) => values is not null && GetArea(origin, values).Intersects(area);
        }
    }

    /// <summary>
    /// Get the value of a cell that the inputs can change.
    /// </summary>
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
    internal int GetLastRow(XLWorksheet sheet) => GetAreas(sheet, Area.Full).Select(static x => x.BottomRow).DefaultIfEmpty().Max();

    /// <inheritdoc cref="CalcContext.GetLastUsedColumn"/>
    internal int GetLastColumn(XLWorksheet sheet) => GetAreas(sheet, Area.Full).Select(static x => x.RightColumn).DefaultIfEmpty().Max();

    /// <summary>
    /// Get the cells of the area that can have a value only because of the inputs. The order is from left to right, then from top
    /// to bottom.
    /// </summary>
    internal IEnumerator<Point> GetPoints(XLWorksheet sheet, Area area)
    {
        return GetAreas(sheet, area)
            .SelectMany(static x => x)
            .Distinct()
            .Order()
            .GetEnumerator();
    }

    /// <summary>
    /// Get the parts of the area that have an input cell or a spill range that can have a different size.
    /// </summary>
    private IEnumerable<Area> GetAreas(XLWorksheet sheet, Area area)
    {
        foreach (var (input, _) in _inputs)
        {
            if (IsInSheet(input, sheet) && area.Contains(input.Point))
                yield return new Area(input.Point);
        }

        foreach (var (firstCell, result) in GetSpills(sheet, area))
        {
            if (GetArea(firstCell, result).Intersect(area) is { } part)
                yield return part;
        }
    }

    /// <summary>
    /// Get the results of the dynamic array formulas that can have a cell in the area.
    /// </summary>
    private IEnumerable<(Point FirstCell, XLCellValue[,] Result)> GetSpills(XLWorksheet sheet, Area area)
    {
        foreach (var (formula, firstCell) in _dynamicDependents)
        {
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

                if (!_assumedAreas.TryGetValue(formula, out var areas))
                    _assumedAreas.Add(formula, areas = []);

                areas.Add(area);
                result = _assumedResults.GetValueOrDefault(formula);
            }

            if (result is not null)
                yield return (origin, result);
        }
    }

    private bool TryGetSpillValue(XLWorksheet sheet, Point point, out ScalarValue value)
    {
        value = ScalarValue.Blank;
        if (_dynamicDependents.Length == 0)
            return false;

        foreach (var (origin, result) in GetSpills(sheet, new Area(point)))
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

    private static bool IsInSheet(SheetPoint point, XLWorksheet sheet) => XLHelper.SheetComparer.Equals(point.SheetName, sheet.Name);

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
