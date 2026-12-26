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
    /// The formulas whose calculation is in progress. Each one needs the result of the next one.
    /// </summary>
    private readonly Stack<XLCellFormula> _formulas = new();

    private readonly HashSet<XLCellFormula> _calculatedFormulas = new(ReferenceEqualityComparer.Instance);

    /// <param name="engine">The engine that calculates the formulas.</param>
    /// <param name="culture">The culture of the calculation.</param>
    /// <param name="workbook">The workbook of the data table.</param>
    /// <param name="recalculateSheetName">See <see cref="CalcContext.RecalculateSheetName"/>.</param>
    /// <param name="inputs">The input cells with their values.</param>
    /// <param name="dependents">The formulas that the input cells can change, with their first cell.</param>
    internal WhatIf(XLCalcEngine engine, CultureInfo culture, XLWorkbook workbook, string? recalculateSheetName, Dictionary<SheetPoint, ScalarValue> inputs, Dictionary<XLCellFormula, SheetPoint> dependents)
    {
        _engine = engine;
        _culture = culture;
        _workbook = workbook;
        _recalculateSheetName = recalculateSheetName;
        _inputs = inputs.ToArray();
        _dependents = dependents;
        _dynamicDependents = dependents.Where(static x => x.Key.IsDynamic).ToArray();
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
                return ctx.GetCellValue(sheet, point.Row, point.Column);
            }
            catch (GettingDataException ex) when (GetPendingFormula(ex.Point) is { } formula)
            {
                CalculateFormula(formula);
            }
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
    internal int GetLastRow(XLWorksheet sheet) => GetAreas(sheet).Select(static x => x.BottomRow).DefaultIfEmpty().Max();

    /// <inheritdoc cref="CalcContext.GetLastUsedColumn"/>
    internal int GetLastColumn(XLWorksheet sheet) => GetAreas(sheet).Select(static x => x.RightColumn).DefaultIfEmpty().Max();

    /// <summary>
    /// Get the cells of the area that can have a value only because of the inputs. The order is from left to right, then from top
    /// to bottom.
    /// </summary>
    internal IEnumerator<Point> GetPoints(XLWorksheet sheet, Area area)
    {
        return GetAreas(sheet)
            .SelectMany(static x => x)
            .Where(point => area.Contains(point))
            .Distinct()
            .Order()
            .GetEnumerator();
    }

    /// <summary>
    /// Get the areas of the input cells and of the spill ranges that can have a different size.
    /// </summary>
    private IEnumerable<Area> GetAreas(XLWorksheet sheet)
    {
        foreach (var (input, _) in _inputs)
        {
            if (IsInSheet(input, sheet))
                yield return new Area(input.Point);
        }

        foreach (var (formula, firstCell) in _dynamicDependents)
        {
            // A formula that is in calculation can read the cells around it.
            if (IsInSheet(firstCell, sheet) && !_calculatedFormulas.Contains(formula))
                yield return GetArea(firstCell.Point, GetResult(formula, firstCell));
        }
    }

    private bool TryGetSpillValue(XLWorksheet sheet, Point point, out ScalarValue value)
    {
        foreach (var (formula, firstCell) in _dynamicDependents)
        {
            // A spill range starts at the formula, so the formula does not change the cells above it and to the left of it.
            var origin = firstCell.Point;
            if (!IsInSheet(firstCell, sheet) || point.Row < origin.Row || point.Column < origin.Column || _calculatedFormulas.Contains(formula))
                continue;

            var result = GetResult(formula, firstCell);
            if (GetArea(origin, result).Contains(point))
            {
                value = GetValue(result, origin, point);
                return true;
            }
        }

        // The spill range can be smaller than in the workbook.
        value = ScalarValue.Blank;
        return sheet.Internals.CellsCollection.FormulaSlice.Spills.GetOwner(point) is { } owner && _results.ContainsKey(owner);
    }

    private XLCellValue[,] GetResult(XLCellFormula formula, SheetPoint firstCell)
    {
        return _results.TryGetValue(formula, out var result) ? result : throw new GettingDataException(firstCell);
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
    private void CalculateFormula(XLCellFormula formula)
    {
        Start(formula);
        while (_formulas.TryPeek(out var current))
        {
            try
            {
                var firstCell = _dependents[current];
                _results.Add(current, _engine.CalculateValues(current, firstCell.Point, GetSheet(firstCell), _recalculateSheetName, this));
                _calculatedFormulas.Remove(_formulas.Pop());
            }
            catch (GettingDataException ex) when (GetPendingFormula(ex.Point) is { } needed)
            {
                Start(needed);
            }
        }

        void Start(XLCellFormula started)
        {
            if (!_calculatedFormulas.Add(started))
                throw new InvalidOperationException($"Formula in a cell {_dependents[started]} is part of a cycle.");

            _formulas.Push(started);
        }
    }
}
