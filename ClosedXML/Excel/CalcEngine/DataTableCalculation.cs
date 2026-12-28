using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The calculation of a data table ("What-if analysis"). Each cell of the table has the result of a formula for different values
/// of one or two input cells. The input values are in the row above the table and in the column to the left of it. The formula of
/// a table with two inputs is in the corner. Else the formulas are in the row or in the column that does not have the values.
/// </summary>
internal static class DataTableCalculation
{
    /// <summary>
    /// Get the cells with the formulas and the input values.
    /// </summary>
    internal static List<SheetArea> GetPrecedents(string sheetName, XLCellFormula table)
    {
        var range = table.Range;
        var precedents = new List<SheetArea>();
        if (!HasHeaders(range))
            return precedents;

        var corner = new Point(range.TopRow - 1, range.LeftColumn - 1);
        precedents.Add(new SheetArea(sheetName, new Area(corner.Row, range.LeftColumn, corner.Row, range.RightColumn)));
        precedents.Add(new SheetArea(sheetName, new Area(range.TopRow, corner.Column, range.BottomRow, corner.Column)));
        if (table.Is2DDataTable)
            precedents.Add(new SheetArea(sheetName, new Area(corner)));

        return precedents;
    }

    /// <summary>
    /// Find the formulas that can have a different result for the input values, with their first cell.
    /// </summary>
    internal static Dictionary<XLCellFormula, SheetPoint> FindDependents(DependencyTree tree, string sheetName, XLCellFormula table)
    {
        // A formula with a random number has a different result for each set of input values.
        return tree.FindDependents(GetInputAreas(sheetName, table), CalculationSettings.RandomNumbers);
    }

    internal static List<SheetArea> GetInputAreas(string sheetName, XLCellFormula table)
    {
        var inputs = new List<SheetArea>(2);
        if (!table.Input1Deleted)
            inputs.Add(new SheetArea(sheetName, new Area(table.Input1)));

        if (table.Is2DDataTable && !table.Input2Deleted)
            inputs.Add(new SheetArea(sheetName, new Area(table.Input2)));

        return inputs;
    }

    /// <summary>
    /// Calculate the values of all cells of the table.
    /// </summary>
    /// <param name="engine">The engine that calculates the formulas.</param>
    /// <param name="culture">The culture of the calculation.</param>
    /// <param name="tree">The dependencies of the formulas of the workbook.</param>
    /// <param name="table">The formula of the table.</param>
    /// <param name="sheet">The sheet of the table.</param>
    /// <param name="recalculateSheetName">See <see cref="CalcContext.RecalculateSheetName"/>.</param>
    internal static XLCellValue[,] Calculate(XLCalcEngine engine, CultureInfo culture, DependencyTree tree, XLCellFormula table, XLWorksheet sheet, string? recalculateSheetName)
    {
        var range = table.Range;
        if (!HasHeaders(range))
            throw new InvalidOperationException($"The data table {range} has no cells for its formulas and input values.");

        var ctx = new CalcContext(engine, culture, sheet.Cell(range.TopRow, range.LeftColumn)) { RecalculateSheetName = recalculateSheetName };
        var values = ctx.AllocateArray<XLCellValue>(range.Height, range.Width);

        // The calculation of the formulas for the current values first finds a table that depends on itself.
        var above = ReadCells(range.LeftColumn, range.Width, i => new Point(range.TopRow - 1, i));
        var left = ReadCells(range.TopRow, range.Height, i => new Point(i, range.LeftColumn - 1));
        if (table.Is2DDataTable)
            ReadCell(new Point(range.TopRow - 1, range.LeftColumn - 1));

        if ((!table.Input1Deleted && IsPartOfArray(table.Input1)) || (table.Is2DDataTable && !table.Input2Deleted && IsPartOfArray(table.Input2)))
        {
            // Excel can't replace one cell of an array.
            for (var row = 0; row < range.Height; ++row)
            {
                for (var column = 0; column < range.Width; ++column)
                    values[row, column] = XLError.CellReference;
            }

            tree.SetSpillAreas(new SheetArea(sheet.Name, range), table, GetInputAreas(sheet.Name, table));
            return values;
        }

        var dependents = FindDependents(tree, sheet.Name, table);
        var dynamicDependents = dependents.Where(static x => x.Key.IsDynamic).ToArray();
        var order = new OrderedDictionary<XLCellFormula, SheetPoint>(ReferenceEqualityComparer.Instance);
        var spillAreas = new Dictionary<XLCellFormula, SheetArea>(ReferenceEqualityComparer.Instance);
        try
        {
            CalculateCells();
        }
        finally
        {
            // A change of a cell in these areas can also remove the cause of an exception.
            // A new array formula can also get an input cell.
            tree.SetSpillAreas(new SheetArea(sheet.Name, range), table, spillAreas.Values.Concat(GetInputAreas(sheet.Name, table)));
        }

        return values;

        void CalculateCells()
        {
            WhatIf? whatIf = null;
            for (var i = 0; i < range.Height * range.Width; ++i)
            {
                ctx.ThrowIfCancelled();

                // The cells with the same input values are one after the other.
                var isRowTable = !table.Is2DDataTable && table.IsRowDataTable;
                var row = isRowTable ? i % range.Height : i / range.Width;
                var column = isRowTable ? i / range.Height : i % range.Width;
                if (table.Is2DDataTable || (isRowTable ? row : column) == 0)
                    whatIf = new WhatIf(engine, culture, sheet.Workbook, table, recalculateSheetName, GetInputs(row, column), dependents, dynamicDependents, order, spillAreas);

                var formulaCell = new Point(
                    isRowTable ? range.TopRow + row : range.TopRow - 1,
                    isRowTable || table.Is2DDataTable ? range.LeftColumn - 1 : range.LeftColumn + column);
                values[row, column] = whatIf!.Calculate(sheet, formulaCell).ToCellValue();
            }
        }

        // Is the cell in the result of an array formula with more than one cell? The formula can be a dynamic array formula.
        bool IsPartOfArray(Point point)
        {
            var formulas = sheet.Internals.CellsCollection.FormulaSlice;
            var formula = formulas.Get(point) ?? formulas.Spills.GetOwner(point);
            if (formula is { IsDynamic: true, IsDirty: true })
                ReadCell(point);

            return formula switch
            {
                { IsDynamic: true } => formulas.Get(point) is null || formula.GetSpillRange(point) != new Area(point),
                { Type: FormulaType.Array } => formula.Range != new Area(point),
                _ => false,
            };
        }

        ScalarValue ReadCell(Point point) => ctx.GetCellValue(sheet, point.Row, point.Column);

        ScalarValue[] ReadCells(int first, int count, Func<int, Point> getPoint)
        {
            var cells = ctx.AllocateArray<ScalarValue>(count);
            for (var i = 0; i < count; ++i)
                cells[i] = ReadCell(getPoint(first + i));

            return cells;
        }

        // The first input of a table with two inputs has the values from the row above the table. A deleted input has no cell.
        Dictionary<SheetPoint, ScalarValue> GetInputs(int row, int column)
        {
            var result = new Dictionary<SheetPoint, ScalarValue>();
            if (!table.Input1Deleted)
                result[new SheetPoint(sheet.Name, table.Input1)] = table.Is2DDataTable || table.IsRowDataTable ? above[column] : left[row];

            if (table.Is2DDataTable && !table.Input2Deleted)
                result[new SheetPoint(sheet.Name, table.Input2)] = left[row];

            return result;
        }
    }

    private static bool HasHeaders(Area range) => range.TopRow > 1 && range.LeftColumn > 1;
}
