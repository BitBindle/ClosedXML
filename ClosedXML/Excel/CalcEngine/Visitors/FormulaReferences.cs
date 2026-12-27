using ClosedXML.Parser;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A collection of all references in the book (not others) found in a formula.
/// Created by <see cref="CollectRefsFactory"/>.
/// </summary>
internal class FormulaReferences
{
    private readonly string _formula;

    private FormulaReferences(string formula)
    {
        _formula = formula;
    }

    /// <summary>
    /// Is there a <c>#REF!</c> anywhere in the formula?
    /// </summary>
    internal bool ContainsRefError { get; set; }

    /// <summary>
    /// Areas without a sheet found in the formula.
    /// </summary>
    internal HashSet<XLReference> References { get; } = new();

    /// <summary>
    /// Areas with a sheet found in the formula.
    /// </summary>
    internal HashSet<XLSheetReference> SheetReferences { get; } = new();

    /// <summary>
    /// The sheets of areas, names and functions, for example the sheet of <c>Sheet!Name</c>.
    /// </summary>
    private HashSet<string> Sheets { get; } = new(XLHelper.SheetComparer);

    /// <summary>
    /// The first sheet and the last sheet of each 3D reference.
    /// </summary>
    private HashSet<string> SheetRangeEnds { get; } = new(XLHelper.SheetComparer);

    internal HashSet<(string Table, string Column, string Symbol)> StructuredReferences { get; } = new();

    /// <summary>
    /// The names of the tables in structured references.
    /// </summary>
    private HashSet<string> Tables { get; } = new(XLTables.NameComparer);

    internal static FormulaReferences ForFormula(string formula)
    {
        var references = new FormulaReferences(formula);
        FormulaParser<object?, object?, FormulaReferences>.CellFormulaA1(formula, references, CollectRefsFactory.Instance);
        return references;
    }

    internal bool ContainsSheet(string worksheetName) => Sheets.Contains(worksheetName);

    /// <summary>
    /// Is the sheet the first or the last sheet of a 3D reference?
    /// </summary>
    internal bool ContainsSheetRangeEnd(string worksheetName) => SheetRangeEnds.Contains(worksheetName);

    internal bool ContainsAnyTable(IReadOnlySet<string> tables) => Tables.Overlaps(tables);

    internal XLRanges GetExternalRanges(XLWorkbook workbook, Point anchor)
    {
        var list = new XLRanges(workbook);
        foreach (var reference in SheetReferences)
        {
            if (workbook.TryGetWorksheet(reference.Sheet, out XLWorksheet? sheet))
            {
                var rangeAddress = reference.Reference.ToRangeAddress(sheet, anchor);
                list.Add(sheet.Range(rangeAddress));
            }
        }

        foreach (var (tableName, column, _) in StructuredReferences)
        {
            // A table without data rows has no data cells to refer to.
            if (workbook.TryGetTable(tableName, out var table) && table.DataRange is { } dataRange)
                list.Add(dataRange.Column(column));
        }

        return list;
    }

    /// <summary>
    /// Factory to get all references (cells, tables, names) in local workbook.
    /// </summary>
    private class CollectRefsFactory : CollectVisitor<FormulaReferences>
    {
        public static readonly CollectRefsFactory Instance = new();

        public override object? ErrorNode(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> error)
        {
            context.ContainsRefError = true;
            return base.ErrorNode(context, range, error);
        }

        public override object? Reference(FormulaReferences context, SymbolRange range, ReferenceArea reference)
        {
            context.References.Add(new XLReference(reference));
            return base.Reference(context, range, reference);
        }

        public override object? SheetReference(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
        {
            var sheetName = sheet.ToString();
            context.Sheets.Add(sheetName);
            context.SheetReferences.Add(new XLSheetReference(sheetName, new XLReference(reference)));
            return base.SheetReference(context, range, sheet, reference);
        }

        public override object? Reference3D(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
        {
            context.SheetRangeEnds.Add(firstSheet.ToString());
            context.SheetRangeEnds.Add(lastSheet.ToString());
            return base.Reference3D(context, range, firstSheet, lastSheet, reference);
        }

        public override object? SheetName(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
        {
            context.Sheets.Add(sheet.ToString());
            return base.SheetName(context, range, sheet, name);
        }

        public override object? Function(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<object?> args)
        {
            context.Sheets.Add(sheetName.ToString());
            return base.Function(context, range, sheetName, functionName, args);
        }

        public override object? StructureReference(FormulaReferences context, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area,
            ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
        {
            var tableName = table.ToString();
            context.Tables.Add(tableName);

            // TODO: Temporary placeholder, extract range detection from CalculationVisitor
            // The first column is empty for a reference to the whole table.
            if (!firstColumn.IsEmpty)
                context.StructuredReferences.Add((tableName, firstColumn.ToString(), context._formula.Substring(range.Start, range.End - range.Start)));

            return base.StructureReference(context, range, table, area, firstColumn, lastColumn);
        }
    }
}
