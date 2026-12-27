using ClosedXML.Parser;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that replaces each area, name, function and structured reference of a deleted sheet with <c>#REF!</c>. If the sheet
/// is the first or the last sheet of a 3D reference, the next remaining sheet between them replaces it, as in Excel.
/// </summary>
internal class DeletedSheetVisitor : ColumnKeepingVisitor
{
    /// <summary>
    /// The names of all sheets in the order of the workbook.
    /// </summary>
    private readonly List<(string Name, bool IsWorksheet)> _sheets;

    private readonly int _deletedIndex;

    /// <summary>
    /// The names of the tables in the deleted sheet.
    /// </summary>
    private readonly HashSet<string> _tables;

    /// <summary>
    /// The name of the deleted sheet in a formula. A quoted name has two apostrophes for each apostrophe.
    /// </summary>
    private readonly string _nameInFormula;

    /// <param name="deletedSheet">The deleted sheet. The workbook must still have it.</param>
    internal DeletedSheetVisitor(XLWorksheet deletedSheet)
    {
        DeletedSheetName = deletedSheet.Name;
        _nameInFormula = DeletedSheetName.Replace("'", "''");
        _tables = deletedSheet.Tables.Select<XLTable, string>(static table => table.Name).ToHashSet(XLTables.NameComparer);

        var workbook = deletedSheet.Workbook;
        _sheets = workbook.WorksheetsInternal.Select<XLWorksheet, (string Name, int Position, bool IsWorksheet)>(static sheet => (sheet.Name, sheet.Position, true))
            .Concat(workbook.UnsupportedSheets.Select(static sheet => (sheet.Name, sheet.Position, IsWorksheet: false)))
            .OrderBy(static sheet => sheet.Position)
            .Select(static sheet => (sheet.Name, sheet.IsWorksheet))
            .ToList();
        _deletedIndex = GetIndex(DeletedSheetName);
    }

    /// <summary>
    /// The name of the deleted sheet.
    /// </summary>
    internal string DeletedSheetName { get; }

    /// <summary>
    /// Does the visitor change a formula with these references?
    /// </summary>
    internal bool IsUsedBy(FormulaReferences references)
    {
        return references.ContainsSheet(DeletedSheetName) || references.ContainsSheetRangeEnd(DeletedSheetName) || references.ContainsAnyTable(_tables);
    }

    /// <summary>
    /// Can the visitor change the formula? The check is faster than the parser, but it can also find a different use of a name.
    /// </summary>
    internal bool CanChange(string formula)
    {
        if (formula.Contains(_nameInFormula, StringComparison.OrdinalIgnoreCase))
            return true;

        if (_tables.Count == 0 || !formula.Contains('['))
            return false;

        foreach (var table in _tables)
        {
            if (formula.Contains(table, StringComparison.OrdinalIgnoreCase))
                return true;
        }

        return false;
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return _tables.Contains(table.ToString()) ? RefError(ctx, range) : base.StructureReference(ctx, range, table, area, firstColumn, lastColumn);
    }

    public override TransformedSymbol Reference3D(ModContext ctx, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        var isFirstDeleted = IsDeleted(firstSheet);
        if (!isFirstDeleted && !IsDeleted(lastSheet))
            return base.Reference3D(ctx, range, firstSheet, lastSheet, reference);

        var otherEnd = isFirstDeleted ? lastSheet : firstSheet;
        if (GetNextSheet(GetIndex(otherEnd)) is not { } newEnd)
            return RefError(ctx, range);

        if (XLHelper.SheetComparer.Equals(newEnd, otherEnd.ToString()))
            return base.SheetReference(ctx, range, newEnd, reference);

        return isFirstDeleted
            ? base.Reference3D(ctx, range, newEnd, lastSheet, reference)
            : base.Reference3D(ctx, range, firstSheet, newEnd, reference);
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return IsDeleted(sheet) ? RefError(ctx, range) : base.SheetReference(ctx, range, sheet, reference);
    }

    public override TransformedSymbol SheetName(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
    {
        return IsDeleted(sheet) ? RefError(ctx, range) : base.SheetName(ctx, range, sheet, name);
    }

    public override TransformedSymbol Function(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> args)
    {
        return IsDeleted(sheetName) ? RefError(ctx, range) : base.Function(ctx, range, sheetName, functionName, args);
    }

    public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
    {
        // The spill of a removed reference is the error, not the error and a spill operator.
        if (operation == UnaryOperation.SpillRange && arg.AsSpan().SequenceEqual(XLHelper.RefError))
            return FormulaTransformation.ReplaceUnary(ctx, range, XLHelper.RefError);

        return base.Unary(ctx, range, operation, arg);
    }

    public override TransformedSymbol LambdaCall(ModContext ctx, SymbolRange range, TransformedSymbol function, IReadOnlyList<TransformedSymbol> arguments)
    {
        // The parser refuses a call directly after an error, e.g. #REF!(1).
        return function.AsSpan().SequenceEqual(XLHelper.RefError) ? RefError(ctx, range) : base.LambdaCall(ctx, range, function, arguments);
    }

    private bool IsDeleted(ReadOnlySpan<char> sheet) => XLHelper.SheetComparer.Equals(sheet.ToString(), DeletedSheetName);

    /// <summary>
    /// Get the index of a sheet, or -1 if the workbook does not have it.
    /// </summary>
    private int GetIndex(ReadOnlySpan<char> sheet)
    {
        var name = sheet.ToString();
        return _sheets.FindIndex(x => XLHelper.SheetComparer.Equals(x.Name, name));
    }

    /// <summary>
    /// Get the first worksheet after the deleted sheet in the direction of the other end of a 3D reference.
    /// </summary>
    /// <param name="otherEnd">The index of the other end. It is -1 if the workbook does not have the sheet.</param>
    /// <returns>The name, or <c>null</c> if no worksheet remains.</returns>
    private string? GetNextSheet(int otherEnd)
    {
        if (otherEnd < 0)
            return null;

        // The first sheet of a reference can be after the last one in the workbook.
        var step = Math.Sign(otherEnd - _deletedIndex);
        for (var i = _deletedIndex; i != otherEnd;)
        {
            i += step;
            if (_sheets[i].IsWorksheet)
                return _sheets[i].Name;
        }

        return null;
    }

    private static TransformedSymbol RefError(ModContext ctx, SymbolRange range) => TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);
}
