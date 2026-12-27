using ClosedXML.Parser;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that replaces each area, name, function and structured reference of a deleted sheet with <c>#REF!</c>. If the sheet
/// is the first or the last sheet of a 3D reference, the next remaining sheet between them replaces it, as in Excel.
/// </summary>
internal class DeletedSheetVisitor : SheetRangeEndVisitor
{
    /// <summary>
    /// The names of the tables in the deleted sheet.
    /// </summary>
    private readonly HashSet<string> _tables;

    /// <param name="deletedSheet">The deleted sheet. The workbook must still have it.</param>
    internal DeletedSheetVisitor(XLWorksheet deletedSheet)
        : base(deletedSheet)
    {
        _tables = deletedSheet.Tables.Select<XLTable, string>(static table => table.Name).ToHashSet(XLTables.NameComparer);
    }

    internal override bool IsUsedBy(FormulaReferences references)
    {
        return references.ContainsSheet(ChangedSheetName) || base.IsUsedBy(references) || references.ContainsAnyTable(_tables);
    }

    internal override bool CanChange(string formula)
    {
        if (base.CanChange(formula))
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

    private protected override bool KeepsEnd(int changedPosition, int? otherPosition) => false;

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return _tables.Contains(table.ToString()) ? RefError(ctx, range) : base.StructureReference(ctx, range, table, area, firstColumn, lastColumn);
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return IsChangedSheet(sheet) ? RefError(ctx, range) : base.SheetReference(ctx, range, sheet, reference);
    }

    public override TransformedSymbol SheetName(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
    {
        return IsChangedSheet(sheet) ? RefError(ctx, range) : base.SheetName(ctx, range, sheet, name);
    }

    public override TransformedSymbol Function(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> args)
    {
        return IsChangedSheet(sheetName) ? RefError(ctx, range) : base.Function(ctx, range, sheetName, functionName, args);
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
}
