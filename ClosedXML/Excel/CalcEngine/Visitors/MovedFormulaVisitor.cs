using System;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that moves the relative references of a rule to a new first cell. A reference that goes over the edge of the sheet
/// continues at the other side, as in Excel. A formula of a cell is different, because Excel writes <c>#REF!</c> there.
/// </summary>
/// <param name="rows">The number of rows of the move.</param>
/// <param name="columns">The number of columns of the move.</param>
internal sealed class MovedFormulaVisitor(int rows, int columns) : ColumnKeepingVisitor
{
    /// <summary>
    /// Move the relative references of a formula.
    /// </summary>
    /// <param name="formula">The A1 formula of the rule without an equals sign at its start.</param>
    /// <param name="origin">The old first cell.</param>
    /// <param name="destination">The new first cell.</param>
    internal static string Move(string formula, Point origin, Point destination)
    {
        var visitor = new MovedFormulaVisitor(destination.Row - origin.Row, destination.Column - origin.Column);
        return FormulaConverter.ModifyA1(formula, string.Empty, origin.Row, origin.Column, visitor);
    }

    public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
    {
        return base.Reference(ctx, range, Move(reference));
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return base.SheetReference(ctx, range, sheet, Move(reference));
    }

    public override TransformedSymbol BangReference(ModContext ctx, SymbolRange range, ReferenceArea reference)
    {
        return base.BangReference(ctx, range, Move(reference));
    }

    public override TransformedSymbol Reference3D(ModContext ctx, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        return base.Reference3D(ctx, range, firstSheet, lastSheet, Move(reference));
    }

    public override TransformedSymbol ExternalSheetReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return base.ExternalSheetReference(ctx, range, workbookIndex, sheet, Move(reference));
    }

    public override TransformedSymbol ExternalReference3D(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        return base.ExternalReference3D(ctx, range, workbookIndex, firstSheet, lastSheet, Move(reference));
    }

    private ReferenceArea Move(ReferenceArea reference) => reference.MoveRelative(rows, columns);
}
