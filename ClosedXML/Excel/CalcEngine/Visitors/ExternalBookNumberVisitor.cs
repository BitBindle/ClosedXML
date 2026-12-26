using System;
using System.Collections.Generic;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that changes the numbers of the external books, for example the <c>1</c> of <c>[1]Sheet1!A1</c>.
/// </summary>
/// <param name="getNumber">The function gets the number of the formula and gives the new number.</param>
internal sealed class ExternalBookNumberVisitor(Func<int, int> getNumber) : ColumnKeepingVisitor
{
    public override TransformedSymbol ExternalSheetReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return base.ExternalSheetReference(ctx, range, getNumber(workbookIndex), sheet, reference);
    }

    public override TransformedSymbol ExternalReference3D(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        return base.ExternalReference3D(ctx, range, getNumber(workbookIndex), firstSheet, lastSheet, reference);
    }

    public override TransformedSymbol ExternalFunction(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> arguments)
    {
        return base.ExternalFunction(ctx, range, getNumber(workbookIndex), functionName, arguments);
    }

    public override TransformedSymbol ExternalFunction(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> arguments)
    {
        return base.ExternalFunction(ctx, range, getNumber(workbookIndex), sheetName, functionName, arguments);
    }

    public override TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        // Only the number changes, so the columns keep their text.
        var text = ctx.Formula.AsSpan(range.Start, range.End - range.Start);
        return TransformedSymbol.ToText(ctx.Formula, range, $"[{getNumber(workbookIndex)}{text[text.IndexOf(']')..]}");
    }

    public override TransformedSymbol ExternalName(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> name)
    {
        return base.ExternalName(ctx, range, getNumber(workbookIndex), name);
    }

    public override TransformedSymbol ExternalSheetName(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
    {
        return base.ExternalSheetName(ctx, range, getNumber(workbookIndex), sheet, name);
    }
}
