using System;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that does not change the text of structured references. <see cref="CopyVisitor"/> writes them again and removes
/// brackets that some names need, for example a name with a space at its start or with a colon.
/// </summary>
internal abstract class ColumnKeepingVisitor : CopyVisitor
{
    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    public override TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }
}
