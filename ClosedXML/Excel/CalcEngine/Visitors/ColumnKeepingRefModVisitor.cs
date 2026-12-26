using System;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A <see cref="RefModVisitor"/> that does not change the columns of structured references. See <see cref="ColumnKeepingVisitor"/>.
/// The parser calls the methods through the interface, so the class implements the interface again.
/// </summary>
internal abstract class ColumnKeepingRefModVisitor : RefModVisitor, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext>
{
    public new TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    public new TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        var newTable = ModifyTable(ctx, table);
        if (newTable.SequenceEqual(table))
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        var columns = ctx.Formula.AsSpan(range.Start, range.End - range.Start)[table.Length..];
        return TransformedSymbol.ToText(ctx.Formula, range, string.Concat(newTable, columns));
    }

    public new TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }
}
