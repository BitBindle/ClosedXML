using ClosedXML.Parser;
using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that replaces each area, name and function of a deleted sheet with <c>#REF!</c>. A 3D reference does not
/// change. It stays valid after the delete of its first or last sheet, if other sheets remain between them.
/// </summary>
internal class DeletedSheetVisitor(string deletedSheet) : CopyVisitor
{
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

    private bool IsDeleted(ReadOnlySpan<char> sheet) => XLHelper.SheetComparer.Equals(sheet.ToString(), deletedSheet);

    private static TransformedSymbol RefError(ModContext ctx, SymbolRange range) => TransformedSymbol.ToText(ctx.Formula, range, "#REF!");
}
