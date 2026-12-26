using ClosedXML.Parser;
using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that replaces each area, name and function of a deleted sheet with <c>#REF!</c>. A 3D reference does not
/// change. It stays valid after the delete of its first or last sheet, if other sheets remain between them.
/// </summary>
internal class DeletedSheetVisitor(string deletedSheet) : ColumnKeepingVisitor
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

    private bool IsDeleted(ReadOnlySpan<char> sheet) => XLHelper.SheetComparer.Equals(sheet.ToString(), deletedSheet);

    private static TransformedSymbol RefError(ModContext ctx, SymbolRange range) => TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);
}
