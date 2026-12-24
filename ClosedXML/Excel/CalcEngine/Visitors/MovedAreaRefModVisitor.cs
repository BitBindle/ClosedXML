using ClosedXML.Extensions;
using ClosedXML.Parser;
using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that shifts the references to cells of an area that moves to another place in the sheet.
/// The references to other cells and to cells that are only partly in the area stay the same.
/// </summary>
internal class MovedAreaRefModVisitor : CopyVisitor
{
    private readonly SheetArea _movedArea;
    private readonly int _rows;
    private readonly int _columns;

    internal MovedAreaRefModVisitor(SheetArea movedArea, int rows, int columns)
    {
        _movedArea = movedArea;
        _rows = rows;
        _columns = columns;
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        if (!XLHelper.SheetNameEquals(sheet, _movedArea.Name) || !IsInMovedArea(reference))
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        return TransformedSymbol.ToText(ctx.Formula, range, reference.Shift(_rows, _columns).GetDisplayStringA1(sheet.ToString()));
    }

    public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
    {
        // A reference without a sheet refers to the sheet of the formula.
        if (!XLHelper.SheetNameEquals(ctx.Sheet, _movedArea.Name) || !IsInMovedArea(reference))
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        return TransformedSymbol.ToText(ctx.Formula, range, reference.Shift(_rows, _columns).GetDisplayStringA1());
    }

    private bool IsInMovedArea(ReferenceArea reference)
    {
        var area = reference.ToAreaFromA1();
        return _movedArea.Area.Contains(area.FirstPoint) && _movedArea.Area.Contains(area.LastPoint);
    }
}
