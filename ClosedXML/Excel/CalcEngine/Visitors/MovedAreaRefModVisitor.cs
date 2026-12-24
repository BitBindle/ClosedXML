using ClosedXML.Extensions;
using ClosedXML.Parser;
using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for an insert or a delete that moves an area by its own offset, e.g. a pivot table. The references to cells
/// of the area move by this offset. The other references change as in the formula of a cell.
/// </summary>
internal class MovedAreaRefModVisitor : CopyVisitor
{
    private readonly SheetArea _movedArea;
    private readonly int _rows;
    private readonly int _columns;

    /// <summary>
    /// The insert or the delete.
    /// </summary>
    private readonly CopyVisitor _shift;

    internal MovedAreaRefModVisitor(SheetArea movedArea, int rows, int columns, CopyVisitor shift)
    {
        _movedArea = movedArea;
        _rows = rows;
        _columns = columns;
        _shift = shift;
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        if (!XLHelper.SheetNameEquals(sheet, _movedArea.Name) || !IsInMovedArea(reference))
            return _shift.SheetReference(ctx, range, sheet, reference);

        return TransformedSymbol.ToText(ctx.Formula, range, reference.Shift(_rows, _columns).GetDisplayStringA1(sheet.ToString()));
    }

    public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
    {
        // A reference without a sheet refers to the sheet of the formula.
        if (!XLHelper.SheetNameEquals(ctx.Sheet, _movedArea.Name) || !IsInMovedArea(reference))
            return _shift.Reference(ctx, range, reference);

        return TransformedSymbol.ToText(ctx.Formula, range, reference.Shift(_rows, _columns).GetDisplayStringA1());
    }

    public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
    {
        return _shift.Unary(ctx, range, operation, arg);
    }

    private bool IsInMovedArea(ReferenceArea reference)
    {
        var area = reference.ToAreaFromA1();
        return _movedArea.Area.Contains(area.FirstPoint) && _movedArea.Area.Contains(area.LastPoint);
    }
}
