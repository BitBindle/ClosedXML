using ClosedXML.Extensions;
using ClosedXML.Parser;
using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for a change that moves an area by its own offset, e.g. a pivot table. The change is an insert or a delete, or it
/// moves only the area. The visitor changes the formulas of rules in this area.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>A reference to cells of the area moves by the offset.</item>
/// <item>A different reference changes as in the formula of a cell.</item>
/// <item>
/// The insert or the delete can move the first cell of the rule by a different offset, or remove it. This occurs because a
/// pivot table keeps its size. A relative reference to other cells then keeps its distance to the cell of the formula. The
/// same is true if only the area moves.
/// </item>
/// </list>
/// </remarks>
internal class MovedAreaRefModVisitor : ColumnKeepingVisitor
{
    private readonly SheetArea _movedArea;
    private readonly int _rows;
    private readonly int _columns;
    private readonly XLAreaShift? _shift;
    private readonly bool _keepsDistance;
    private readonly int _ruleRows;
    private readonly int _ruleColumns;

    /// <param name="movedArea">The area before the move.</param>
    /// <param name="rows">The number of rows of the move.</param>
    /// <param name="columns">The number of columns of the move.</param>
    /// <param name="shift">The insert or the delete, or null if only the area moves.</param>
    /// <param name="origin">The first cell of the rule before the move.</param>
    /// <param name="destination">The first cell of the rule after the move. It can differ from the move of the area.</param>
    internal MovedAreaRefModVisitor(SheetArea movedArea, int rows, int columns, XLAreaShift? shift, Point origin, Point destination)
    {
        _movedArea = movedArea;
        _rows = rows;
        _columns = columns;
        _shift = shift;
        _keepsDistance = shift is null || shift.ShiftPoint(origin) != destination;
        _ruleRows = destination.Row - origin.Row;
        _ruleColumns = destination.Column - origin.Column;
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return Shift(ctx, range, sheet, reference);
    }

    public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
    {
        return Shift(ctx, range, ReadOnlySpan<char>.Empty, reference);
    }

    public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
    {
        // The spill of a removed reference is the error, not the error and a spill operator.
        if (operation == UnaryOperation.SpillRange && arg.AsSpan().SequenceEqual(XLHelper.RefError))
            return FormulaTransformation.ReplaceUnary(ctx, range, XLHelper.RefError);

        return base.Unary(ctx, range, operation, arg);
    }

    // The sheet name of the reference is empty, if the reference has no sheet.
    private TransformedSymbol Shift(ModContext ctx, SymbolRange range, ReadOnlySpan<char> referenceSheet, ReferenceArea reference)
    {
        if (!XLHelper.SheetNameEquals(referenceSheet.IsEmpty ? ctx.Sheet : referenceSheet, _movedArea.Name))
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        if (GetNewReference(reference) is not { } newReference)
            return TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);

        // Do not allocate a new string unless necessary
        if (newReference == reference)
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        return TransformedSymbol.ToText(ctx.Formula, range, newReference.GetDisplayStringA1(referenceSheet.IsEmpty ? null : referenceSheet.ToString()));
    }

    private ReferenceArea? GetNewReference(ReferenceArea reference)
    {
        if (IsInMovedArea(reference))
            return reference.Shift(_rows, _columns);

        var shifted = _shift is null ? reference : _shift.ShiftReference(reference);
        if (!_keepsDistance)
            return shifted;

        // A relative row or column has a new cell at the same distance, but an absolute one is no longer in the sheet.
        if (shifted is null && !IsRelative(reference.First) && !IsRelative(reference.Second))
            return null;

        var other = shifted ?? reference;
        return new ReferenceArea(MoveRelative(reference.First, other.First), MoveRelative(reference.Second, other.Second));
    }

    /// <summary>
    /// Move the relative row and the relative column by the offset of the rule. The absolute ones come from the shift.
    /// </summary>
    private RowCol MoveRelative(RowCol cell, RowCol shifted)
    {
        var row = cell.RowType == ReferenceAxisType.Relative ? cell.RowValue + _ruleRows : shifted.RowValue;
        var column = cell.ColumnType == ReferenceAxisType.Relative ? cell.ColumnValue + _ruleColumns : shifted.ColumnValue;

        // The distance can be to a cell outside of the sheet.
        if (cell.RowType == ReferenceAxisType.Relative && row is < XLHelper.MinRowNumber or > XLHelper.MaxRowNumber)
            row = cell.RowValue;

        if (cell.ColumnType == ReferenceAxisType.Relative && column is < XLHelper.MinColumnNumber or > XLHelper.MaxColumnNumber)
            column = cell.ColumnValue;

        return new RowCol(cell.RowType, row, cell.ColumnType, column, cell.Style);
    }

    /// <summary>
    /// Is the row relative, if the shift changes rows, or the column, if it changes columns?
    /// </summary>
    private bool IsRelative(RowCol cell)
    {
        return (_shift!.MovesRows ? cell.RowType : cell.ColumnType) == ReferenceAxisType.Relative;
    }

    private bool IsInMovedArea(ReferenceArea reference)
    {
        var area = reference.ToAreaFromA1();
        return _movedArea.Area.Contains(area.FirstPoint) && _movedArea.Area.Contains(area.LastPoint);
    }
}
