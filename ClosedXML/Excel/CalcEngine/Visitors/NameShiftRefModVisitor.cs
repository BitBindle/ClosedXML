using ClosedXML.Extensions;
using ClosedXML.Parser;
using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that adjusts the references in the formula of a defined name when cells are inserted or deleted.
/// </summary>
/// <remarks>
/// A row or a column without <c>$</c> is a distance to the cell that uses the name, so only the ones with <c>$</c> move. If the
/// inserted or deleted area is not a complete row or column, a reference moves only if all its rows and columns have <c>$</c>.
/// </remarks>
internal class NameShiftRefModVisitor : ColumnKeepingVisitor
{
    private readonly SheetArea _changedArea;
    private readonly bool _isInsert;
    private readonly bool _isVertical;
    private readonly bool _isCompleteLine;

    /// <param name="changedArea">The inserted or deleted area.</param>
    /// <param name="isInsert">Is it an insert? If not, it is a delete.</param>
    /// <param name="isVertical">Do the cells move down or up? If not, they move right or left.</param>
    internal NameShiftRefModVisitor(SheetArea changedArea, bool isInsert, bool isVertical)
    {
        _changedArea = changedArea;
        _isInsert = isInsert;
        _isVertical = isVertical;
        _isCompleteLine = isVertical ? changedArea.Area.HasFullRowWidth : changedArea.Area.HasFullColumnHeight;
    }

    public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        if (!XLHelper.SheetNameEquals(sheet, _changedArea.Name) || !TryShift(reference, out var shifted) || shifted == reference)
            return TransformedSymbol.CopyOriginal(ctx.Formula, range);

        var text = shifted is null ? XLHelper.RefError : shifted.Value.GetDisplayStringA1(sheet.ToString());
        return TransformedSymbol.ToText(ctx.Formula, range, text);
    }

    public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
    {
        // The spill of a removed reference is the error, not the error and a spill operator.
        if (operation == UnaryOperation.SpillRange && arg.AsSpan().SequenceEqual(XLHelper.RefError))
            return FormulaTransformation.ReplaceUnary(ctx, range, XLHelper.RefError);

        return base.Unary(ctx, range, operation, arg);
    }

    /// <summary>
    /// Shift a reference.
    /// </summary>
    /// <param name="reference">The reference to shift.</param>
    /// <param name="shifted">The new reference, or <c>null</c> if its cells are no longer on the sheet.</param>
    /// <returns><c>false</c> if the reference does not change.</returns>
    private bool TryShift(ReferenceArea reference, out ReferenceArea? shifted)
    {
        shifted = reference;
        var (first, second) = (reference.First, reference.Second);
        var (firstType, secondType) = _isVertical ? (first.RowType, second.RowType) : (first.ColumnType, second.ColumnType);
        var isAbsolute = _isCompleteLine
            ? firstType == ReferenceAxisType.Absolute && secondType == ReferenceAxisType.Absolute
            : !reference.HasRelativePosition();
        if (isAbsolute)
        {
            var area = _changedArea.Area;
            return (_isInsert, _isVertical) switch
            {
                (true, true) => reference.TryInsertAndShiftDown(area, out shifted),
                (true, false) => reference.TryInsertAndShiftRight(area, out shifted),
                (false, true) => reference.TryDeleteAndShiftUp(area, out shifted),
                (false, false) => reference.TryDeleteAndShiftLeft(area, out shifted),
            };
        }

        if (!_isCompleteLine)
            return false;

        // At most one end of the range has a $ on this axis. Without its row or column, the reference is not valid.
        shifted = TryShiftCell(first, firstType, out var newFirst) && TryShiftCell(second, secondType, out var newSecond)
            ? new ReferenceArea(newFirst, newSecond)
            : null;
        return true;
    }

    private bool TryShiftCell(RowCol cell, ReferenceAxisType type, out RowCol shifted)
    {
        shifted = cell;
        if (type != ReferenceAxisType.Absolute)
            return true;

        var area = _changedArea.Area;
        var (position, start, count, maxPosition) = _isVertical
            ? (cell.RowValue, area.TopRow, area.Height, XLHelper.MaxRowNumber)
            : (cell.ColumnValue, area.LeftColumn, area.Width, XLHelper.MaxColumnNumber);
        if (position < start)
            return true;

        // A delete removes the line.
        if (!_isInsert && position < start + count)
            return false;

        position += _isInsert ? count : -count;
        if (position > maxPosition)
            return false;

        shifted = _isVertical
            ? new RowCol(cell.RowType, position, cell.ColumnType, cell.ColumnValue, cell.Style)
            : new RowCol(cell.RowType, cell.RowValue, cell.ColumnType, position, cell.Style);
        return true;
    }
}
