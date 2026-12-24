using System;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

/// <summary>
/// An insert or a delete of cells, for rules with areas and formulas.
/// </summary>
internal sealed class XLAreaShift
{
    private readonly XLWorksheet _changedSheet;
    private readonly CopyVisitor _refMod;
    private readonly Func<XLAreaList, XLAreaList> _shiftAreas;

    /// <summary>
    /// Get the new position of a cell. The result is null when the shift removes the cell.
    /// </summary>
    private readonly Func<Point, Point?> _shiftPoint;

    /// <summary>
    /// Get the old position of a cell. The result is null when the cell did not exist before the shift.
    /// </summary>
    private readonly Func<Point, Point?> _unshiftPoint;

    private XLAreaShift(XLWorksheet changedSheet, CopyVisitor refMod, Func<XLAreaList, XLAreaList> shiftAreas, Func<Point, Point?> shiftPoint, Func<Point, Point?> unshiftPoint)
    {
        _changedSheet = changedSheet;
        _refMod = refMod;
        _shiftAreas = shiftAreas;
        _shiftPoint = shiftPoint;
        _unshiftPoint = unshiftPoint;
    }

    internal static XLAreaShift InsertDown(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), true),
            areas => areas.InsertAndShiftDown(area),
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point,
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point);
    }

    internal static XLAreaShift InsertRight(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), false),
            areas => areas.InsertAndShiftRight(area),
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point,
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point);
    }

    internal static XLAreaShift DeleteUp(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsUp),
            areas => areas.DeleteAndShiftUp(area),
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point,
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point);
    }

    internal static XLAreaShift DeleteLeft(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsLeft),
            areas => areas.DeleteAndShiftLeft(area),
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point,
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point);
    }

    /// <summary>
    /// Change the areas and the formulas of a rule.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rule.</param>
    /// <param name="rule">The rule to change.</param>
    /// <returns><c>false</c> when the rule has no cells after the shift.</returns>
    internal bool TryShift(XLWorksheet ruleSheet, IXLAreaFormulas rule)
    {
        if (rule.Areas.Count == 0)
            return ruleSheet != _changedSheet;

        var origin = rule.Areas[0].FirstPoint;
        if (ruleSheet != _changedSheet)
        {
            rule.ModifyFormulas(ruleSheet.Name, origin, _refMod);
            return true;
        }

        var shiftedAreas = _shiftAreas(rule.Areas);
        if (shiftedAreas.Count == 0)
            return false;

        if (_shiftPoint(origin) is { } shiftedOrigin)
        {
            rule.ModifyFormulas(ruleSheet.Name, origin, _refMod);

            // A split can put another area first. The area of the old first cell stays the first one.
            shiftedAreas = shiftedAreas.WithFirstPoint(shiftedOrigin);

            // An area of full columns keeps its first cell when an insert moves the cells of the column.
            rule.MoveFormulas(shiftedOrigin, shiftedAreas[0].FirstPoint);
        }
        else
        {
            // The first cell goes away. Move the formula to a cell that stays, because the shift of the references
            // of a deleted cell gives a wrong result.
            var remainingPoint = _unshiftPoint(shiftedAreas[0].FirstPoint) ?? origin;
            rule.MoveFormulas(origin, remainingPoint);
            rule.ModifyFormulas(ruleSheet.Name, remainingPoint, _refMod);
        }

        rule.Areas = shiftedAreas;
        return true;
    }

    private static Point? Move(Point point, int rows, int columns)
    {
        var row = point.Row + rows;
        var column = point.Column + columns;
        return row is >= XLHelper.MinRowNumber and <= XLHelper.MaxRowNumber && column is >= XLHelper.MinColumnNumber and <= XLHelper.MaxColumnNumber
            ? new Point(row, column)
            : null;
    }
}
