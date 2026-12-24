using System;
using System.Collections.Generic;
using System.Linq;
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

    /// <summary>
    /// The full columns or the full rows with the cells that can move.
    /// </summary>
    private readonly Area _band;

    /// <summary>
    /// The cells that can move.
    /// </summary>
    private readonly Area _movedArea;

    private XLAreaShift(XLWorksheet changedSheet, CopyVisitor refMod, Area band, Area movedArea, Func<XLAreaList, XLAreaList> shiftAreas, Func<Point, Point?> shiftPoint, Func<Point, Point?> unshiftPoint)
    {
        _changedSheet = changedSheet;
        _refMod = refMod;
        _band = band;
        _movedArea = movedArea;
        _shiftAreas = shiftAreas;
        _shiftPoint = shiftPoint;
        _unshiftPoint = unshiftPoint;
    }

    internal static XLAreaShift InsertDown(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), true),
            GetColumns(area),
            area.ExtendBelow(XLHelper.MaxRowNumber),
            areas => areas.InsertAndShiftDown(area),
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point,
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point);
    }

    internal static XLAreaShift InsertRight(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), false),
            GetRows(area),
            area.ExtendRight(XLHelper.MaxColumnNumber),
            areas => areas.InsertAndShiftRight(area),
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point,
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point);
    }

    internal static XLAreaShift DeleteUp(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsUp),
            GetColumns(area),
            area.ExtendBelow(XLHelper.MaxRowNumber),
            areas => areas.DeleteAndShiftUp(area),
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point,
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point);
    }

    internal static XLAreaShift DeleteLeft(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsLeft),
            GetRows(area),
            area.ExtendRight(XLHelper.MaxColumnNumber),
            areas => areas.DeleteAndShiftLeft(area),
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point,
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point);
    }

    /// <summary>
    /// Change the areas and the formulas of all rules of a sheet. A rule is split when its cells need different
    /// formulas after the shift. The new rules are directly after the split rule.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rules.</param>
    /// <param name="rules">The rules to change.</param>
    internal void Shift<TRule>(XLWorksheet ruleSheet, List<TRule> rules)
        where TRule : class, IXLAreaFormulas
    {
        var shiftedRules = new List<TRule>(rules.Count);
        foreach (var rule in rules)
        {
            var newRules = ruleSheet == _changedSheet ? Split(ruleSheet, rule) : [];
            if (TryShift(ruleSheet, rule))
                shiftedRules.Add(rule);

            foreach (var newRule in newRules)
            {
                if (TryShift(ruleSheet, newRule))
                    shiftedRules.Add((TRule)newRule);
            }
        }

        rules.Clear();
        rules.AddRange(shiftedRules);
    }

    /// <summary>
    /// Split the rule before the shift, so each rule needs only one formula after the shift.
    /// </summary>
    /// <returns>The new rules. The original rule keeps the cells that have the same formula as its first cell.</returns>
    private List<IXLAreaFormulas> Split(XLWorksheet ruleSheet, IXLAreaFormulas rule)
    {
        var parts = GetParts(rule.Areas);
        if (parts.Count < 2)
            return [];

        // A move loses a reference that is outside of the sheet for some cells. Then keep one rule.
        var originalFormulas = rule.GetRelativeFormulas();
        if (originalFormulas.All(formula => formula.Length == 0) || !parts.All(part => CanMove(rule, originalFormulas, part.Part.FirstPoint)))
            return [];

        // The delete can remove all cells of a part.
        var groups = new List<(IReadOnlyList<string> Formulas, List<(int AreaIndex, Area Part)> Parts)>();
        foreach (var part in parts)
        {
            if (GetShiftedFormulas(ruleSheet, rule, part.Part) is not { } formulas)
                continue;

            var group = groups.FindIndex(x => x.Formulas.SequenceEqual(formulas));

            // The formula of the first row can use the row above it. If the shift moves only one of the two rows, only
            // the formula of that row is different. This is no reason for a split.
            if (group == -1 && GetShiftedFormulas(ruleSheet, rule, new Area(part.Part.LastPoint)) is { } lastFormulas)
                group = groups.FindIndex(x => x.Formulas.SequenceEqual(lastFormulas));

            if (group == -1)
                groups.Add((formulas, [part]));
            else
                groups[group].Parts.Add(part);
        }

        if (groups.Count < 2)
            return [];

        var newRules = groups.Skip(1).Select(group => rule.CreateCopy(JoinParts(rule.Areas, parts, group.Parts))).ToList();
        rule.SetAreas(JoinParts(rule.Areas, parts, groups[0].Parts));
        return newRules;
    }

    /// <summary>
    /// Split each area into the cells that can move and the cells that stay. The part of the first cell is the first one.
    /// </summary>
    private List<(int AreaIndex, Area Part)> GetParts(XLAreaList areas)
    {
        var parts = new List<(int AreaIndex, Area Part)>(areas.Count);
        var areaParts = new List<Area>();
        for (var i = 0; i < areas.Count; ++i)
        {
            areaParts.Clear();
            if (!areas[i].Intersects(_movedArea))
                areaParts.Add(areas[i]);
            else if (areas[i].Exclude(_band, areaParts) is { } movedPart)
                areaParts.Add(movedPart);

            var firstPoint = areas[i].FirstPoint;
            foreach (var part in areaParts.OrderBy(part => part.FirstPoint != firstPoint))
                parts.Add((i, part));
        }

        return parts;
    }

    /// <summary>
    /// Get the areas of some parts. An area stays complete when all its parts are in the list.
    /// </summary>
    private static XLAreaList JoinParts(XLAreaList areas, List<(int AreaIndex, Area Part)> allParts, List<(int AreaIndex, Area Part)> parts)
    {
        var result = new List<Area>();
        foreach (var areaParts in parts.GroupBy(part => part.AreaIndex))
        {
            if (areaParts.Count() == allParts.Count(part => part.AreaIndex == areaParts.Key))
                result.Add(areas[areaParts.Key]);
            else
                result.AddRange(areaParts.Select(part => part.Part));
        }

        return new XLAreaList(result);
    }

    /// <summary>
    /// Can the formulas move from the first cell of the rule to the destination and keep all references?
    /// </summary>
    private static bool CanMove(IXLAreaFormulas rule, IReadOnlyList<string> relativeFormulas, Point destination)
    {
        var copy = rule.CreateCopy(new XLAreaList(new Area(destination)));
        return copy.GetRelativeFormulas().SequenceEqual(relativeFormulas);
    }

    /// <summary>
    /// Get the formulas that a part of a rule needs after the shift. The result is null when the shift removes the part.
    /// </summary>
    private IReadOnlyList<string>? GetShiftedFormulas(XLWorksheet ruleSheet, IXLAreaFormulas rule, Area part)
    {
        var copy = rule.CreateCopy(new XLAreaList(part));
        return TryShift(ruleSheet, copy) ? copy.GetRelativeFormulas() : null;
    }

    /// <summary>
    /// Change the areas and the formulas of a rule.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rule.</param>
    /// <param name="rule">The rule to change.</param>
    /// <returns><c>false</c> when the rule has no cells after the shift.</returns>
    private bool TryShift(XLWorksheet ruleSheet, IXLAreaFormulas rule)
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
            var firstPoint = shiftedAreas[0].FirstPoint;
            if (firstPoint != shiftedOrigin)
            {
                rule.Areas = new XLAreaList(new Area(shiftedOrigin));
                if (CanMove(rule, rule.GetRelativeFormulas(), firstPoint))
                {
                    rule.MoveFormulas(shiftedOrigin, firstPoint);
                }
                else
                {
                    // The formula of a new cell would use a cell outside of the sheet. Keep the formula of the moved cells.
                    var movedArea = new Area(shiftedOrigin, shiftedAreas[0].LastPoint);
                    shiftedAreas = new XLAreaList([movedArea, .. shiftedAreas.Skip(1)]);
                }
            }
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

    private static Area GetColumns(Area area)
    {
        return new Area(XLHelper.MinRowNumber, area.LeftColumn, XLHelper.MaxRowNumber, area.RightColumn);
    }

    private static Area GetRows(Area area)
    {
        return new Area(area.TopRow, XLHelper.MinColumnNumber, area.BottomRow, XLHelper.MaxColumnNumber);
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
