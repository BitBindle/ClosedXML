using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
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
    /// Get the new A1 reference to cells of the changed sheet. The result is null when the shift removes the cells.
    /// </summary>
    private readonly Func<ReferenceArea, ReferenceArea?> _shiftReference;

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

    /// <summary>
    /// Does the shift move cells to another row? If not, it moves them to another column.
    /// </summary>
    private readonly bool _movesRows;

    private XLAreaShift(XLWorksheet changedSheet, CopyVisitor refMod, bool movesRows, Area band, Area movedArea, Func<XLAreaList, XLAreaList> shiftAreas, Func<ReferenceArea, ReferenceArea?> shiftReference, Func<Point, Point?> shiftPoint, Func<Point, Point?> unshiftPoint)
    {
        _changedSheet = changedSheet;
        _refMod = refMod;
        _movesRows = movesRows;
        _band = band;
        _movedArea = movedArea;
        _shiftAreas = shiftAreas;
        _shiftReference = shiftReference;
        _shiftPoint = shiftPoint;
        _unshiftPoint = unshiftPoint;
    }

    internal static XLAreaShift InsertDown(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), true),
            movesRows: true,
            GetColumns(area),
            area.ExtendBelow(XLHelper.MaxRowNumber),
            areas => areas.InsertAndShiftDown(area),
            reference => reference.TryInsertAndShiftDown(area, out var shifted) ? shifted : reference,
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point,
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point)
        {
            InsertedArea = area
        };
    }

    internal static XLAreaShift InsertRight(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, area), false),
            movesRows: false,
            GetRows(area),
            area.ExtendRight(XLHelper.MaxColumnNumber),
            areas => areas.InsertAndShiftRight(area),
            reference => reference.TryInsertAndShiftRight(area, out var shifted) ? shifted : reference,
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point,
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point)
        {
            InsertedArea = area
        };
    }

    internal static XLAreaShift DeleteUp(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsUp),
            movesRows: true,
            GetColumns(area),
            area.ExtendBelow(XLHelper.MaxRowNumber),
            areas => areas.DeleteAndShiftUp(area),
            reference => reference.TryDeleteAndShiftUp(area, out var shifted) ? shifted : reference,
            point => area.Contains(point) ? null : point.InRangeOrBelow(area) ? Move(point, -area.Height, 0) : point,
            point => point.InRangeOrBelow(area) ? Move(point, area.Height, 0) : point);
    }

    internal static XLAreaShift DeleteLeft(XLWorksheet sheet, Area area)
    {
        return new XLAreaShift(
            sheet,
            new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, area), XLShiftDeletedCells.ShiftCellsLeft),
            movesRows: false,
            GetRows(area),
            area.ExtendRight(XLHelper.MaxColumnNumber),
            areas => areas.DeleteAndShiftLeft(area),
            reference => reference.TryDeleteAndShiftLeft(area, out var shifted) ? shifted : reference,
            point => area.Contains(point) ? null : point.InRangeOrToRight(area) ? Move(point, 0, -area.Width) : point,
            point => point.InRangeOrToRight(area) ? Move(point, 0, area.Width) : point);
    }

    /// <inheritdoc cref="_movesRows"/>
    internal bool MovesRows => _movesRows;

    /// <summary>
    /// The new cells of an insert. It is <c>null</c> for a delete.
    /// </summary>
    private Area? InsertedArea { get; init; }

    /// <summary>
    /// Get the new position of a cell of the changed sheet. The result is null when the shift removes the cell.
    /// </summary>
    internal Point? ShiftPoint(Point point) => _shiftPoint(point);

    /// <summary>
    /// Get the new A1 reference to cells of the changed sheet. The result is null when the shift removes the cells.
    /// </summary>
    internal ReferenceArea? ShiftReference(ReferenceArea reference) => _shiftReference(reference);

    /// <summary>
    /// Get the areas that existing cells of the changed sheet have after the shift. The result does not have the new cells of an
    /// insert in an area or at its edge.
    /// </summary>
    internal XLAreaList ShiftExistingCells(XLAreaList areas)
    {
        var shiftedAreas = _shiftAreas(areas);
        return InsertedArea is { } insertedArea ? shiftedAreas.Excluding(insertedArea) : shiftedAreas;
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
            var newRules = ruleSheet == _changedSheet ? Split(rule) : [];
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
    /// Change the references to the changed sheet in the formulas of rules of another sheet. The areas of these rules
    /// stay. This method does not change a rule of the changed sheet.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rules.</param>
    /// <param name="rules">The rules to change.</param>
    internal void ShiftFormulasOfOtherSheet(XLWorksheet ruleSheet, IEnumerable<IXLAreaFormulas> rules)
    {
        if (ruleSheet == _changedSheet)
            return;

        foreach (var rule in rules)
            TryShift(ruleSheet, rule);
    }

    /// <summary>
    /// Split the rule before the shift, so each rule needs only one formula after the shift.
    /// </summary>
    /// <returns>The new rules. The original rule keeps the cells that have the same formula as its first cell.</returns>
    private List<IXLAreaFormulas> Split(IXLAreaFormulas rule)
    {
        var parts = GetParts(rule.Areas);
        if (parts.Count < 2)
            return [];

        // The shift changes a formula without relative references in the same way for all cells.
        var references = RelativeReferenceCollector.GetReferences(rule, _changedSheet.Name);
        if (references.Count == 0)
            return [];

        // A rule can have many parts. Compare the references, because a change of the formula for each part is slow.
        // The delete can remove all cells of a part.
        var groups = new List<(ReferenceArea?[] References, List<(int AreaIndex, Area Part)> Parts)>();
        foreach (var part in parts)
        {
            if (GetShiftedReferences(references, part.Part) is not { } shiftedReferences)
                continue;

            var group = groups.FindIndex(x => x.References.SequenceEqual(shiftedReferences));

            // The formula of the first row can use the row above it. If the shift moves only one of the two rows, only
            // the formula of that row is different. This is no reason for a split when the row in the middle has the
            // formula of a group, because then most rows have it. For one row, the next row shows if the other rows would have it.
            if (group == -1 && GetShiftedReferences(references, GetSecondHalf(part.Part)) is { } middleReferences)
                group = groups.FindIndex(x => x.References.SequenceEqual(middleReferences));

            if (group == -1)
                groups.Add((shiftedReferences, [part]));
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
    /// Split each area into the cells that move, the cells before them in the same columns or rows, and the other cells. The part
    /// of the first cell is the first one.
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
            else if (areas[i].Exclude(_band, areaParts) is { } bandPart && bandPart.Exclude(_movedArea, areaParts) is { } movedPart)
                areaParts.Add(movedPart);

            // Most areas have one part.
            if (areaParts.Count == 1)
            {
                parts.Add((i, areaParts[0]));
                continue;
            }

            var firstPoint = areas[i].FirstPoint;
            foreach (var part in areaParts.OrderBy(part => part.FirstPoint != firstPoint))
                parts.Add((i, part));
        }

        return parts;
    }

    /// <summary>
    /// Get the areas of some parts. An area stays complete when all its parts are in the list.
    /// </summary>
    private XLAreaList JoinParts(XLAreaList areas, List<(int AreaIndex, Area Part)> allParts, List<(int AreaIndex, Area Part)> parts)
    {
        var result = new List<Area>();
        var partCounts = allParts.CountBy(part => part.AreaIndex).ToDictionary();
        foreach (var areaParts in parts.GroupBy(part => part.AreaIndex))
        {
            if (areaParts.Count() == partCounts[areaParts.Key])
                result.Add(areas[areaParts.Key]);
            else
                result.AddRange(JoinMovedCells(areaParts.Select(part => part.Part).ToList()));
        }

        return new XLAreaList(result);
    }

    /// <summary>
    /// Join the cells that move with the cells before them. Else an insert between them makes a gap in the rule.
    /// </summary>
    private List<Area> JoinMovedCells(List<Area> areaParts)
    {
        var moved = areaParts.FindIndex(part => part.Intersects(_movedArea));
        var staying = areaParts.FindIndex(part => part.Intersects(_band) && !part.Intersects(_movedArea));
        if (moved >= 0 && staying >= 0)
        {
            areaParts[staying] = areaParts[staying].Range(areaParts[moved]);
            areaParts.RemoveAt(moved);
        }

        return areaParts;
    }

    /// <summary>
    /// Get the second half of the rows that stay after the shift, or of the columns for a shift to the side.
    /// </summary>
    private Area GetSecondHalf(Area part)
    {
        var firstPoint = part.FirstPoint;
        if (_shiftPoint(firstPoint) is null)
            firstPoint = _unshiftPoint(_shiftAreas(new XLAreaList(part))[0].FirstPoint) ?? firstPoint;

        // One row has no second half, so use the row below it.
        var middlePoint = _movesRows
            ? new Point(Math.Min(firstPoint.Row + Math.Max((part.BottomRow - firstPoint.Row + 1) / 2, 1), XLHelper.MaxRowNumber), firstPoint.Column)
            : new Point(firstPoint.Row, Math.Min(firstPoint.Column + Math.Max((part.RightColumn - firstPoint.Column + 1) / 2, 1), XLHelper.MaxColumnNumber));
        return new Area(middlePoint, new Point(Math.Max(part.BottomRow, middlePoint.Row), Math.Max(part.RightColumn, middlePoint.Column)));
    }

    /// <summary>
    /// Get the references that the formulas of a part of a rule need after the shift. They are A1 references for the first cell
    /// of the sheet, so the parts can compare them. The result is null when the shift removes the part. An item is null when
    /// the shift removes the cells of the reference.
    /// </summary>
    /// <remarks>The cells of the formula are the same ones as in <see cref="TryShift"/>.</remarks>
    private ReferenceArea?[]? GetShiftedReferences(List<RelativeReference> references, Area part)
    {
        var shiftedAreas = _shiftAreas(new XLAreaList(part));
        if (shiftedAreas.Count == 0)
            return null;

        var origin = part.FirstPoint;
        if (_shiftPoint(origin) is not { } shiftedOrigin)
        {
            shiftedOrigin = shiftedAreas[0].FirstPoint;
            origin = _unshiftPoint(shiftedOrigin) ?? origin;
        }

        var shiftedReferences = new ReferenceArea?[references.Count];
        for (var i = 0; i < shiftedReferences.Length; ++i)
        {
            ReferenceArea? reference = references[i].Reference.ToA1(origin);
            if (references[i].IsOnChangedSheet)
                reference = _shiftReference(reference.Value);

            // The reference of the same cell for the first cell of the sheet. Two rows can have it on different sides of the edge.
            shiftedReferences[i] = reference?.MoveRelative(XLHelper.MinRowNumber - shiftedOrigin.Row, XLHelper.MinColumnNumber - shiftedOrigin.Column);
        }

        return shiftedReferences;
    }

    /// <summary>
    /// Change the areas and the formulas of a rule.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rule.</param>
    /// <param name="rule">The rule to change.</param>
    /// <returns><c>false</c> when the rule has no cells after the shift.</returns>
    private bool TryShift(XLWorksheet ruleSheet, IXLAreaFormulas rule)
    {
        if (ruleSheet != _changedSheet)
        {
            // The user can remove all areas of a data validation and add other ones later.
            rule.ModifyFormulas(ruleSheet.Name, rule.Areas.Count > 0 ? rule.Areas[0].FirstPoint : new Point(1, 1), _refMod);
            return true;
        }

        if (rule.Areas.Count == 0)
            return false;

        var origin = rule.Areas[0].FirstPoint;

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
                if (rule.CanMoveFormulas(firstPoint))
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

    /// <summary>
    /// An R1C1 reference of a formula that depends on the cell of the formula.
    /// </summary>
    private readonly record struct RelativeReference(ReferenceArea Reference, bool IsOnChangedSheet);

    /// <summary>
    /// Collect the R1C1 references of the formulas of a rule that depend on the cell of the formula.
    /// </summary>
    private sealed class RelativeReferenceCollector : CollectVisitor<List<RelativeReference>>
    {
        private readonly string _changedSheetName;

        private RelativeReferenceCollector(string changedSheetName)
        {
            _changedSheetName = changedSheetName;
        }

        /// <param name="rule">A rule of the changed sheet.</param>
        /// <param name="changedSheetName">The name of the changed sheet.</param>
        internal static List<RelativeReference> GetReferences(IXLAreaFormulas rule, string changedSheetName)
        {
            var references = new List<RelativeReference>();
            var collector = new RelativeReferenceCollector(changedSheetName);
            foreach (var formula in rule.GetRelativeFormulas())
            {
                var formulaR1C1 = formula.AsSpan().Trim().TrimStart('=').ToString();
                if (formulaR1C1.Length == 0)
                    continue;

                try
                {
                    FormulaParser<object?, object?, List<RelativeReference>>.CellFormulaR1C1(formulaR1C1, references, collector);
                }
                catch (ParsingException)
                {
                    // The value can be a text that is not a formula. A shift does not change it.
                }
            }

            return references;
        }

        public override object? Reference(List<RelativeReference> context, SymbolRange range, ReferenceArea reference)
        {
            return Add(context, reference, true);
        }

        public override object? SheetReference(List<RelativeReference> context, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
        {
            return Add(context, reference, XLHelper.SheetNameEquals(sheet, _changedSheetName));
        }

        // The shift does not change the references below, but they are relative to the cell of the formula.
        public override object? BangReference(List<RelativeReference> context, SymbolRange range, ReferenceArea reference)
        {
            return Add(context, reference, false);
        }

        public override object? Reference3D(List<RelativeReference> context, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
        {
            return Add(context, reference, false);
        }

        public override object? ExternalSheetReference(List<RelativeReference> context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReferenceArea reference)
        {
            return Add(context, reference, false);
        }

        public override object? ExternalReference3D(List<RelativeReference> context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
        {
            return Add(context, reference, false);
        }

        private static object? Add(List<RelativeReference> references, ReferenceArea reference, bool isOnChangedSheet)
        {
            if (IsRelative(reference.First) || IsRelative(reference.Second))
                references.Add(new RelativeReference(reference, isOnChangedSheet));

            return null;
        }

        private static bool IsRelative(RowCol cell)
        {
            return cell.RowType == ReferenceAxisType.Relative || cell.ColumnType == ReferenceAxisType.Relative;
        }
    }
}
