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
    /// <summary>
    /// The maximum number of rows or columns that a delete splits one by one, for one corner of a reference.
    /// </summary>
    private const int MaxSingleLines = 100;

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

    /// <summary>
    /// The new cells of an insert, or the deleted cells.
    /// </summary>
    private readonly Area _changedArea;

    private XLAreaShift(XLWorksheet changedSheet, CopyVisitor refMod, bool movesRows, Area changedArea, Func<XLAreaList, XLAreaList> shiftAreas, Func<ReferenceArea, ReferenceArea?> shiftReference, Func<Point, Point?> shiftPoint, Func<Point, Point?> unshiftPoint)
    {
        _changedSheet = changedSheet;
        _refMod = refMod;
        _movesRows = movesRows;
        _changedArea = changedArea;
        _band = movesRows ? GetColumns(changedArea) : GetRows(changedArea);
        _movedArea = movesRows ? changedArea.ExtendBelow(XLHelper.MaxRowNumber) : changedArea.ExtendRight(XLHelper.MaxColumnNumber);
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
            area,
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
            area,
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
            area,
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
            area,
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
            // A delete keeps the size of an area of full columns or rows. Without this step, a part of such an area gets smaller.
            var fullAreas = InsertedArea is null ? rule.Areas.Where(area => GetSize(area) == GetSize(_band)).ToList() : [];
            var splitRules = ruleSheet == _changedSheet ? Split(rule) : [(rule, null)];
            foreach (var (splitRule, firstCell) in splitRules)
            {
                if (!TryShift(ruleSheet, splitRule, firstCell))
                    continue;

                if (splitRules.Count > 1 && fullAreas.Count > 0)
                    splitRule.SetAreas(new XLAreaList(splitRule.Areas.Select(area => ExtendToSheetEdge(area, fullAreas)).ToList()));

                shiftedRules.Add((TRule)splitRule);
            }
        }

        rules.Clear();
        rules.AddRange(shiftedRules);
    }

    /// <summary>
    /// Get the number of rows of an area if the shift moves rows, and the number of columns if the shift moves columns.
    /// </summary>
    private int GetSize(Area area) => _movesRows ? area.Height : area.Width;

    /// <summary>
    /// Extend a part of a full column or a full row to the edge of the sheet, if a delete moved it away.
    /// </summary>
    private Area ExtendToSheetEdge(Area part, List<Area> fullAreas)
    {
        var size = GetSize(_changedArea);
        var isAtEdge = _movesRows
            ? part.BottomRow == XLHelper.MaxRowNumber - size
            : part.RightColumn == XLHelper.MaxColumnNumber - size;
        if (!isAtEdge || !fullAreas.Exists(area => area.Intersect(part) == part))
            return part;

        return _movesRows ? part.ExtendBelow(size) : part.ExtendRight(size);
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
            TryShift(ruleSheet, rule, null);
    }

    /// <summary>
    /// Split the rule before the shift, so each rule needs only one formula after the shift.
    /// </summary>
    /// <returns>
    /// The original rule and the new rules. The original rule keeps the cells that have the same formula as its first cell. The
    /// shift does not remove the returned cell, and its formula is correct for the rule.
    /// </returns>
    private List<(IXLAreaFormulas Rule, Point? FirstCell)> Split(IXLAreaFormulas rule)
    {
        // The shift changes a formula without relative references in the same way for all cells.
        var references = RelativeReferenceCollector.GetReferences(rule, _changedSheet.Name);
        if (references.Count == 0)
            return [(rule, null)];

        // A rule can have many parts. Compare the references, because a change of the formula for each part is slow.
        var (rowBreaks, columnBreaks) = GetBreaks(references);
        var groups = new List<(ReferenceArea?[] References, bool KeepsReferences, Point FirstCell, List<(int AreaIndex, Area Part)> Parts)>();
        foreach (var (areaIndex, part) in GetParts(rule.Areas))
            AddPart(areaIndex, part);

        if (groups.Count < 2)
            return [(rule, groups.Count == 0 ? null : groups[0].FirstCell)];

        var rules = groups.Skip(1)
            .Select(group => (rule.CreateCopy(JoinParts(group.Parts)), (Point?)group.FirstCell))
            .Prepend((rule, groups[0].FirstCell))
            .ToList();
        rule.SetAreas(JoinParts(groups[0].Parts));
        return rules;

        void AddPart(int areaIndex, Area part)
        {
            Area? removedPiece = null;
            var previousGroup = -1;
            foreach (var cells in GetPieces(part, rowBreaks, columnBreaks))
            {
                // The shift can remove all cells of a piece. The piece stays with the cells beside it, so their area stays complete.
                if (GetShiftedReferences(references, cells, out var keepsReferences) is not { } shiftedReferences)
                {
                    if (previousGroup >= 0)
                        groups[previousGroup].Parts.Add((areaIndex, cells));
                    else
                        removedPiece = removedPiece?.Range(cells) ?? cells;

                    continue;
                }

                var piece = removedPiece is { } removed && CanJoin(removed, cells) ? removed.Range(cells) : cells;
                removedPiece = null;
                var group = groups.FindIndex(group => group.References.SequenceEqual(shiftedReferences));
                if (group == -1)
                {
                    group = groups.Count;
                    groups.Add((shiftedReferences, keepsReferences, cells.FirstPoint, []));
                }
                else if (keepsReferences && !groups[group].KeepsReferences)
                {
                    // The insert moves a reference of the first cell out of the sheet, but the formula of these cells stays complete.
                    groups[group] = (shiftedReferences, true, cells.FirstPoint, groups[group].Parts);
                }

                groups[group].Parts.Add((areaIndex, piece));
                previousGroup = group;
            }
        }
    }

    /// <summary>
    /// Get the first rows and the first columns of the cells that can need a different formula than the cells before them. The
    /// reason is that the shift changes a corner of a reference in a different way.
    /// </summary>
    /// <remarks>
    /// A delete can remove one end of a range, for example of <c>SUM(A1:A9)</c>. Then each row of the rule can need a different formula.
    /// If there are more than <see cref="MaxSingleLines"/> such rows, they use the formula of the first one. A large number of rules
    /// makes the sheet slow.
    /// </remarks>
    private (List<int> Rows, List<int> Columns) GetBreaks(List<RelativeReference> references)
    {
        // The last rows can go out of the sheet. After the last row, a relative reference continues in the first row.
        var changed = _changedArea;
        int[] changedRows = [XLHelper.MinRowNumber, changed.TopRow, changed.BottomRow + 1, XLHelper.MaxRowNumber - changed.Height + 1];
        int[] changedColumns = [XLHelper.MinColumnNumber, changed.LeftColumn, changed.RightColumn + 1, XLHelper.MaxColumnNumber - changed.Width + 1];
        var rows = new SortedSet<int> { changed.TopRow, changed.BottomRow + 1 };
        var columns = new SortedSet<int> { changed.LeftColumn, changed.RightColumn + 1 };
        foreach (var (reference, _) in references)
        {
            if (InsertedArea is null)
            {
                var (first, second) = (reference.First, reference.Second);
                AddSingleLines(rows, first.RowType, first.RowValue, second.RowType, second.RowValue, changed.TopRow, changed.BottomRow, XLHelper.MaxRowNumber);
                AddSingleLines(columns, first.ColumnType, first.ColumnValue, second.ColumnType, second.ColumnValue, changed.LeftColumn, changed.RightColumn, XLHelper.MaxColumnNumber);
            }

            foreach (var corner in new[] { reference.First, reference.Second })
            {
                if (corner.RowType == ReferenceAxisType.Relative)
                    rows.UnionWith(changedRows.Select(row => GetPosition(row - corner.RowValue, XLHelper.MaxRowNumber)));

                if (corner.ColumnType == ReferenceAxisType.Relative)
                    columns.UnionWith(changedColumns.Select(column => GetPosition(column - corner.ColumnValue, XLHelper.MaxColumnNumber)));
            }
        }

        return (rows.ToList(), columns.ToList());

        // Add each line of the rule for which the delete removes only one of the two corners.
        static void AddSingleLines(SortedSet<int> breaks, ReferenceAxisType firstType, int first, ReferenceAxisType secondType, int second, int firstDeleted, int lastDeleted, int maxPosition)
        {
            var areBothRelative = firstType == ReferenceAxisType.Relative && secondType == ReferenceAxisType.Relative;
            var size = lastDeleted - firstDeleted + 1;
            var count = areBothRelative ? Math.Min(size, Math.Abs(second - first)) : size;
            if (count > MaxSingleLines)
                return;

            if (areBothRelative && first > second)
                (first, second) = (second, first);

            for (var i = 0; i < count; ++i)
            {
                if (firstType == ReferenceAxisType.Relative)
                    breaks.Add(GetPosition(lastDeleted - i - first, maxPosition));

                if (secondType == ReferenceAxisType.Relative)
                    breaks.Add(GetPosition(firstDeleted + i - second, maxPosition));
            }
        }

        static int GetPosition(int position, int maxPosition)
        {
            return position < 1 ? position + maxPosition : position > maxPosition ? position - maxPosition : position;
        }
    }

    /// <summary>
    /// Split a part of an area at the breaks.
    /// </summary>
    private static IEnumerable<Area> GetPieces(Area part, List<int> rowBreaks, List<int> columnBreaks)
    {
        foreach (var (left, right) in GetLines(part.LeftColumn, part.RightColumn, columnBreaks))
        {
            foreach (var (top, bottom) in GetLines(part.TopRow, part.BottomRow, rowBreaks))
                yield return new Area(top, left, bottom, right);
        }

        static IEnumerable<(int First, int Last)> GetLines(int first, int last, List<int> breaks)
        {
            foreach (var lineBreak in breaks)
            {
                if (lineBreak <= first)
                    continue;

                if (lineBreak > last)
                    break;

                yield return (first, lineBreak - 1);
                first = lineBreak;
            }

            yield return (first, last);
        }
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
    /// Get the areas of some parts of a rule.
    /// </summary>
    private static XLAreaList JoinParts(List<(int AreaIndex, Area Part)> parts)
    {
        var result = new List<Area>();
        foreach (var areaParts in parts.GroupBy(part => part.AreaIndex, part => part.Part))
        {
            var joinedParts = new List<Area>();
            foreach (var part in areaParts)
            {
                var joined = part;
                var position = joinedParts.Count;

                // The joined part can have the size for one more part. It keeps the place of the first part.
                while (joinedParts.FindIndex(other => CanJoin(other, joined)) is var index and >= 0)
                {
                    joined = joinedParts[index].Range(joined);
                    joinedParts.RemoveAt(index);
                    position = Math.Min(position, index);
                }

                joinedParts.Insert(position, joined);
            }

            result.AddRange(joinedParts);
        }

        return new XLAreaList(result);
    }

    /// <summary>
    /// Do the two parts have the shape of one area?
    /// </summary>
    private static bool CanJoin(Area first, Area second) => first.Range(second).CellCount == first.CellCount + second.CellCount;

    /// <summary>
    /// Get the references that the formulas of a part of a rule need after the shift. They are A1 references for the first cell
    /// of the sheet, so the parts can compare them. The result is null when the shift removes the first cell of the part. An item
    /// is null when a delete removes the cells of the reference.
    /// </summary>
    /// <remarks>The cells of the formula are the same ones as in <see cref="TryShift"/>.</remarks>
    /// <param name="references">The references of the formulas.</param>
    /// <param name="part">The part of the rule.</param>
    /// <param name="keepsReferences">Does the insert keep all references in the sheet?</param>
    private ReferenceArea?[]? GetShiftedReferences(List<RelativeReference> references, Area part, out bool keepsReferences)
    {
        keepsReferences = true;
        var origin = part.FirstPoint;
        if (_shiftPoint(origin) is not { } shiftedOrigin)
            return null;

        var shiftedReferences = new ReferenceArea?[references.Count];
        for (var i = 0; i < shiftedReferences.Length; ++i)
        {
            var oldReference = references[i].Reference.ToA1(origin);
            var reference = references[i].IsOnChangedSheet ? _shiftReference(oldReference) : oldReference;
            var formulaCell = shiftedOrigin;

            // An insert can move a reference out of the sheet. This is no reason for a different formula.
            if (reference is null && InsertedArea is not null)
            {
                (reference, formulaCell) = (oldReference, origin);
                keepsReferences = false;
            }

            // The reference of the same cell for the first cell of the sheet. Two rows can have it on different sides of the edge.
            shiftedReferences[i] = reference?.MoveRelative(XLHelper.MinRowNumber - formulaCell.Row, XLHelper.MinColumnNumber - formulaCell.Column);
        }

        return shiftedReferences;
    }

    /// <summary>
    /// Change the areas and the formulas of a rule.
    /// </summary>
    /// <param name="ruleSheet">The sheet of the rule.</param>
    /// <param name="rule">The rule to change.</param>
    /// <param name="firstCell">The cell whose formula is correct for the rule. Without this cell, the rule uses its first cell that
    /// stays.</param>
    /// <returns><c>false</c> when the rule has no cells after the shift.</returns>
    private bool TryShift(XLWorksheet ruleSheet, IXLAreaFormulas rule, Point? firstCell)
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

        // The shift of the references of a deleted cell gives a wrong result. So first move the formula to a cell that stays.
        if (firstCell is null && _shiftPoint(origin) is null)
            firstCell = _unshiftPoint(shiftedAreas[0].FirstPoint);

        var formulaCell = firstCell ?? origin;
        if (formulaCell != origin)
            rule.MoveFormulas(origin, formulaCell);

        rule.ModifyFormulas(ruleSheet.Name, formulaCell, _refMod);
        if (_shiftPoint(formulaCell) is { } shiftedCell)
        {
            // A split can put another area first. The area of the old first cell stays the first one.
            shiftedAreas = shiftedAreas.WithFirstPoint(shiftedCell);
            var firstPoint = shiftedAreas[0].FirstPoint;

            // An area of full columns keeps its first cell when an insert moves the cells of the column. The formula of this new
            // cell can have a reference that goes to the other side of the sheet. Then the area starts at the moved cells.
            if (InsertedArea is { } insertedArea && insertedArea.Contains(firstPoint) && !CanMoveFormulas(rule, shiftedCell, firstPoint))
            {
                var movedArea = _movesRows
                    ? new Area(insertedArea.BottomRow + 1, firstPoint.Column, shiftedAreas[0].BottomRow, shiftedAreas[0].RightColumn)
                    : new Area(firstPoint.Row, insertedArea.RightColumn + 1, shiftedAreas[0].BottomRow, shiftedAreas[0].RightColumn);
                shiftedAreas = new XLAreaList([movedArea, .. shiftedAreas.Skip(1)]);
                firstPoint = movedArea.FirstPoint;
            }

            if (firstPoint != shiftedCell)
                rule.MoveFormulas(shiftedCell, firstPoint);
        }

        rule.Areas = shiftedAreas;
        return true;
    }

    /// <summary>
    /// Can the formula of a cell move to a different cell without a reference that goes to the other side of the sheet?
    /// </summary>
    private static bool CanMoveFormulas(IXLAreaFormulas rule, Point origin, Point destination)
    {
        rule.Areas = new XLAreaList(new Area(origin));
        return rule.CanMoveFormulas(destination);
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
