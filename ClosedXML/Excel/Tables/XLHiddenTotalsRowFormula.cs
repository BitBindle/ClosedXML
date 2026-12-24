using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The custom formula of a totals cell that the sheet does not have now. The formula changes with the sheet like the
    /// formula of a cell. Its references to the totals row refer to the new totals row when the row appears again.
    /// </summary>
    internal sealed class XLHiddenTotalsRowFormula
    {
        private readonly XLTable _table;

        /// <summary>
        /// The formula of the deleted cell. It gives the type of the formula.
        /// </summary>
        private readonly XLCellFormula _formula;

        /// <summary>
        /// The references that include the totals row. The key is the name that replaces the reference in the text.
        /// </summary>
        private readonly Dictionary<string, TotalsRowReference> _references;

        private string _text;

        private XLHiddenTotalsRowFormula(XLTable table, XLCellFormula formula, Dictionary<string, TotalsRowReference> references, string text)
        {
            _table = table;
            _formula = formula;
            _references = references;
            _text = text;
        }

        /// <summary>
        /// Keep the formula of a totals cell. Call the method before the delete of the cell.
        /// </summary>
        /// <param name="table">The table that shows the totals row.</param>
        /// <param name="totalsCell">A cell of the totals row.</param>
        /// <returns>The formula, or <c>null</c> if the cell has no formula.</returns>
        internal static XLHiddenTotalsRowFormula? Create(XLTable table, XLCell totalsCell)
        {
            if (totalsCell.Formula is not { Type: FormulaType.Normal or FormulaType.Array } formula)
                return null;

            var references = new Dictionary<string, TotalsRowReference>(XLHelper.NameComparer);
            var text = Modify(formula.A1, table, new HideVisitor(table, references));
            return new XLHiddenTotalsRowFormula(table, formula, references, text);
        }

        /// <summary>
        /// Get the formula for the copy of the table, like the copy of a cell. A reference without a sheet name refers to
        /// the sheet of the copy. A reference with a sheet name keeps the name.
        /// </summary>
        internal XLHiddenTotalsRowFormula CopyTo(XLTable copy)
        {
            var text = _text;
            var references = new Dictionary<string, TotalsRowReference>(XLHelper.NameComparer);
            var otherWorkbookReferences = new Dictionary<string, TotalsRowReference>(XLHelper.NameComparer);
            var isInOtherWorkbook = copy.Worksheet.Workbook != _table.Worksheet.Workbook;
            foreach (var (name, reference) in _references)
            {
                if (!reference.HasSheet || (isInOtherWorkbook && IsPlaceOfCopy(reference.Table)))
                    references.Add(name, reference with { Table = copy });
                else if (!isInOtherWorkbook)
                    references.Add(name, reference);
                else
                    otherWorkbookReferences.Add(name, reference);
            }

            if (isInOtherWorkbook)
            {
                // The sheets with these names in the other workbook have no hidden totals row. Thus the references get the
                // rows that they have when the table shows the totals row. The visitor changes only references with a sheet
                // name. After a copy in the workbook, a reference can belong to the table of a different sheet.
                var tables = otherWorkbookReferences.Values.Select(reference => reference.Table).Append(_table).Distinct();
                foreach (var table in tables)
                {
                    if (table.ShowTotalsRow || !table.RangeAddress.IsValid || IsPlaceOfCopy(table))
                        continue;

                    var totalsRow = new SheetArea(table.Worksheet.Name, table.Area.SliceFromBottom(1).ShiftRows(1));
                    text = XLCellFormula.ShiftText(text, string.Empty, new Point(1, 1), new ReferenceShiftOnInsertRefModVisitor(totalsRow, true));
                }

                text = Modify(text, _table, new ShowVisitor(otherWorkbookReferences, true));
            }

            return new XLHiddenTotalsRowFormula(copy, _formula, references, text);

            // In the other workbook, the sheet name of this table then refers to the copy.
            bool IsPlaceOfCopy(XLTable table)
            {
                return XLHelper.SheetNameEquals(table.Worksheet.Name, copy.Worksheet.Name) && table.RangeAddress.IsValid && table.Area == copy.Area;
            }
        }

        /// <summary>
        /// Change the references after an insert or a delete of cells. Call the method before the table gets its new area.
        /// </summary>
        internal void Shift(XLCellShift shift)
        {
            _text = Modify(_text, _table, shift.CreateVisitor());
            foreach (var (name, reference) in _references.ToList())
                _references[name] = reference.Shift(shift);
        }

        /// <summary>
        /// Change the name of a sheet or a table. The references to a totals row get the name from the sheet of their table.
        /// </summary>
        internal void Rename(RenameRefModVisitor visitor)
        {
            _text = Modify(_text, _table, visitor);
        }

        /// <summary>
        /// Write the formula to the cell of the new totals row.
        /// </summary>
        internal void WriteTo(XLCell totalsCell)
        {
            var text = Modify(_text, _table, new ShowVisitor(_references, false));
            if (_formula.Type == FormulaType.Array)
                totalsCell.Worksheet.SetArrayFormula(XLCellFormula.Array(text, new Area(totalsCell.Point), _formula.AlwaysCalculateArray));
            else if (_formula.IsDynamic)
                totalsCell.WriteDynamicFormulaA1(text);
            else
                totalsCell.WriteFormulaA1(text);
        }

        // The text is an A1 formula, thus its references do not need the position of the cell.
        private static string Modify(string text, XLTable table, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            return XLCellFormula.ShiftText(text, table.Worksheet.Name, new Point(1, 1), visitor);
        }

        /// <summary>
        /// How the rows of a reference relate to the totals row.
        /// </summary>
        private enum RowKind
        {
            /// <summary>
            /// The reference includes the totals row. It follows that row, also when the table gets rows without a move of cells.
            /// </summary>
            Totals,

            /// <summary>
            /// The reference has columns outside the table. The hide of the totals row does not move the cells of these
            /// columns. Thus the reference has the same rows with and without the totals row.
            /// </summary>
            Wide,

            /// <summary>
            /// The reference has only rows above or below the totals row, because a change removed the other rows.
            /// </summary>
            Other,
        }

        /// <summary>
        /// A reference that included the totals row before the delete of that row.
        /// </summary>
        /// <param name="Reference">The original reference. It has the absolute and relative axes.</param>
        /// <param name="HasSheet">Does the reference have a sheet name?</param>
        /// <param name="Table">
        /// The table with the totals row. It is a different table after a copy of a reference with a sheet name.
        /// </param>
        private sealed record TotalsRowReference(ReferenceArea Reference, bool HasSheet, XLTable Table)
        {
            private RowKind Kind { get; init; }

            private int LeftColumn { get; init; }

            private int RightColumn { get; init; }

            /// <summary>
            /// The first row in the sheet. For <see cref="RowKind.Totals"/>, it is <c>null</c> if no row is above the totals row.
            /// </summary>
            private int? FirstRow { get; init; }

            /// <summary>
            /// The last row in the sheet. For <see cref="RowKind.Totals"/>, it is <c>null</c> if no row is below the totals row.
            /// </summary>
            private int? LastRow { get; init; }

            private bool IsDeleted { get; init; }

            /// <summary>
            /// Did a delete remove the totals row and the cells of the reference in it? Only <see cref="RowKind.Wide"/> uses
            /// it. The rows are then only the other rows of the reference. They are <c>null</c> if no other row is left.
            /// </summary>
            private bool HasDeletedTotalsRow { get; init; }

            private int HiddenRows => Table.ShowTotalsRow ? 0 : 1;

            private int TotalsRow => Table.Area.BottomRow + HiddenRows;

            internal static TotalsRowReference Create(ReferenceArea reference, bool hasSheet, XLTable table)
            {
                return new TotalsRowReference(reference, hasSheet, table).WithShownArea(reference.ToAreaFromA1(), table.Area);
            }

            internal TotalsRowReference Shift(XLCellShift shift)
            {
                if (IsDeleted || shift.Sheet != Table.Worksheet || !Table.RangeAddress.IsValid)
                    return this;

                // The table can have more columns after a resize.
                var reference = this;
                if (HasDeletedTotalsRow && !Table.ShowTotalsRow)
                    reference = WithoutOtherColumns();
                else if (Kind == RowKind.Wide)
                    reference = WithShownArea(GetShownArea(), Table.Area);

                return shift.IsRowShift ? reference.ShiftRows(shift) : reference.ShiftColumns(shift);
            }

            /// <summary>
            /// Get the text of the reference.
            /// </summary>
            /// <param name="showHiddenRow">
            /// If true, a hidden totals row gets the row that it has when it appears again. If false, the reference has only
            /// the cells of the sheet, like the reference of a cell. A reference to only a hidden totals row is an error.
            /// </param>
            internal string GetText(bool showHiddenRow)
            {
                if (IsDeleted || !Table.RangeAddress.IsValid)
                    return XLHelper.RefError;

                var area = showHiddenRow || Table.ShowTotalsRow ? GetShownArea() : GetAreaWithoutTotalsRow();
                return area is not null
                    ? Reference.WithArea(area.Value).GetDisplayStringA1(HasSheet ? Table.Worksheet.Name : null)
                    : XLHelper.RefError;
            }

            private TotalsRowReference ShiftRows(XLCellShift shift)
            {
                switch (Kind)
                {
                    case RowKind.Totals:
                        // The totals row itself needs no change, because it is always the last row of the table.
                        var rowAbove = TotalsRow - 1;
                        var rowBelow = Table.Area.BottomRow + 1;
                        var above = FirstRow is { } firstRow ? shift.Apply(new Area(firstRow, LeftColumn, Math.Max(firstRow, rowAbove), RightColumn)) : null;
                        var below = LastRow is { } lastRow ? shift.Apply(new Area(Math.Min(lastRow, rowBelow), LeftColumn, lastRow, RightColumn)) : null;
                        return this with { FirstRow = above?.TopRow, LastRow = below?.BottomRow };

                    case RowKind.Wide:
                        // The hide of the totals row deletes only the cells of the table. A delete of the row that has the
                        // number of the hidden totals row does not remove the cells of the totals row.
                        // The reference of a table copy can have other rows than the totals row. It changes like the reference of a cell.
                        var refersToTotalsRow = FirstRow <= TotalsRow && LastRow >= TotalsRow;
                        var includesTotalsRow = refersToTotalsRow && shift.Area.TopRow <= TotalsRow && shift.Area.BottomRow >= TotalsRow;
                        var isPartial = shift.Area.LeftColumn > LeftColumn || shift.Area.RightColumn < RightColumn;
                        if (!HasDeletedTotalsRow && includesTotalsRow && isPartial)
                            return this;

                        // The delete removes the shown totals row and the cells of the reference in it, so the reference
                        // follows the new totals row. A delete of only some columns of the table does not remove the row.
                        var includesTableColumns = shift.Area.LeftColumn <= Table.Area.LeftColumn && shift.Area.RightColumn >= Table.Area.RightColumn;
                        if (HasDeletedTotalsRow || (includesTotalsRow && includesTableColumns && Table.ShowTotalsRow && !shift.IsInsert))
                            return ShiftOtherRows(shift);

                        // The delete of all rows of the reference in only some columns removes these columns.
                        if (shift.Apply(GetSheetArea()) is { } wideArea)
                            return WithRows(wideArea) with { LeftColumn = wideArea.LeftColumn, RightColumn = wideArea.RightColumn };

                        // An insert can leave no space for the totals row below the table.
                        return refersToTotalsRow && shift.Apply(Table.Area)?.BottomRow + HiddenRows is { } newTotalsRow and <= XLHelper.MaxRowNumber
                            ? this with { FirstRow = newTotalsRow, LastRow = newTotalsRow }
                            : this with { IsDeleted = true };

                    default:
                        return shift.Apply(GetSheetArea()) is { } area ? WithRows(area) : this with { IsDeleted = true };
                }
            }

            /// <summary>
            /// Get the reference after the delete of the totals row. The other rows change like the rows of a cell formula.
            /// </summary>
            private TotalsRowReference ShiftOtherRows(XLCellShift shift)
            {
                var hasOtherRows = FirstRow is not null;
                return hasOtherRows && shift.Apply(GetSheetArea()) is { } area
                    ? WithRows(area) with { LeftColumn = area.LeftColumn, RightColumn = area.RightColumn, HasDeletedTotalsRow = true }
                    : this with { FirstRow = null, LastRow = null, HasDeletedTotalsRow = true };
            }

            /// <summary>
            /// Change the kind of the reference after the delete of the totals row, if it has no column outside the table.
            /// </summary>
            private TotalsRowReference WithoutOtherColumns()
            {
                if (LeftColumn < Table.Area.LeftColumn || RightColumn > Table.Area.RightColumn)
                    return this;

                return this with
                {
                    Kind = RowKind.Totals,
                    HasDeletedTotalsRow = false,
                    FirstRow = FirstRow < TotalsRow ? FirstRow : null,
                    LastRow = LastRow >= TotalsRow ? LastRow : null,
                };
            }

            private TotalsRowReference ShiftColumns(XLCellShift shift)
            {
                // A sheet without space for the hidden totals row has no area with its rows. After a delete of the totals row,
                // the reference has only its other rows. In these cases, only the columns change.
                if (HasDeletedTotalsRow || (Kind != RowKind.Wide && Math.Max(TotalsRow, LastRow + HiddenRows ?? 0) > XLHelper.MaxRowNumber))
                {
                    return shift.Apply(GetShownArea()) is { } newArea
                        ? this with { LeftColumn = newArea.LeftColumn, RightColumn = newArea.RightColumn }
                        : this with { IsDeleted = true };
                }

                // Use the area that the change has in a sheet with the totals row. A change of all rows of the table also
                // moves the cells of the totals row.
                var tableArea = Table.Area;
                var area = shift.Area;
                var topRow = area.TopRow > tableArea.BottomRow ? area.TopRow + HiddenRows : area.TopRow;
                var includesTotalsRow = area.BottomRow > tableArea.BottomRow || (area.BottomRow == tableArea.BottomRow && area.TopRow <= tableArea.TopRow);
                var bottomRow = includesTotalsRow ? Math.Min(area.BottomRow + HiddenRows, XLHelper.MaxRowNumber) : area.BottomRow;
                var shownShift = shift with { Area = new Area(Math.Min(topRow, bottomRow), area.LeftColumn, bottomRow, area.RightColumn) };

                return shownShift.Apply(GetShownArea()) is { } shownArea && shift.Apply(tableArea) is { } newTableArea
                    ? WithShownArea(shownArea, newTableArea)
                    : this with { IsDeleted = true };
            }

            private Area GetSheetArea() => new(FirstRow ?? TotalsRow, LeftColumn, LastRow ?? TotalsRow, RightColumn);

            /// <summary>
            /// Get the area of the reference in a sheet with the totals row. It ends at the last row of the sheet if the sheet
            /// has no space for the totals row.
            /// </summary>
            private Area GetShownArea()
            {
                var totalsRow = TotalsRow;
                if (Kind == RowKind.Wide && !HasDeletedTotalsRow)
                    return GetSheetArea();

                if (Kind == RowKind.Other && FirstRow < totalsRow)
                    return GetSheetArea();

                // A new totals row does not move the cells outside the table.
                var movedRows = Kind == RowKind.Wide ? 0 : HiddenRows;
                var topRow = Kind == RowKind.Other ? FirstRow + movedRows ?? totalsRow : Math.Min(FirstRow ?? totalsRow, totalsRow);
                var bottomRow = Math.Max(LastRow + movedRows ?? totalsRow, totalsRow);
                return new Area(Math.Min(topRow, XLHelper.MaxRowNumber), LeftColumn, Math.Min(bottomRow, XLHelper.MaxRowNumber), RightColumn);
            }

            /// <summary>
            /// Get the area of the reference in a sheet with a hidden totals row.
            /// </summary>
            /// <returns><c>null</c> if the reference has only the totals row.</returns>
            private Area? GetAreaWithoutTotalsRow()
            {
                if (Kind != RowKind.Totals && !HasDeletedTotalsRow)
                    return GetSheetArea();

                if (FirstRow is null && LastRow is null)
                    return null;

                if (Kind == RowKind.Wide)
                    return GetSheetArea();

                // The first row below the table has the number of the hidden totals row.
                var bottomRow = LastRow ?? TotalsRow - 1;
                return new Area(Math.Min(FirstRow ?? TotalsRow, bottomRow), LeftColumn, bottomRow, RightColumn);
            }

            private TotalsRowReference WithRows(Area area) => this with { FirstRow = area.TopRow, LastRow = area.BottomRow };

            /// <summary>
            /// Get the reference with an area of a sheet with the totals row.
            /// </summary>
            private TotalsRowReference WithShownArea(Area area, Area tableArea)
            {
                var reference = this with { LeftColumn = area.LeftColumn, RightColumn = area.RightColumn, HasDeletedTotalsRow = false };
                if (area.LeftColumn < tableArea.LeftColumn || area.RightColumn > tableArea.RightColumn)
                    return reference.WithRows(area) with { Kind = RowKind.Wide };

                var totalsRow = TotalsRow;
                if (area.BottomRow < totalsRow)
                    return reference.WithRows(area) with { Kind = RowKind.Other };

                if (area.TopRow > totalsRow)
                    return reference.WithRows(area.ShiftRows(-HiddenRows)) with { Kind = RowKind.Other };

                return reference with
                {
                    Kind = RowKind.Totals,
                    FirstRow = area.TopRow < totalsRow ? area.TopRow : null,
                    LastRow = area.BottomRow > totalsRow ? area.BottomRow - HiddenRows : null,
                };
            }
        }

        /// <summary>
        /// Replaces the references that include the totals row with names. No insert or delete changes a name.
        /// </summary>
        private sealed class HideVisitor : CopyVisitor
        {
            private readonly XLTable _table;
            private readonly Dictionary<string, TotalsRowReference> _references;
            private int _lastNameNumber;

            internal HideVisitor(XLTable table, Dictionary<string, TotalsRowReference> references)
            {
                _table = table;
                _references = references;
            }

            public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
            {
                return Replace(ctx, range, reference, false);
            }

            public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
            {
                return XLHelper.SheetNameEquals(sheet, ctx.Sheet)
                    ? Replace(ctx, range, reference, true)
                    : base.SheetReference(ctx, range, sheet, reference);
            }

            private TransformedSymbol Replace(ModContext ctx, SymbolRange range, ReferenceArea reference, bool hasSheet)
            {
                if (reference.IsColumnSpan() || reference.IsRowSpan() || reference.ToAreaFromA1().Intersect(_table.Area.SliceFromBottom(1)) is null)
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                // The formula can have a defined name with the same text.
                string name;
                do
                {
                    name = $"_ClosedXML.TotalsRow.{++_lastNameNumber}";
                } while (ctx.Formula.Contains(name, StringComparison.OrdinalIgnoreCase));

                _references.Add(name, TotalsRowReference.Create(reference, hasSheet, _table));
                return TransformedSymbol.ToText(ctx.Formula, range, name);
            }
        }

        /// <summary>
        /// Replaces the names with the references to the totals row.
        /// </summary>
        private sealed class ShowVisitor : CopyVisitor
        {
            private readonly Dictionary<string, TotalsRowReference> _references;
            private readonly bool _showHiddenRow;

            internal ShowVisitor(Dictionary<string, TotalsRowReference> references, bool showHiddenRow)
            {
                _references = references;
                _showHiddenRow = showHiddenRow;
            }

            public override TransformedSymbol Name(ModContext ctx, SymbolRange range, ReadOnlySpan<char> name)
            {
                return _references.TryGetValue(name.ToString(), out var reference)
                    ? TransformedSymbol.ToText(ctx.Formula, range, reference.GetText(_showHiddenRow))
                    : base.Name(ctx, range, name);
            }

            public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
            {
                // The spill of a removed reference is the error, not the error and a spill operator.
                if (operation == UnaryOperation.SpillRange && arg.AsSpan().SequenceEqual(XLHelper.RefError))
                    return TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);

                return base.Unary(ctx, range, operation, arg);
            }
        }
    }
}
