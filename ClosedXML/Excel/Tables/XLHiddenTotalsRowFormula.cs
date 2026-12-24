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
                    // A table that ends at the last row of the sheet has no rows below.
                    if (table.ShowTotalsRow || !table.RangeAddress.IsValid || IsPlaceOfCopy(table) || table.Area.BottomRow == XLHelper.MaxRowNumber)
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
        /// A reference that included the totals row before the delete of that row. If the table ends at the last row of the
        /// sheet, the row of the hidden totals row is not in the sheet. Thus the rows are numbers, and only
        /// <see cref="GetArea"/> makes an area of them.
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

            private int HiddenRows => Table.ShowTotalsRow ? 0 : 1;

            private int TotalsRow => Table.Area.BottomRow + HiddenRows;

            internal static TotalsRowReference Create(ReferenceArea reference, bool hasSheet, XLTable table)
            {
                return new TotalsRowReference(reference, hasSheet, table).WithShownRows(reference.ToAreaFromA1(), table.Area);
            }

            internal TotalsRowReference Shift(XLCellShift shift)
            {
                if (IsDeleted || shift.Sheet != Table.Worksheet || !Table.RangeAddress.IsValid)
                    return this;

                // The table can have more columns after a resize.
                var (firstRow, lastRow) = GetShownRows();
                var reference = Kind == RowKind.Wide ? WithShownRows(firstRow, lastRow, LeftColumn, RightColumn, Table.Area) : this;
                return shift.IsRowShift ? reference.ShiftRows(shift) : reference.ShiftColumns(shift);
            }

            /// <summary>
            /// Get the text of the reference.
            /// </summary>
            /// <param name="showHiddenRow">
            /// If true, a hidden totals row gets the row that it has when it appears again. If false, a reference to a
            /// hidden totals row is an error, like the reference of a cell.
            /// </param>
            internal string GetText(bool showHiddenRow)
            {
                var isHidden = Kind == RowKind.Totals && !Table.ShowTotalsRow && !showHiddenRow;
                if (IsDeleted || isHidden || !Table.RangeAddress.IsValid)
                    return XLHelper.RefError;

                var (firstRow, lastRow) = GetShownRows();
                return GetArea(firstRow, lastRow) is { } area
                    ? Reference.WithArea(area).GetDisplayStringA1(HasSheet ? Table.Worksheet.Name : null)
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
                        var above = FirstRow is { } firstRow ? ShiftArea(shift, firstRow, Math.Max(firstRow, rowAbove)) : null;
                        var below = LastRow is { } lastRow ? ShiftArea(shift, Math.Min(lastRow, rowBelow), lastRow) : null;
                        return this with { FirstRow = above?.TopRow, LastRow = below?.BottomRow };

                    case RowKind.Wide:
                        // The hide of the totals row deletes only the cells of the table. A delete of the row that has the
                        // number of the hidden totals row does not remove the cells of the totals row.
                        // The reference of a table copy can have other rows than the totals row. It changes like the reference of a cell.
                        var refersToTotalsRow = FirstRow <= TotalsRow && LastRow >= TotalsRow;
                        var includesTotalsRow = refersToTotalsRow && shift.Area.TopRow <= TotalsRow && shift.Area.BottomRow >= TotalsRow;
                        var isPartial = shift.Area.LeftColumn > LeftColumn || shift.Area.RightColumn < RightColumn;
                        if (isPartial && (includesTotalsRow || LastRow > XLHelper.MaxRowNumber))
                            return this;

                        // The delete of all rows of the reference in only some columns removes these columns.
                        var wideArea = ShiftArea(shift, FirstRow ?? TotalsRow, LastRow ?? TotalsRow);

                        // The totals row goes with the table, also out of the sheet. The reference still includes it.
                        var movesTable = shift.Area.LeftColumn <= Table.Area.LeftColumn && shift.Area.RightColumn >= Table.Area.RightColumn;
                        if (refersToTotalsRow && !isPartial && movesTable && GetNewTotalsRow(shift) is { } newTotalsRow)
                            return this with { FirstRow = wideArea?.TopRow ?? newTotalsRow, LastRow = Math.Max(wideArea?.BottomRow ?? newTotalsRow, newTotalsRow) };

                        if (wideArea is { } newWideArea)
                            return WithRows(newWideArea) with { LeftColumn = newWideArea.LeftColumn, RightColumn = newWideArea.RightColumn };

                        return includesTotalsRow ? this : this with { IsDeleted = true };

                    default:
                        var (firstOtherRow, lastOtherRow) = (FirstRow ?? TotalsRow, LastRow ?? TotalsRow);
                        return ShiftArea(shift, firstOtherRow, lastOtherRow) is { } area ? WithRows(area) : this with { IsDeleted = true };
                }
            }

            /// <summary>
            /// Get the totals row after a change that moves all columns of the table. It is after the last row of the sheet if
            /// the sheet has no space for it. It is <c>null</c> if the table goes away.
            /// </summary>
            private int? GetNewTotalsRow(XLCellShift shift)
            {
                if (shift.Apply(Table.Area) is not { } newTableArea)
                    return null;

                var isInSheet = Table.ShowTotalsRow && shift.Apply(Table.Area.SliceFromBottom(1)) is not null;
                return isInSheet ? newTableArea.BottomRow : newTableArea.BottomRow + 1;
            }

            private TotalsRowReference ShiftColumns(XLCellShift shift)
            {
                // Use the rows that the change has in a sheet with the totals row. A change of all rows of the table also
                // moves the cells of the totals row.
                var tableArea = Table.Area;
                var area = shift.Area;
                var topRow = area.TopRow > tableArea.BottomRow ? area.TopRow + HiddenRows : area.TopRow;
                var includesTotalsRow = area.BottomRow > tableArea.BottomRow || (area.BottomRow == tableArea.BottomRow && area.TopRow <= tableArea.TopRow);
                var bottomRow = includesTotalsRow ? area.BottomRow + HiddenRows : area.BottomRow;

                var (firstRow, lastRow) = GetShownRows();
                var (leftColumn, rightColumn) = (LeftColumn, RightColumn);
                if (topRow <= lastRow && bottomRow >= firstRow)
                {
                    // The result does not depend on the position of the rows. If the reference has a row after the last row of
                    // the sheet, move all rows up.
                    var rowsUp = Math.Max(lastRow - XLHelper.MaxRowNumber, 0);
                    var movedShift = shift with { Area = new Area(MoveUp(Math.Max(topRow, firstRow)), area.LeftColumn, MoveUp(Math.Min(bottomRow, lastRow)), area.RightColumn) };
                    if (movedShift.Apply(new Area(MoveUp(firstRow), leftColumn, MoveUp(lastRow), rightColumn)) is not { } movedArea)
                        return this with { IsDeleted = true };

                    // The first row of the sheet can not move up.
                    firstRow = movedArea.TopRow == MoveUp(firstRow) ? firstRow : movedArea.TopRow + rowsUp;
                    lastRow = movedArea.BottomRow + rowsUp;
                    (leftColumn, rightColumn) = (movedArea.LeftColumn, movedArea.RightColumn);

                    int MoveUp(int row) => Math.Max(row - rowsUp, XLHelper.MinRowNumber);
                }

                return shift.Apply(tableArea) is { } newTableArea
                    ? WithShownRows(firstRow, lastRow, leftColumn, rightColumn, newTableArea)
                    : this with { IsDeleted = true };
            }

            /// <summary>
            /// Get the cells of the rows. The area has only rows of the sheet. It is <c>null</c> if the sheet has none of them.
            /// </summary>
            private Area? GetArea(int firstRow, int lastRow)
            {
                lastRow = Math.Min(lastRow, XLHelper.MaxRowNumber);
                return firstRow <= lastRow ? new Area(firstRow, LeftColumn, lastRow, RightColumn) : null;
            }

            private Area? ShiftArea(XLCellShift shift, int firstRow, int lastRow)
            {
                return GetArea(firstRow, lastRow) is { } area ? shift.Apply(area) : null;
            }

            /// <summary>
            /// Get the rows of the reference in a sheet with the totals row. A row can be after the last row of the sheet.
            /// </summary>
            private (int FirstRow, int LastRow) GetShownRows()
            {
                var totalsRow = TotalsRow;
                if (Kind == RowKind.Totals)
                    return (Math.Min(FirstRow ?? totalsRow, totalsRow), Math.Max(LastRow + HiddenRows ?? totalsRow, totalsRow));

                var movedRows = Kind == RowKind.Other && FirstRow >= totalsRow ? HiddenRows : 0;
                return ((FirstRow ?? totalsRow) + movedRows, (LastRow ?? totalsRow) + movedRows);
            }

            private TotalsRowReference WithRows(Area area) => this with { FirstRow = area.TopRow, LastRow = area.BottomRow };

            /// <summary>
            /// Get the reference with an area of a sheet with the totals row.
            /// </summary>
            private TotalsRowReference WithShownRows(Area area, Area tableArea)
            {
                return WithShownRows(area.TopRow, area.BottomRow, area.LeftColumn, area.RightColumn, tableArea);
            }

            private TotalsRowReference WithShownRows(int firstRow, int lastRow, int leftColumn, int rightColumn, Area tableArea)
            {
                var reference = this with { LeftColumn = leftColumn, RightColumn = rightColumn, FirstRow = firstRow, LastRow = lastRow };
                if (leftColumn < tableArea.LeftColumn || rightColumn > tableArea.RightColumn)
                    return reference with { Kind = RowKind.Wide };

                var totalsRow = TotalsRow;
                if (lastRow < totalsRow)
                    return reference with { Kind = RowKind.Other };

                if (firstRow > totalsRow)
                    return reference with { Kind = RowKind.Other, FirstRow = firstRow - HiddenRows, LastRow = lastRow - HiddenRows };

                return reference with
                {
                    Kind = RowKind.Totals,
                    FirstRow = firstRow < totalsRow ? firstRow : null,
                    LastRow = lastRow > totalsRow ? lastRow - HiddenRows : null,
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
