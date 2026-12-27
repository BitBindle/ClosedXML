using System;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The custom formula of a totals cell that the sheet does not have now. The formula changes with the sheet like the
    /// formula of a cell, as in Excel. Thus a reference to the deleted totals row becomes an error.
    /// </summary>
    internal sealed class XLHiddenTotalsRowFormula
    {
        private readonly XLTable _table;

        /// <summary>
        /// The formula of the deleted cell. It gives the type of the formula.
        /// </summary>
        private readonly XLCellFormula _formula;

        private string _text;

        private XLHiddenTotalsRowFormula(XLTable table, XLCellFormula formula, string text)
        {
            _table = table;
            _formula = formula;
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
            return totalsCell.Formula is { Type: FormulaType.Normal or FormulaType.Array } formula
                ? new XLHiddenTotalsRowFormula(table, formula, formula.A1)
                : null;
        }

        /// <summary>
        /// Get the formula for the copy of the table, like the copy of a cell. A reference without a sheet name refers to
        /// the sheet of the copy. A reference with a sheet name keeps the name.
        /// </summary>
        internal XLHiddenTotalsRowFormula CopyTo(XLTable copy)
        {
            return new XLHiddenTotalsRowFormula(copy, _formula, _table.Worksheet.Workbook.GetFormulaForCopy(_text, copy.Worksheet.Workbook));
        }

        /// <summary>
        /// Change the references after an insert or a delete of cells.
        /// </summary>
        internal void Shift(XLCellShift shift) => Modify(shift.CreateVisitor());

        /// <summary>
        /// Change the references after a rename, a move or a delete of a sheet, or after a new name of a copied table.
        /// </summary>
        internal void ChangeNames(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor) => Modify(visitor);

        /// <summary>
        /// Change the names of the tables, of the fields and of the defined names.
        /// </summary>
        internal void RenameReferences(XLReferenceRename rename) => _text = rename.Rename(_text, _table);

        /// <summary>
        /// Change the references after a move of the totals row to a different row. The references to the row follow it.
        /// </summary>
        /// <param name="tableArea">The area of the table with the old totals row.</param>
        /// <param name="newTotalsRow">The new row number of the totals row.</param>
        /// <param name="delete">The delete of the old totals row. It is <c>null</c> when the insert moves this row down.</param>
        /// <param name="insert">The insert of the new totals row. It comes after the delete.</param>
        internal void MoveTotalsRow(Area tableArea, int newTotalsRow, XLCellShift? delete, XLCellShift insert)
        {
            Modify(new MoveVisitor(tableArea, newTotalsRow, delete, insert));
        }

        /// <summary>
        /// Write the name of the table in the structured references that omit it.
        /// </summary>
        /// <returns>Did the formula change?</returns>
        internal bool TryAddTableName()
        {
            var oldText = _text;
            if (oldText.Contains('['))
                Modify(new TableNameVisitor(_table.Name));

            return _text != oldText;
        }

        /// <summary>
        /// Write the formula to the cell of the new totals row.
        /// </summary>
        internal void WriteTo(XLCell totalsCell)
        {
            if (_formula.Type == FormulaType.Array)
                totalsCell.Worksheet.SetArrayFormula(XLCellFormula.Array(_text, new Area(totalsCell.Point), _formula.AlwaysCalculateArray));
            else if (_formula.IsDynamic)
                totalsCell.WriteDynamicFormulaA1(_text);
            else
                totalsCell.WriteFormulaA1(_text);
        }

        // The text is an A1 formula, thus its references do not need the position of the cell.
        private void Modify(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            if (SheetRangeEndVisitor.CanChange(visitor, _text))
                _text = XLCellFormula.ShiftText(_text, _table.Worksheet.Name, new Point(1, 1), visitor);
        }

        private sealed class TableNameVisitor(string tableName) : ColumnReferenceVisitor
        {
            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return TransformedSymbol.ToText(ctx.Formula, range, string.Concat(tableName, ctx.Formula.AsSpan(range.Start, range.End - range.Start)));
            }

            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return TransformedSymbol.CopyOriginal(ctx.Formula, range);
            }
        }

        /// <summary>
        /// Changes the references to the sheet of the table when the totals row moves.
        /// </summary>
        private sealed class MoveVisitor : ColumnKeepingVisitor
        {
            private readonly Area _tableArea;
            private readonly int _newTotalsRow;
            private readonly XLCellShift? _delete;
            private readonly XLCellShift _insert;

            internal MoveVisitor(Area tableArea, int newTotalsRow, XLCellShift? delete, XLCellShift insert)
            {
                _tableArea = tableArea;
                _newTotalsRow = newTotalsRow;
                _delete = delete;
                _insert = insert;
            }

            public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
            {
                return Move(ctx, range, reference, null);
            }

            public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
            {
                return XLHelper.SheetNameEquals(sheet, ctx.Sheet)
                    ? Move(ctx, range, reference, ctx.Sheet)
                    : base.SheetReference(ctx, range, sheet, reference);
            }

            public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
            {
                // The spill of a removed reference is the error, not the error and a spill operator.
                if (operation == UnaryOperation.SpillRange && arg.AsSpan().SequenceEqual(XLHelper.RefError))
                    return FormulaTransformation.ReplaceUnary(ctx, range, XLHelper.RefError);

                return base.Unary(ctx, range, operation, arg);
            }

            private TransformedSymbol Move(ModContext ctx, SymbolRange range, ReferenceArea reference, string? sheet)
            {
                if (reference.IsColumnSpan() || reference.IsRowSpan())
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                var area = reference.ToAreaFromA1();
                if (Move(area) is not { } newArea)
                    return TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);

                return newArea == area
                    ? TransformedSymbol.CopyOriginal(ctx.Formula, range)
                    : TransformedSymbol.ToText(ctx.Formula, range, reference.WithArea(newArea).GetDisplayStringA1(sheet));
            }

            private Area? Move(Area area)
            {
                var totalsRow = _tableArea.BottomRow;
                if (area.TopRow > totalsRow || area.BottomRow < totalsRow)
                    return Shift(area);

                // The delete removes only the cells in the table columns. The insert can have more columns.
                if (area.LeftColumn < _tableArea.LeftColumn || area.RightColumn > _tableArea.RightColumn)
                    return _insert.Apply(area);

                // The first or the last row of the reference stays the totals row.
                var topRow = _newTotalsRow;
                if (area.TopRow < totalsRow && Shift(WithRows(area, area.TopRow, totalsRow - 1)) is { } rowsAbove)
                    topRow = Math.Min(rowsAbove.TopRow, topRow);

                var bottomRow = _newTotalsRow;
                if (area.BottomRow > totalsRow && Shift(WithRows(area, totalsRow + 1, area.BottomRow)) is { } rowsBelow)
                    bottomRow = Math.Max(rowsBelow.BottomRow, bottomRow);

                return WithRows(area, topRow, bottomRow);
            }

            private Area? Shift(Area area)
            {
                var shifted = _delete is { } delete ? delete.Apply(area) : area;
                return shifted is { } remaining ? _insert.Apply(remaining) : null;
            }

            private static Area WithRows(Area area, int topRow, int bottomRow) => new(topRow, area.LeftColumn, bottomRow, area.RightColumn);
        }
    }
}
