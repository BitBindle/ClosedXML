using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The formula that Excel writes to each new row of a table column. The formula changes with the sheet like the formula
    /// of a cell. Its structured references also follow the names of the tables and of the columns.
    /// </summary>
    internal sealed class XLCalculatedColumnFormula
    {
        private readonly XLTableField _field;
        private readonly bool _isArray;

        /// <summary>
        /// The structured references of the formula. The key is the name that replaces the reference in the text.
        /// </summary>
        private readonly Dictionary<string, ColumnReference> _references;

        private string _text;

        /// <summary>
        /// The formula that all data cells have without a change by the user. It is empty if no cell has a formula. It is
        /// <c>null</c> if the cells have different formulas.
        /// </summary>
        private string? _cellText;

        /// <summary>
        /// The cell that the relative references of both texts belong to.
        /// </summary>
        private Point _origin;

        /// <summary>
        /// Must the next shift read the formulas of the data cells again? A shift can remove cells from the column and leave
        /// cells with only one formula. This is not a new formula from the user.
        /// </summary>
        private bool _readCellsAfterShift;

        private XLCalculatedColumnFormula(XLTableField field, Point origin, string text, bool isArray, string? cellText, Dictionary<string, ColumnReference> references)
        {
            _field = field;
            _origin = origin;
            _text = text;
            _isArray = isArray;
            _cellText = cellText;
            _references = references;
        }

        private XLTable Table => _field.OwnerTable;

        /// <summary>
        /// Create the formula of a loaded table. All tables of the workbook must have their columns.
        /// </summary>
        /// <param name="field">The field of the formula.</param>
        /// <param name="text">The A1 formula of the file. Its relative references belong to the first data cell.</param>
        /// <param name="isArray">Is the formula an array formula?</param>
        internal static XLCalculatedColumnFormula Create(XLTableField field, string text, bool isArray)
        {
            var origin = field.FirstDataPoint;
            return Create(field, origin, text, isArray, GetCellText(field.OwnerTable, GetDataRows(field), origin));
        }

        private static XLCalculatedColumnFormula Create(XLTableField field, Point origin, string text, bool isArray, string? cellText)
        {
            var references = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            var boundText = Modify(text, field, origin, new BindVisitor(field.OwnerTable, references));
            return new XLCalculatedColumnFormula(field, origin, boundText, isArray, cellText, references);
        }

        /// <summary>
        /// Get the formula for the field of a copy of the table. The copy has the same cells in a different sheet.
        /// </summary>
        /// <param name="copy">The field of the copy.</param>
        /// <param name="copies">The copies of the tables. The copy of the table is one of them.</param>
        internal XLCalculatedColumnFormula CopyTo(XLTableField copy, XLTableCopies copies)
        {
            var isInOtherWorkbook = copy.OwnerTable.Worksheet.Workbook != Table.Worksheet.Workbook;
            var references = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            var otherReferences = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            foreach (var (name, reference) in _references)
            {
                if (copies.TryGetTable(reference.Table, out var copiedTable))
                    references.Add(name, reference with { Table = copiedTable, Fields = copies.GetFields(reference.Fields) });
                else
                    (isInOtherWorkbook ? otherReferences : references).Add(name, reference);
            }

            // The other workbook does not have these tables. The formula keeps the names, like the formula of a copied cell.
            var text = otherReferences.Count > 0 ? Modify(_text, _field, _origin, new ShowVisitor(otherReferences)) : _text;
            return new XLCalculatedColumnFormula(copy, _origin, text, _isArray, _cellText, references);
        }

        /// <summary>
        /// Change the references after an insert or a delete of cells. Call the method before the table gets its new area.
        /// </summary>
        internal void Shift(XLCellShift shift)
        {
            // The cells already have their new places, but the table has its old area.
            (int First, int Last)? newRows = null;
            var readCells = _readCellsAfterShift && Table.RangeAddress.IsValid;
            _readCellsAfterShift = false;
            if (readCells && GetDataRows(_field) is { } rows && shift.Apply(Table.Area) is { } newTable &&
                shift.Apply(new Area(rows.First, Table.Area.LeftColumn, rows.Last, Table.Area.RightColumn)) is { } newArea)
            {
                // After a delete of the header row, the first data row is the header row.
                var firstRow = Math.Max(newArea.TopRow, Table.ShowHeaderRow ? newTable.TopRow + 1 : newTable.TopRow);
                newRows = firstRow <= newArea.BottomRow ? (firstRow, newArea.BottomRow) : null;
            }

            if (shift.Sheet == Table.Worksheet && Table.RangeAddress.IsValid)
                MoveOriginOutOf(shift);

            var visitor = shift.CreateVisitor();
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);

            // If only a part of the rows moves to the left or to the right, the field stays in its column.
            var isOriginMoved = shift.Sheet == Table.Worksheet && (shift.IsRowShift || !Table.RangeAddress.IsValid || Table.IsMovedBy(shift));
            if (isOriginMoved && shift.Apply(new Area(_origin)) is { } newOrigin)
                _origin = newOrigin.FirstPoint;

            if (readCells)
                ReadCellsAfterRemoval(newRows);
        }

        /// <summary>
        /// Change the formula after the table gets a new area. The area does not have to contain the old origin.
        /// </summary>
        internal void OnResized()
        {
            MoveOriginTo(new Point(_field.FirstDataPoint.Row, _origin.Column));
            ReadCellsAfterRemoval(GetDataRows(_field));
        }

        /// <summary>
        /// Read the formula of the data cells after a change that can remove cells from the column. The cells that stay can
        /// have only one formula. This is not a new formula from the user.
        /// </summary>
        private void ReadCellsAfterRemoval((int First, int Last)? dataRows)
        {
            // The change can also add blank cells. They do not change the formula of the other cells.
            _cellText = GetCellText(Table, dataRows, _origin) ?? _cellText;
        }

        /// <summary>
        /// Change the references after a rename of a sheet or a table, or after a delete of a sheet. A structured reference
        /// gets its names from its table.
        /// </summary>
        internal void ChangeNames(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);
        }

        /// <summary>
        /// Change the names in both texts. The formula of the column gets the other names from its tables and fields. Its text
        /// has only the names that no table or field had when the formula was created.
        /// </summary>
        internal void RenameReferences(XLReferenceRename rename)
        {
            _text = rename.Rename(_text, Table);
            if (_cellText is not null)
                _cellText = rename.Rename(_cellText, Table);
        }

        /// <summary>
        /// Move the formula with its field after a change of the position of the field in the table.
        /// </summary>
        internal void MoveToField()
        {
            MoveOriginTo(new Point(_origin.Row, _field.FirstDataPoint.Column));
        }

        /// <summary>
        /// Get the formula of the column after the changes of the data cells. If the user gave all data cells a new formula,
        /// it is the formula of the column.
        /// </summary>
        /// <param name="isBeforeRemoval">Will a shift follow that can remove cells from the column?</param>
        /// <returns>The formula, or <c>null</c> if the user removed the formulas of all data cells.</returns>
        internal XLCalculatedColumnFormula? ReadCells(bool isBeforeRemoval)
        {
            var formula = this;
            var cellText = GetCellText(Table, GetDataRows(_field), _origin);
            if (cellText is not null && !IsFormulaOfCells(cellText))
            {
                if (cellText.Length == 0)
                    return null;

                var firstCell = Table.Worksheet.Cell(_field.FirstDataPoint.Row, _origin.Column);
                formula = Create(_field, _origin, cellText, firstCell.HasDynamicFormula || firstCell.HasArrayFormula, cellText);
            }

            formula._readCellsAfterShift = isBeforeRemoval;
            return formula;
        }

        private bool IsFormulaOfCells(string cellText)
        {
            return _cellText is not null &&
                   (cellText == _cellText || (cellText.Length > 0 && _cellText.Length > 0 && ToR1C1(cellText) == ToR1C1(_cellText)));

            string ToR1C1(string text) => Convert(text, FormulaConversionType.A1ToR1C1, _origin);
        }

        /// <summary>
        /// Get the A1 formula for the first data cell.
        /// </summary>
        internal (string Text, bool IsArray) GetFormula()
        {
            var firstPoint = _field.FirstDataPoint;
            var text = Modify(MoveText(_text, _origin, firstPoint), _field, firstPoint, new ShowVisitor(_references));
            return (text, _isArray);
        }

        /// <summary>
        /// A delete can remove the cell of the origin, but not the formula. A part of the rows can also move out of the
        /// column. A shift of only some columns moves the origin, but not each cell that the formula uses. Thus use a data
        /// row that the change does not move, or a row that the change does not remove. If a delete removes all data rows, use
        /// a row outside the deleted rows.
        /// </summary>
        private void MoveOriginOutOf(XLCellShift shift)
        {
            if (shift.Area.TopRow > _origin.Row || GetDataRows(_field) is not { } rows)
                return;

            var isRemoved = shift.IsRowShift
                ? !shift.IsInsert && shift.Apply(new Area(_origin)) is null
                : shift.Area.BottomRow >= _origin.Row;
            if (shift.Area.TopRow > rows.First)
                MoveOriginTo(new Point(rows.First, _origin.Column));
            else if (isRemoved && shift.Area.BottomRow < rows.Last)
                MoveOriginTo(new Point(shift.Area.BottomRow + 1, _origin.Column));
            else if (isRemoved && shift.IsRowShift)
                MoveOriginTo(new Point(shift.Area.TopRow > 1 ? shift.Area.TopRow - 1 : shift.Area.BottomRow + 1, _origin.Column));
        }

        /// <summary>
        /// Get the data rows of the table, or <c>null</c> if the table has no data row.
        /// </summary>
        private static (int First, int Last)? GetDataRows(XLTableField field)
        {
            var table = field.OwnerTable;
            var firstRow = field.FirstDataPoint.Row;
            var lastRow = table.ShowTotalsRow ? table.Area.BottomRow - 1 : table.Area.BottomRow;
            return firstRow <= lastRow ? (firstRow, lastRow) : null;
        }

        private void MoveOriginTo(Point newOrigin)
        {
            _text = MoveText(_text, _origin, newOrigin);
            if (_cellText is not null)
                _cellText = MoveText(_cellText, _origin, newOrigin);

            _origin = newOrigin;
        }

        /// <summary>
        /// Get the formula of all data cells in the column of the <paramref name="origin"/>. A change of the columns can
        /// come before the change of the field, so the method does not use the position of the field.
        /// </summary>
        /// <returns>
        /// The formula for the <paramref name="origin"/>. It is empty if no cell has a formula. It is <c>null</c> if the
        /// formulas are different.
        /// </returns>
        private static string? GetCellText(XLTable table, (int First, int Last)? dataRows, Point origin)
        {
            if (dataRows is not { } rows)
                return string.Empty;

            var dataCells = new Area(rows.First, origin.Column, rows.Last, origin.Column);
            var blankCount = dataCells.Height;
            string? firstFormula = null;
            XLRowFormulaPattern? pattern = null;
            using var enumerator = table.Worksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(dataCells);
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is not { } formula)
                    continue;

                --blankCount;
                var point = enumerator.Point;
                if (pattern is not null && pattern.IsMatch(formula.A1, point.Row))
                    continue;

                var formulaR1C1 = Convert(formula.A1, FormulaConversionType.A1ToR1C1, point);
                if (firstFormula is null)
                {
                    firstFormula = formulaR1C1;
                    pattern = CreatePattern(formulaR1C1, point);
                }
                else if (formulaR1C1 != firstFormula)
                {
                    return null;
                }
            }

            if (firstFormula is null)
                return string.Empty;

            return blankCount == 0 ? Convert(firstFormula, FormulaConversionType.R1C1ToA1, origin) : null;

            static XLRowFormulaPattern? CreatePattern(string formulaR1C1, Point point)
            {
                var otherPoint = new Point(point.Row < XLHelper.MaxRowNumber ? point.Row + 1 : point.Row - 1, point.Column);
                return XLRowFormulaPattern.Create(
                    Convert(formulaR1C1, FormulaConversionType.R1C1ToA1, point), point.Row,
                    Convert(formulaR1C1, FormulaConversionType.R1C1ToA1, otherPoint), otherPoint.Row);
            }
        }

        /// <summary>
        /// Get the text that the formula has in a different cell.
        /// </summary>
        private static string MoveText(string text, Point origin, Point newOrigin)
        {
            return origin == newOrigin || text.Length == 0
                ? text
                : Convert(Convert(text, FormulaConversionType.A1ToR1C1, origin), FormulaConversionType.R1C1ToA1, newOrigin);
        }

        private static string Convert(string text, FormulaConversionType type, Point origin)
        {
            try
            {
                return XLCellFormula.GetFormula(text, type, origin);
            }
            catch (ParsingException)
            {
                // The parser cannot find the references of an unparsable formula. The formula stays the same.
                return text;
            }
        }

        private static string Modify(string text, XLTableField field, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            return text.Length == 0 ? text : XLCellFormula.ShiftText(text, field.OwnerTable.Worksheet.Name, origin, visitor);
        }

        /// <summary>
        /// A structured reference to a table or to some of its columns.
        /// </summary>
        /// <param name="Table">The table of the reference.</param>
        /// <param name="HasTable">Does the reference have the name of the table?</param>
        /// <param name="Rows">The rows of the reference.</param>
        /// <param name="HasColumns">Does the reference have columns? The table can have lost them.</param>
        /// <param name="Fields">The columns of the reference.</param>
        private sealed record ColumnReference(XLTable Table, bool HasTable, StructuredReferenceArea Rows, bool HasColumns, IReadOnlyList<XLTableField> Fields)
        {
            /// <summary>
            /// Get the first and the last column that the table still has.
            /// </summary>
            /// <returns><c>false</c> if the workbook does not have the table or all columns of the reference.</returns>
            internal bool TryGetColumns(out string firstColumn, out string lastColumn)
            {
                firstColumn = lastColumn = string.Empty;
                var isInWorkbook = !Table.Worksheet.IsDeleted && Table.Worksheet.Tables.TryGetTable(Table.Name, out var table) && table == Table;
                if (!isInWorkbook || !Table.RangeAddress.IsValid)
                    return false;

                if (!HasColumns)
                    return true;

                if (Fields.FirstOrDefault(Table.HasField) is not { } firstField)
                    return false;

                firstColumn = firstField.Name;
                lastColumn = Fields.Last(Table.HasField).Name;
                return true;
            }
        }

        /// <summary>
        /// Replaces the structured references with names. No insert or delete changes a name.
        /// </summary>
        private sealed class BindVisitor : CopyVisitor
        {
            private readonly XLTable _table;
            private readonly Dictionary<string, ColumnReference> _references;
            private int _lastNameNumber;

            internal BindVisitor(XLTable table, Dictionary<string, ColumnReference> references)
            {
                _table = table;
                _references = references;
            }

            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return Replace(ctx, range, _table, false, area, firstColumn, lastColumn);
            }

            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                var name = table.ToString();
                XLTable? referencedTable = XLHelper.NameComparer.Equals(name, _table.Name) ? _table : null;
                if (referencedTable is null && !_table.Worksheet.Workbook.TryGetTable(name, out referencedTable))
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                return Replace(ctx, range, referencedTable, true, area, firstColumn, lastColumn);
            }

            private TransformedSymbol Replace(ModContext ctx, SymbolRange range, XLTable table, bool hasTable, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                if (table.GetFieldsBetween(firstColumn.ToString(), lastColumn.ToString()) is not { } fields)
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                // The formula can have a defined name with the same text.
                string name;
                do
                {
                    name = $"_ClosedXML.Column.{++_lastNameNumber}";
                } while (ctx.Formula.Contains(name, StringComparison.OrdinalIgnoreCase));

                _references.Add(name, new ColumnReference(table, hasTable, area, fields.Count > 0, fields));
                return TransformedSymbol.ToText(ctx.Formula, range, name);
            }
        }

        /// <summary>
        /// Replaces the names with the structured references.
        /// </summary>
        private sealed class ShowVisitor : ColumnReferenceVisitor
        {
            private readonly Dictionary<string, ColumnReference> _references;

            internal ShowVisitor(Dictionary<string, ColumnReference> references)
            {
                _references = references;
            }

            public override TransformedSymbol Name(ModContext ctx, SymbolRange range, ReadOnlySpan<char> name)
            {
                if (!_references.TryGetValue(name.ToString(), out var reference))
                    return base.Name(ctx, range, name);

                if (!reference.TryGetColumns(out var firstColumn, out var lastColumn))
                    return TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);

                return reference.HasTable
                    ? base.StructureReference(ctx, range, reference.Table.Name, reference.Rows, firstColumn, lastColumn)
                    : base.StructureReference(ctx, range, reference.Rows, firstColumn, lastColumn);
            }
        }
    }
}
