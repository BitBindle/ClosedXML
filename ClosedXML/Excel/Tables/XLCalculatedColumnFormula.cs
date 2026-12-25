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
        /// The formula that the cells had after the load, or <c>null</c> if no cell had a formula.
        /// </summary>
        private string? _cellText;

        /// <summary>
        /// The cell that the relative references of both texts belong to.
        /// </summary>
        private Point _origin;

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
            var references = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            var boundText = Modify(text, field, origin, new BindVisitor(field.OwnerTable, references));
            return new XLCalculatedColumnFormula(field, origin, boundText, isArray, GetCellText(field, origin), references);
        }

        /// <summary>
        /// Get the formula for the field of a copy of the table. The copy has the same cells in a different sheet.
        /// </summary>
        /// <param name="copy">The field of the copy.</param>
        /// <param name="copiedTables">The tables of the sheet and their copies. The copy of the table is one of them.</param>
        internal XLCalculatedColumnFormula CopyTo(XLTableField copy, IReadOnlyDictionary<XLTable, XLTable> copiedTables)
        {
            var isInOtherWorkbook = copy.OwnerTable.Worksheet.Workbook != Table.Worksheet.Workbook;
            var references = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            var otherReferences = new Dictionary<string, ColumnReference>(XLHelper.NameComparer);
            foreach (var (name, reference) in _references)
            {
                if (copiedTables.TryGetValue(reference.Table, out var copiedTable))
                    references.Add(name, reference.WithTable(copiedTable));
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
            if (shift.Sheet == Table.Worksheet && Table.RangeAddress.IsValid)
                MoveOriginOutOf(shift);

            var visitor = shift.CreateVisitor();
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);

            if (shift.Sheet == Table.Worksheet && shift.Apply(new Area(_origin)) is { } newOrigin)
                _origin = newOrigin.FirstPoint;
        }

        /// <summary>
        /// Change the name of a sheet or a table. A structured reference gets its names from its table.
        /// </summary>
        internal void Rename(RenameRefModVisitor visitor)
        {
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);
        }

        /// <summary>
        /// Do the data cells still have the formula of the load? The result is also <c>true</c>, if they had no formula and
        /// have none now.
        /// </summary>
        /// <param name="formulaR1C1">The formula of all data cells. It is empty if they have no formula.</param>
        internal bool IsFormulaOfCells(string formulaR1C1)
        {
            return _cellText is null ? formulaR1C1.Length == 0 : formulaR1C1 == Convert(_cellText, FormulaConversionType.A1ToR1C1, _origin);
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
        /// column. Thus use a data row that the change does not remove.
        /// </summary>
        private void MoveOriginOutOf(XLCellShift shift)
        {
            var isRemoved = shift.IsRowShift
                ? !shift.IsInsert && shift.Apply(new Area(_origin)) is null
                : shift.Area.TopRow <= _origin.Row && shift.Area.BottomRow >= _origin.Row;
            if (!isRemoved)
                return;

            var area = Table.Area;
            var firstRow = _field.FirstDataPoint.Row;
            var lastRow = Table.ShowTotalsRow ? area.BottomRow - 1 : area.BottomRow;
            int? row = shift.Area.TopRow > firstRow ? firstRow : shift.Area.BottomRow < lastRow ? shift.Area.BottomRow + 1 : null;
            if (row is null)
                return;

            var newOrigin = new Point(row.Value, _origin.Column);
            _text = MoveText(_text, _origin, newOrigin);
            if (_cellText is not null)
                _cellText = MoveText(_cellText, _origin, newOrigin);

            _origin = newOrigin;
        }

        private static string? GetCellText(XLTableField field, Point origin)
        {
            var table = field.OwnerTable;
            var lastRow = table.ShowTotalsRow ? table.Area.BottomRow - 1 : table.Area.BottomRow;
            if (lastRow < origin.Row)
                return null;

            var formulas = table.Worksheet.Internals.CellsCollection.FormulaSlice;
            using var enumerator = formulas.GetForwardEnumerator(new Area(origin, new Point(lastRow, origin.Column)));
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is { } formula)
                    return MoveText(formula.A1, enumerator.Point, origin);
            }

            return null;
        }

        /// <summary>
        /// Get the text that the formula has in a different cell.
        /// </summary>
        private static string MoveText(string text, Point origin, Point newOrigin)
        {
            return origin == newOrigin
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
            return XLCellFormula.ShiftText(text, field.OwnerTable.Worksheet.Name, origin, visitor);
        }

        /// <summary>
        /// A structured reference to a table or to some of its columns.
        /// </summary>
        /// <param name="Table">The table of the reference.</param>
        /// <param name="HasTable">Does the reference have the name of the table?</param>
        /// <param name="Rows">The rows of the reference.</param>
        /// <param name="Fields">The columns of the reference. The list is empty if the reference has no column.</param>
        private sealed record ColumnReference(XLTable Table, bool HasTable, StructuredReferenceArea Rows, IReadOnlyList<XLTableField> Fields)
        {
            internal ColumnReference WithTable(XLTable copy)
            {
                var fields = Table.Fields.ToList();
                var copiedFields = copy.Fields.ToList();
                return this with { Table = copy, Fields = Fields.Where(fields.Contains).Select(field => copiedFields[fields.IndexOf(field)]).ToList() };
            }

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

                if (Fields.Count == 0)
                    return true;

                var tableFields = Table.Fields.ToHashSet();
                var fields = Fields.Where(tableFields.Contains).ToList();
                if (fields.Count == 0)
                    return false;

                firstColumn = fields[0].Name;
                lastColumn = fields[^1].Name;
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

                _references.Add(name, new ColumnReference(table, hasTable, area, fields));
                return TransformedSymbol.ToText(ctx.Formula, range, name);
            }
        }

        /// <summary>
        /// Replaces the names with the structured references.
        /// </summary>
        private sealed class ShowVisitor : CopyVisitor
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
