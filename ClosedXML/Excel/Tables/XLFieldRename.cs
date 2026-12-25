using System;
using System.Buffers;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// New names of the fields of one table. The structured references of all formulas get all names in one pass, so two fields
    /// can also swap their names. Each reference stays at its column. If a reference cannot have the new name, the formula keeps
    /// the old name and gets the error <c>#REF!</c>. The text with the new name can mean a different column.
    /// </summary>
    internal sealed class XLFieldRename
    {
        private readonly XLTable _table;

        /// <summary>
        /// The name that a formula uses for the table. It is <c>null</c> if the name means a table of a different sheet.
        /// </summary>
        private readonly string? _tableName;

        private readonly Dictionary<string, string> _newNames;

        /// <summary>
        /// The texts of the old names in a formula. It is <c>null</c> if the search cannot find each text that means the name.
        /// </summary>
        private readonly SearchValues<string>? _oldNames;

        /// <summary>
        /// The columns of the sheet whose total has a function. The rename of the field already wrote its formula.
        /// </summary>
        private readonly HashSet<int> _columnsWithNewTotal;

        /// <summary>
        /// The new texts of the parsed formulas. The cells of a column often have the same text.
        /// </summary>
        private readonly Dictionary<(string Formula, bool IsInTable), string> _renamedFormulas = new();

        /// <param name="table">The table of the fields. The fields already have their new names.</param>
        /// <param name="renamedFields">The renamed fields and their old names.</param>
        internal XLFieldRename(XLTable table, IReadOnlyCollection<(XLTableField Field, string OldName)> renamedFields)
        {
            _table = table;
            _tableName = table.Worksheet.Workbook.TryGetTable(table.Name, out var tableOfName) && tableOfName == table ? table.Name : null;
            _newNames = renamedFields
                .Where(x => ColumnReferenceVisitor.CanReferTo(x.Field.LastReadName))
                .ToDictionary(x => x.OldName, x => x.Field.LastReadName, StringComparer.CurrentCultureIgnoreCase);
            _oldNames = _newNames.Keys.All(static name => Ascii.IsValid(name))
                ? SearchValues.Create(_newNames.Keys.Select(ColumnReferenceVisitor.QuoteName).ToArray(), StringComparison.OrdinalIgnoreCase)
                : null;
            _columnsWithNewTotal = !table.ShowTotalsRow || !table.RangeAddress.IsValid
                ? []
                : renamedFields
                    .Where(x => x.Field.TotalsRowFunction is not (XLTotalsRowFunction.None or XLTotalsRowFunction.Custom))
                    .Select(x => table.Area.LeftColumn + x.Field.Index)
                    .ToHashSet();
        }

        /// <summary>
        /// Get the formula of a cell or of a rule with the new names.
        /// </summary>
        /// <param name="formula">The A1 formula.</param>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="point">The cell of the formula.</param>
        internal string Rename(string formula, XLWorksheet sheet, Point point)
        {
            var isInTable = sheet == _table.Worksheet && _table.RangeAddress.IsValid && _table.Area.Contains(point);
            if (isInTable && point.Row == _table.Area.BottomRow && _columnsWithNewTotal.Contains(point.Column))
                return formula;

            return Rename(formula, isInTable);
        }

        /// <summary>
        /// Get the formula that a table keeps for its cells with the new names.
        /// </summary>
        internal string Rename(string formula, XLTable table) => Rename(formula, table == _table);

        /// <summary>
        /// Get the formula without a cell with the new names, for example the formula of a defined name.
        /// </summary>
        internal string Rename(string formula) => Rename(formula, false);

        private string Rename(string formula, bool isInTable)
        {
            // Most formulas do not use the table, so do not parse them. Only a cell of the table can omit its name.
            if (!formula.Contains('[') || (!isInTable && (_tableName is null || !formula.Contains(_tableName, StringComparison.OrdinalIgnoreCase))))
                return formula;

            // Different characters can mean the same name in the language of the user, but not in a text with only ASCII characters.
            if (_oldNames is not null && Ascii.IsValid(formula) && !formula.AsSpan().ContainsAny(_oldNames))
                return formula;

            if (!_renamedFormulas.TryGetValue((formula, isInTable), out var renamedFormula))
            {
                // The visitor does not use the cell of the formula.
                renamedFormula = XLCellFormula.ShiftText(formula, string.Empty, new Point(1, 1), new RenameVisitor(this, isInTable));
                _renamedFormulas.Add((formula, isInTable), renamedFormula);
            }

            return renamedFormula;
        }

        private sealed class RenameVisitor(XLFieldRename rename, bool isInTable) : ColumnReferenceVisitor
        {
            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return isInTable && TryRename(ref firstColumn, ref lastColumn)
                    ? base.StructureReference(ctx, range, area, firstColumn, lastColumn)
                    : TransformedSymbol.CopyOriginal(ctx.Formula, range);
            }

            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return table.Equals(rename._tableName, StringComparison.OrdinalIgnoreCase) && TryRename(ref firstColumn, ref lastColumn)
                    ? base.StructureReference(ctx, range, table, area, firstColumn, lastColumn)
                    : TransformedSymbol.CopyOriginal(ctx.Formula, range);
            }

            private bool TryRename(ref ReadOnlySpan<char> firstColumn, ref ReadOnlySpan<char> lastColumn)
            {
                var newNames = rename._newNames.GetAlternateLookup<ReadOnlySpan<char>>();
                var isRenamed = false;
                if (newNames.TryGetValue(firstColumn, out var newFirstColumn))
                {
                    firstColumn = newFirstColumn;
                    isRenamed = true;
                }

                if (newNames.TryGetValue(lastColumn, out var newLastColumn))
                {
                    lastColumn = newLastColumn;
                    isRenamed = true;
                }

                return isRenamed;
            }
        }
    }
}
