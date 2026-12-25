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
    /// can also swap their names. Each reference stays at its column. If a reference cannot have the new name, or if the table
    /// loses the field, the reference becomes <c>#REF!</c>. A different field can get the old name later.
    /// </summary>
    internal sealed class XLFieldRename
    {
        private readonly XLTable _table;

        /// <summary>
        /// The name that a formula uses for the table. It is <c>null</c> if the name means a table of a different sheet.
        /// </summary>
        private readonly string? _tableName;

        /// <summary>
        /// The new name of each old name. It is <c>null</c> if the reference becomes <c>#REF!</c>.
        /// </summary>
        private readonly Dictionary<string, string?> _newNames;

        /// <summary>
        /// The texts of the old names in a formula. It is <c>null</c> if the search cannot find each text that means the name.
        /// </summary>
        private readonly SearchValues<string>? _oldNames;

        /// <summary>
        /// The columns of the sheet whose total has a function and the current name of its field. The table wrote the formula.
        /// </summary>
        private readonly HashSet<int> _columnsWithNewTotal;

        /// <summary>
        /// The new texts of the parsed formulas. The cells of a column often have the same text.
        /// </summary>
        private readonly Dictionary<(string Formula, bool IsInTable), string> _renamedFormulas = new();

        /// <param name="table">The table of the fields. The fields already have their new names.</param>
        /// <param name="renamedFields">The renamed fields and their old names. The field is <c>null</c> if the table lost it.</param>
        /// <param name="isAfterCalculation">
        /// Do the totals with a function still have the old names? If a reference cannot have the old or the new name, the table
        /// already wrote the total. See <see cref="XLTableField.SetNameAfterCalculation"/>.
        /// </param>
        internal XLFieldRename(XLTable table, IReadOnlyCollection<(XLTableField? Field, string OldName)> renamedFields, bool isAfterCalculation)
        {
            _table = table;
            _tableName = table.Worksheet.Workbook.TryGetTable(table.Name, out var tableOfName) && tableOfName == table ? table.Name : null;
            _newNames = renamedFields.ToDictionary(
                x => x.OldName,
                x => x.Field is not null && ColumnReferenceVisitor.CanReferTo(x.Field.LastReadName) ? x.Field.LastReadName : null,
                StringComparer.CurrentCultureIgnoreCase);
            _oldNames = _newNames.Keys.All(static name => Ascii.IsValid(name))
                ? SearchValues.Create(_newNames.Keys.Select(ColumnReferenceVisitor.QuoteName).ToArray(), StringComparison.OrdinalIgnoreCase)
                : null;

            var fieldsWithoutReferences = renamedFields.Where(x => !ColumnReferenceVisitor.CanReferTo(x.OldName)).Select(x => x.Field).ToHashSet();
            KeepsResults = isAfterCalculation && fieldsWithoutReferences.Count == 0 && !_newNames.ContainsValue(null);
            _columnsWithNewTotal = table.FieldsWithFunction
                .Where(field => !isAfterCalculation || fieldsWithoutReferences.Contains(field) || !ColumnReferenceVisitor.CanReferTo(field.LastReadName))
                .Select(field => table.Area.LeftColumn + field.Index)
                .ToHashSet();
        }

        /// <summary>
        /// Do the formulas with the new names have the same results as before? After a calculation, only a name that a reference
        /// cannot have changes a result.
        /// </summary>
        internal bool KeepsResults { get; }

        /// <summary>
        /// Is the cell a total whose formula already has the new names?
        /// </summary>
        internal bool HasNewTotal(XLWorksheet sheet, Point point) => IsInTable(sheet, point) && point.Row == _table.Area.BottomRow && _columnsWithNewTotal.Contains(point.Column);

        /// <summary>
        /// Get the formula of a cell or of a rule with the new names.
        /// </summary>
        /// <param name="formula">The A1 formula.</param>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="point">The cell of the formula.</param>
        internal string Rename(string formula, XLWorksheet sheet, Point point) => Rename(formula, IsInTable(sheet, point));

        /// <summary>
        /// Get the formula that a table keeps for its cells with the new names.
        /// </summary>
        internal string Rename(string formula, XLTable table) => Rename(formula, table == _table);

        /// <summary>
        /// Get the formula without a cell with the new names, for example the formula of a defined name.
        /// </summary>
        internal string Rename(string formula) => Rename(formula, false);

        private bool IsInTable(XLWorksheet sheet, Point point) => sheet == _table.Worksheet && _table.RangeAddress.IsValid && _table.Area.Contains(point);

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
                if (!isInTable || !TryRename(ref firstColumn, ref lastColumn, out var isLost))
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                return isLost
                    ? TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError)
                    : base.StructureReference(ctx, range, area, firstColumn, lastColumn);
            }

            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                if (!table.Equals(rename._tableName, StringComparison.OrdinalIgnoreCase) || !TryRename(ref firstColumn, ref lastColumn, out var isLost))
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                return isLost
                    ? TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError)
                    : base.StructureReference(ctx, range, table, area, firstColumn, lastColumn);
            }

            /// <param name="firstColumn">The name of the first column.</param>
            /// <param name="lastColumn">The name of the last column.</param>
            /// <param name="isLost">Can the reference not have the new name of a column?</param>
            private bool TryRename(ref ReadOnlySpan<char> firstColumn, ref ReadOnlySpan<char> lastColumn, out bool isLost)
            {
                var newNames = rename._newNames.GetAlternateLookup<ReadOnlySpan<char>>();
                var isFirstRenamed = newNames.TryGetValue(firstColumn, out var newFirstColumn);
                var isLastRenamed = newNames.TryGetValue(lastColumn, out var newLastColumn);
                isLost = (isFirstRenamed && newFirstColumn is null) || (isLastRenamed && newLastColumn is null);
                if (isFirstRenamed)
                    firstColumn = newFirstColumn;

                if (isLastRenamed)
                    lastColumn = newLastColumn;

                return isFirstRenamed || isLastRenamed;
            }
        }
    }
}
