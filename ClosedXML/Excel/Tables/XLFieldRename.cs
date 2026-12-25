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
    /// the old name and gets the error <c>#REF!</c>. The text with the new name can mean a different column. If a different field
    /// gets the old name in the same change, the reference becomes <c>#REF!</c>.
    /// </summary>
    internal sealed class XLFieldRename : XLReferenceRename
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
        /// The columns of the sheet whose total has a function. The rename of the field already wrote its formula.
        /// </summary>
        private readonly HashSet<int> _columnsWithNewTotal;

        /// <param name="table">The table of the fields. The fields already have their new names.</param>
        /// <param name="renamedFields">The renamed fields and their old names.</param>
        internal XLFieldRename(XLTable table, IReadOnlyCollection<(XLTableField Field, string OldName)> renamedFields)
        {
            _table = table;
            _tableName = table.IsTableOfName() ? table.Name : null;
            _newNames = renamedFields
                .Select(x => (x.OldName, NewName: ColumnReferenceVisitor.CanReferTo(x.Field.LastReadName) ? x.Field.LastReadName : null))
                .Where(x => x.NewName is not null || table.HasFieldName(x.OldName))
                .ToDictionary(x => x.OldName, x => x.NewName, StringComparer.CurrentCultureIgnoreCase);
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

        /// <inheritdoc/>
        internal override bool HasNewTotal(XLWorksheet sheet, Point point)
        {
            return IsInTable(sheet, point) && point.Row == _table.Area.BottomRow && _columnsWithNewTotal.Contains(point.Column);
        }

        protected override bool IsInTable(XLWorksheet sheet, Point point)
        {
            return sheet == _table.Worksheet && _table.RangeAddress.IsValid && _table.Area.Contains(point);
        }

        protected override bool IsTable(XLTable table) => table == _table;

        protected override bool CanHaveOldName(string formula, bool isInTable)
        {
            // Only a cell of the table can omit its name.
            if (!isInTable && (_tableName is null || !formula.Contains(_tableName, StringComparison.OrdinalIgnoreCase)))
                return false;

            // Different characters can mean the same name in the language of the user, but not in a text with only ASCII characters.
            return _oldNames is null || !Ascii.IsValid(formula) || formula.AsSpan().ContainsAny(_oldNames);
        }

        protected override CopyVisitor CreateVisitor(bool isInTable) => new RenameVisitor(this, isInTable);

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
