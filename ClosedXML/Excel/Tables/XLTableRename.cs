using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// New names of tables. A structured reference without the name of a table stays the same.
    /// </summary>
    internal sealed class XLTableRename : XLStructuredReferenceRename
    {
        private readonly Dictionary<string, string> _newNames;
        private readonly HashSet<string> _usedNames;

        /// <summary>
        /// The old names and the new names.
        /// </summary>
        private readonly SearchValues<string> _allNames;

        private readonly IReadOnlyCollection<XLTable> _otherTables;

        /// <param name="newNames">The new names. The key is the old name. The formulas get all names in one pass.</param>
        /// <param name="otherTables">
        /// The other tables with an old name. A file can have equal names. The totals of these tables keep the name.
        /// </param>
        internal XLTableRename(IReadOnlyDictionary<string, string> newNames, IReadOnlyCollection<XLTable>? otherTables = null)
        {
            _otherTables = otherTables ?? [];
            _newNames = new Dictionary<string, string>(newNames, XLTables.NameComparer);
            _usedNames = new HashSet<string>(newNames.Values, XLTables.NameComparer);
            _allNames = SearchValues.Create(newNames.Keys.Concat(newNames.Values).ToArray(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Did a formula have a new name before the rename? Such a formula had the error <c>#REF!</c> until now.
        /// </summary>
        internal bool HasFormulaWithNewName { get; private set; }

        internal override bool KeepsResults => true;

        internal override bool KeepsFormula(XLWorksheet sheet, Point point) => _otherTables.Any(table => table.IsTotalWithFunction(sheet, point));

        /// <summary>
        /// Get the new name of a table. The method gives <c>false</c> if the name does not change.
        /// </summary>
        internal bool TryGetNewName(string name, [NotNullWhen(true)] out string? newName) => _newNames.TryGetValue(name, out newName);

        protected override bool CanHaveOldName(string formula, bool isInTable) => formula.AsSpan().ContainsAny(_allNames);

        protected override CopyVisitor CreateVisitor(bool isInTable) => new RenameVisitor(this);

        private sealed class RenameVisitor(XLTableRename rename) : ColumnKeepingVisitor
        {
            public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                if (rename._newNames.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(table, out var newName))
                {
                    // The text after the name stays the same.
                    var columns = ctx.Formula.AsSpan(range.Start + table.Length, range.End - range.Start - table.Length);
                    return TransformedSymbol.ToText(ctx.Formula, range, string.Concat(newName, columns));
                }

                if (rename._usedNames.GetAlternateLookup<ReadOnlySpan<char>>().Contains(table))
                    rename.HasFormulaWithNewName = true;

                return TransformedSymbol.CopyOriginal(ctx.Formula, range);
            }
        }
    }
}
