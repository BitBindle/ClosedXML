using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

/// <summary>
/// A new name of a defined name. A formula gets the new name if its old name means this defined name. A sheet can have a different
/// defined name with the same text.
/// </summary>
internal sealed class XLNameRename : XLReferenceRename
{
    /// <summary>
    /// Is the old name also the name of a function? A call in a formula then uses the function.
    /// </summary>
    private readonly bool _isFunction;

    /// <summary>
    /// The sheet of the defined name, or <c>null</c> for the scope of the workbook.
    /// </summary>
    private readonly string? _scope;

    /// <summary>
    /// The sheets that have a different defined name with the old name.
    /// </summary>
    private readonly HashSet<string> _sheetsWithOldName;

    /// <summary>
    /// The new texts of the parsed formulas. The cells of a column often have the same text.
    /// </summary>
    private readonly Dictionary<(string Formula, bool MeansName), string> _renamedFormulas = new();

    /// <param name="workbook">The workbook. It already has the new name.</param>
    /// <param name="scope">The sheet of the defined name, or <c>null</c> for the scope of the workbook.</param>
    /// <param name="oldName">The old name.</param>
    /// <param name="newName">The new name.</param>
    internal XLNameRename(XLWorkbook workbook, XLWorksheet? scope, string oldName, string newName)
    {
        OldName = oldName;
        NewName = newName;
        _isFunction = workbook.CalcEngine.HasFunction(oldName) || FunctionNames.IsFunction(oldName);
        _scope = scope?.Name;

        // An older change of a drawing uses the names of the sheets at the time of the change, so keep only the names.
        _sheetsWithOldName = workbook.WorksheetsInternal
            .Where<XLWorksheet>(sheet => sheet.DefinedNames.TryGetScopedValue(oldName, out _))
            .Select(static sheet => sheet.Name)
            .Concat(workbook.UnsupportedSheets.Where(sheet => sheet.DefinedNames.TryGetScopedValue(oldName, out _)).Select(static sheet => sheet.Name))
            .ToHashSet(XLHelper.SheetComparer);
    }

    internal string OldName { get; }

    internal string NewName { get; }

    /// <summary>
    /// Has the defined name the scope of the workbook?
    /// </summary>
    internal bool IsInWorkbookScope => _scope is null;

    /// <remarks>
    /// A sheet can already have its own defined name with the new text, and then a formula of this sheet has a different result.
    /// The collection of the names calculates the formulas with the old or the new name again.
    /// </remarks>
    internal override bool KeepsResults => true;

    internal override bool KeepsFormula(XLWorksheet sheet, Point point) => false;

    internal override string Rename(string formula, XLWorksheet sheet, Point point) => Rename(formula, sheet.Name);

    internal override string Rename(string formula, XLTable table) => Rename(formula, table.Worksheet.Name);

    internal override string Rename(string formula, string? sheetName)
    {
        // Most formulas do not have the name, so do not parse them.
        if (!formula.Contains(OldName, StringComparison.OrdinalIgnoreCase))
            return formula;

        var meansName = MeansName(sheetName);
        if (!_renamedFormulas.TryGetValue((formula, meansName), out var renamedFormula))
        {
            // The visitor does not use the cell of the formula.
            renamedFormula = XLCellFormula.ShiftText(formula, string.Empty, new Point(1, 1), new RenameVisitor(this, meansName));
            _renamedFormulas.Add((formula, meansName), renamedFormula);
        }

        return renamedFormula;
    }

    /// <summary>
    /// Is the old name in a formula of the sheet this defined name?
    /// </summary>
    private bool MeansName(string? sheetName)
    {
        return _scope is null
            ? sheetName is null || !_sheetsWithOldName.Contains(sheetName)
            : XLHelper.SheetComparer.Equals(sheetName, _scope);
    }

    /// <param name="rename">The new name.</param>
    /// <param name="meansName">Is the old name without a sheet this defined name?</param>
    private sealed class RenameVisitor(XLNameRename rename, bool meansName) : ColumnKeepingVisitor
    {
        public override TransformedSymbol Name(ModContext ctx, SymbolRange range, ReadOnlySpan<char> name)
        {
            return meansName && IsOldName(name)
                ? TransformedSymbol.ToText(ctx.Formula, range, rename.NewName)
                : base.Name(ctx, range, name);
        }

        public override TransformedSymbol SheetName(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
        {
            return base.SheetName(ctx, range, sheet, GetNewName(sheet, name));
        }

        public override TransformedSymbol ExternalName(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> name)
        {
            return base.ExternalName(ctx, range, workbookIndex, IsOldNameOfWorkbook(workbookIndex, name) ? rename.NewName : name);
        }

        public override TransformedSymbol ExternalFunction(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> arguments)
        {
            return base.ExternalFunction(ctx, range, workbookIndex, IsOldNameOfWorkbook(workbookIndex, functionName) ? rename.NewName : functionName, arguments);
        }

        public override TransformedSymbol Function(ModContext ctx, SymbolRange range, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> arguments)
        {
            // A defined name can be a lambda.
            var isRenamed = meansName && !rename._isFunction && IsOldName(functionName);
            return base.Function(ctx, range, isRenamed ? rename.NewName : functionName, arguments);
        }

        public override TransformedSymbol Function(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<TransformedSymbol> arguments)
        {
            return base.Function(ctx, range, sheetName, rename._isFunction ? functionName : GetNewName(sheetName, functionName), arguments);
        }

        private ReadOnlySpan<char> GetNewName(ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
        {
            return IsOldName(name) && rename.MeansName(sheet.ToString()) ? rename.NewName : name;
        }

        /// <summary>
        /// Is the text the old name in a reference to a workbook? The number 0 is this workbook, and the name has its scope.
        /// </summary>
        private bool IsOldNameOfWorkbook(int workbookIndex, ReadOnlySpan<char> name)
        {
            return workbookIndex == 0 && rename.IsInWorkbookScope && IsOldName(name);
        }

        private bool IsOldName(ReadOnlySpan<char> name) => name.Equals(rename.OldName, StringComparison.OrdinalIgnoreCase);
    }
}
