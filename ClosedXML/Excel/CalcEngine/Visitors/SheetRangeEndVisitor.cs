using ClosedXML.Parser;
using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for a change of a sheet that can be the first or the last sheet of a 3D reference. If the 3D reference loses this
/// sheet, the next sheet between its ends replaces it, as in Excel.
/// </summary>
internal abstract class SheetRangeEndVisitor : ColumnKeepingVisitor
{
    /// <summary>
    /// The names of all sheets in the order of the workbook before the change.
    /// </summary>
    private readonly List<(string Name, int Position, bool IsWorksheet)> _sheets;

    private readonly int _changedIndex;

    /// <param name="changedSheet">The sheet before the change. The workbook must have it.</param>
    private protected SheetRangeEndVisitor(XLWorksheet changedSheet)
    {
        ChangedSheetName = changedSheet.Name;
        NameInFormula = ChangedSheetName.Replace("'", "''");

        var workbook = changedSheet.Workbook;
        _sheets = workbook.WorksheetsInternal.Select<XLWorksheet, (string Name, int Position, bool IsWorksheet)>(static sheet => (sheet.Name, sheet.Position, true))
            .Concat(workbook.UnsupportedSheets.Select(static sheet => (sheet.Name, sheet.Position, IsWorksheet: false)))
            .OrderBy(static sheet => sheet.Position)
            .ToList();
        _changedIndex = GetIndex(ChangedSheetName);
    }

    /// <summary>
    /// The name of the changed sheet.
    /// </summary>
    internal string ChangedSheetName { get; }

    /// <summary>
    /// The name of the changed sheet in a formula. A quoted name has two apostrophes for each apostrophe.
    /// </summary>
    private protected string NameInFormula { get; }

    /// <summary>
    /// Can the visitor change a formula with these references?
    /// </summary>
    internal virtual bool IsUsedBy(FormulaReferences references) => references.ContainsSheetRangeEnd(ChangedSheetName);

    /// <summary>
    /// Can the visitor change the formula? The check is faster than the parser, but it can also find a different use of a name.
    /// </summary>
    internal virtual bool CanChange(string formula) => formula.Contains(NameInFormula, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Can the change of a workbook change the formula? A visitor for a different change needs the parser for each formula.
    /// </summary>
    internal static bool CanChange(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> change, string formula)
    {
        return change is not SheetRangeEndVisitor visitor || visitor.CanChange(formula);
    }

    public override TransformedSymbol Reference3D(ModContext ctx, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        var isFirstChanged = IsChangedSheet(firstSheet);
        if (!isFirstChanged && !IsChangedSheet(lastSheet))
            return base.Reference3D(ctx, range, firstSheet, lastSheet, reference);

        var otherEnd = isFirstChanged ? lastSheet : firstSheet;
        var otherIndex = GetIndex(otherEnd);
        if (KeepsEnd(_sheets[_changedIndex].Position, otherIndex < 0 ? null : _sheets[otherIndex].Position))
            return base.Reference3D(ctx, range, firstSheet, lastSheet, reference);

        if (GetNextSheet(otherIndex) is not { } newEnd)
            return RefError(ctx, range);

        if (XLHelper.SheetComparer.Equals(newEnd, otherEnd.ToString()))
            return base.SheetReference(ctx, range, newEnd, reference);

        return isFirstChanged
            ? base.Reference3D(ctx, range, newEnd, lastSheet, reference)
            : base.Reference3D(ctx, range, firstSheet, newEnd, reference);
    }

    /// <summary>
    /// Is the changed sheet still an end of a 3D reference after the change?
    /// </summary>
    /// <param name="changedPosition">The position of the changed sheet before the change. The positions can have gaps.</param>
    /// <param name="otherPosition">The position of the other end before the change. It is <c>null</c> if the workbook does not have the sheet.</param>
    private protected abstract bool KeepsEnd(int changedPosition, int? otherPosition);

    private protected bool IsChangedSheet(ReadOnlySpan<char> sheet) => XLHelper.SheetComparer.Equals(sheet.ToString(), ChangedSheetName);

    private protected static TransformedSymbol RefError(ModContext ctx, SymbolRange range) => TransformedSymbol.ToText(ctx.Formula, range, XLHelper.RefError);

    /// <summary>
    /// Get the index of a sheet, or -1 if the workbook does not have it.
    /// </summary>
    private int GetIndex(ReadOnlySpan<char> sheet)
    {
        var name = sheet.ToString();
        return _sheets.FindIndex(x => XLHelper.SheetComparer.Equals(x.Name, name));
    }

    /// <summary>
    /// Get the first worksheet after the changed sheet in the direction of the other end of a 3D reference.
    /// </summary>
    /// <param name="otherEnd">The index of the other end. It is -1 if the workbook does not have the sheet.</param>
    /// <returns>The name, or <c>null</c> if no worksheet remains.</returns>
    private string? GetNextSheet(int otherEnd)
    {
        if (otherEnd < 0)
            return null;

        // The first sheet of a reference can be after the last one in the workbook.
        var step = Math.Sign(otherEnd - _changedIndex);
        for (var i = _changedIndex; i != otherEnd;)
        {
            i += step;
            if (_sheets[i].IsWorksheet)
                return _sheets[i].Name;
        }

        return null;
    }
}
