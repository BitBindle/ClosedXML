using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

/// <summary>
/// The changes of the workbook that also change the references in the charts of a loaded file. ClosedXML has no model of the charts, so
/// the class keeps the changes. The save applies them in their order to the chart parts. Thus a workbook without charts and a save
/// without a change don't read a chart part.
/// </summary>
internal sealed partial class XLChartReferences : ISheetListener, IWorkbookListener
{
    private readonly List<Change> _changes = [];

    /// <summary>
    /// Does the source of the workbook have charts? If not, the class keeps no changes.
    /// </summary>
    internal bool HasCharts { get; set; }

    /// <summary>
    /// Are there changes that the chart parts of the source don't have?
    /// </summary>
    internal bool HasChanges => _changes.Count > 0;

    /// <summary>
    /// Remove the changes, because the chart parts of the source have them now.
    /// </summary>
    internal void Clear() => _changes.Clear();

    /// <summary>
    /// Get the formula of a chart after the changes. The rules are the same as for a <see cref="XLDefinedName"/>.
    /// </summary>
    internal string UpdateFormula(string formula)
    {
        // The parser refuses an equals sign at the start, but the text of a chart can have it.
        var oldFormula = formula.TrimFormulaEqual();
        var newFormula = ApplyChanges(oldFormula);
        if (newFormula == oldFormula)
            return formula;

        return oldFormula.Length < formula.Length ? "=" + newFormula : newFormula;
    }

    private string ApplyChanges(string formula)
    {
        try
        {
            var references = FormulaReferences.ForFormula(formula);
            foreach (var change in _changes)
            {
                if (change.UpdateFormula is null || !change.IsUsedBy(references))
                    continue;

                var newFormula = change.UpdateFormula(formula);
                if (newFormula == formula)
                    continue;

                formula = newFormula;
                references = FormulaReferences.ForFormula(formula);
            }
        }
        catch (ParsingException)
        {
            // The text is not a formula that the parser knows. Keep it, because Excel can know it.
        }

        return formula;
    }

    /// <summary>
    /// Get the name of the pivot table of a pivot chart after the changes.
    /// </summary>
    /// <param name="name">The name in the format <c>[file]sheet!pivot table</c>. The sheet can have quotes.</param>
    /// <returns>The new name, or null if the pivot table is gone.</returns>
    internal string? UpdatePivotSource(string name)
    {
        // The expression matches each text. Without quotes, an exclamation mark can also be a character of the sheet or of the pivot table.
        var match = PivotSourceRegex().Match(name);
        var isQuoted = match.Groups["sheet"].Success;
        var sheet = match.Groups["sheet"].Value.Replace("''", "'");
        PivotSource? oldSource = isQuoted
            ? new PivotSource($"{sheet}!{match.Groups["pivot"].Value}", sheet.Length)
            : new PivotSource(match.Groups["name"].Value, null);
        var source = oldSource;
        foreach (var change in _changes)
        {
            if (change.UpdatePivotSource is null)
                continue;

            source = change.UpdatePivotSource(source.Value);
            if (source is null)
                return null;
        }

        if (source.Value.Name == oldSource.Value.Name)
            return name;

        var newName = source.Value.Name;
        if (isQuoted && source.Value.SheetLength is { } length)
            newName = $"{newName[..length].Replace("'", "''")}'{newName[length..]}";

        return match.Groups["start"].Value + newName;
    }

    internal void OnPivotTableRenamed(XLWorksheet sheet, string oldName, string newName)
    {
        // The user can keep a deleted sheet. A new sheet can have the same name.
        if (sheet.IsDeleted)
            return;

        var sheetName = sheet.Name;
        Add(new Change(sheetName)
        {
            UpdatePivotSource = source => source.IsPivotTable(sheetName, oldName) ? PivotSource.Create(sheetName, newName) : source
        });
    }

    internal void OnPivotTableDeleted(XLWorksheet sheet, string name)
    {
        if (sheet.IsDeleted)
            return;

        var sheetName = sheet.Name;
        Add(new Change(sheetName)
        {
            UpdatePivotSource = source => source.IsPivotTable(sheetName, name) ? null : source
        });
    }

    void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
    {
        var visitor = RenameRefModVisitor.ForSheet(oldSheetName, newSheetName);
        Add(new Change(oldSheetName)
        {
            IsForSheetRange = true,
            UpdateFormula = formula => FormulaConverter.ModifyA1(formula, string.Empty, 1, 1, visitor),
            UpdatePivotSource = source => source.IsOnSheet(oldSheetName) ? PivotSource.Create(newSheetName, source.Name[(oldSheetName.Length + 1)..]) : source
        });
    }

    void IWorkbookListener.OnSheetDeleted(string sheetName)
    {
        AddFormulaChange(sheetName, new DeletedSheetVisitor(sheetName), source => source.IsOnSheet(sheetName) ? null : source);
    }

    void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
    {
        // Excel writes the area of the cells in a chart and not a structured reference.
    }

    void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
    {
        AddFormulaChange(sheet.Name, new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), true));
    }

    void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
    {
        AddFormulaChange(sheet.Name, new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), false));
    }

    void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
    {
        AddFormulaChange(sheet.Name, new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, deletedArea), XLShiftDeletedCells.ShiftCellsLeft));
    }

    void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
    {
        AddFormulaChange(sheet.Name, new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, deletedArea), XLShiftDeletedCells.ShiftCellsUp));
    }

    private void AddFormulaChange(string sheetName, CopyVisitor visitor, Func<PivotSource, PivotSource?>? updatePivotSource = null)
    {
        // A formula of a chart has a sheet for each reference, so the sheet and the cell of the formula don't matter.
        Add(new Change(sheetName)
        {
            UpdateFormula = formula => FormulaConverter.ModifyA1(formula, string.Empty, 1, 1, visitor),
            UpdatePivotSource = updatePivotSource
        });
    }

    private void Add(Change change)
    {
        if (HasCharts)
            _changes.Add(change);
    }

    /// <summary>
    /// The quotes can be before or after the name of the file. In quotes, the name of the sheet has two quotes for each quote.
    /// </summary>
    [GeneratedRegex(@"^(?:(?<start>'(?:\[[^\]]*\])?|\[[^\]]*\]')(?<sheet>(?:[^']|'')+)'!(?<pivot>.*)|(?<start>(?:\[[^\]]*\])?)(?<name>.*))$", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
    private static partial Regex PivotSourceRegex();

    /// <summary>
    /// A change of the workbook.
    /// </summary>
    /// <param name="SheetName">The name of the changed sheet before the change.</param>
    private sealed record Change(string SheetName)
    {
        /// <summary>
        /// Does the change also apply to the first and the last sheet of a 3D reference?
        /// </summary>
        internal bool IsForSheetRange { get; init; }

        internal Func<string, string>? UpdateFormula { get; init; }

        /// <summary>
        /// A function that returns null if the pivot table is gone.
        /// </summary>
        internal Func<PivotSource, PivotSource?>? UpdatePivotSource { get; init; }

        internal bool IsUsedBy(FormulaReferences references)
        {
            return references.ContainsSheet(SheetName) || (IsForSheetRange && references.ContainsSheetRangeEnd(SheetName));
        }
    }

    /// <param name="Name">The text <c>sheet!pivot table</c> without quotes.</param>
    /// <param name="SheetLength">The length of the name of the sheet, or null if it is not known.</param>
    private readonly record struct PivotSource(string Name, int? SheetLength)
    {
        internal static PivotSource Create(string sheetName, string pivotTableName) => new($"{sheetName}!{pivotTableName}", sheetName.Length);

        internal bool IsOnSheet(string sheetName)
        {
            return (SheetLength is null || SheetLength == sheetName.Length) &&
                   Name.Length > sheetName.Length &&
                   Name[sheetName.Length] == '!' &&
                   XLHelper.SheetComparer.Equals(Name[..sheetName.Length], sheetName);
        }

        internal bool IsPivotTable(string sheetName, string name)
        {
            return IsOnSheet(sheetName) && string.Equals(Name[(sheetName.Length + 1)..], name, StringComparison.OrdinalIgnoreCase);
        }
    }
}
