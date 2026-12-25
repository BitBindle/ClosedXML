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
        var match = PivotSourceRegex().Match(name);
        if (!match.Success)
            return name;

        var isQuoted = match.Groups["end"].Length > 0;
        var sheet = match.Groups["sheet"].Value;
        if (isQuoted)
            sheet = sheet.Replace("''", "'");

        PivotSource? oldSource = new PivotSource(sheet, match.Groups["pivot"].Value);
        var source = oldSource;
        foreach (var change in _changes)
        {
            if (change.UpdatePivotSource is null)
                continue;

            source = change.UpdatePivotSource(source.Value);
            if (source is null)
                return null;
        }

        if (source == oldSource)
            return name;

        var newSheet = isQuoted ? source.Value.Sheet.Replace("'", "''") : source.Value.Sheet;
        return $"{match.Groups["start"].Value}{newSheet}{match.Groups["end"].Value}!{source.Value.PivotTable}";
    }

    internal void OnPivotTableRenamed(string sheetName, string oldName, string newName)
    {
        Add(new Change(sheetName)
        {
            UpdatePivotSource = source => source.IsPivotTable(sheetName, oldName) ? source with { PivotTable = newName } : source
        });
    }

    internal void OnPivotTableDeleted(string sheetName, string name)
    {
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
            UpdatePivotSource = source => source.IsOnSheet(oldSheetName) ? source with { Sheet = newSheetName } : source
        });
    }

    void IWorkbookListener.OnSheetDeleted(string sheetName)
    {
        AddFormulaChange(sheetName, new DeletedSheetVisitor(sheetName), source => source.IsOnSheet(sheetName) ? null : source);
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
    /// The quotes can be before or after the name of the file. Excel doesn't allow a quote at the start or at the end of the name of a
    /// sheet.
    /// </summary>
    [GeneratedRegex(@"^(?<start>'?(?:\[[^\]]*\])?'?)(?<sheet>.*?)(?<end>'?)!(?<pivot>[^!]*)$", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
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

    private readonly record struct PivotSource(string Sheet, string PivotTable)
    {
        internal bool IsOnSheet(string sheetName) => XLHelper.SheetComparer.Equals(Sheet, sheetName);

        internal bool IsPivotTable(string sheetName, string name)
        {
            return IsOnSheet(sheetName) && string.Equals(PivotTable, name, StringComparison.OrdinalIgnoreCase);
        }
    }
}
