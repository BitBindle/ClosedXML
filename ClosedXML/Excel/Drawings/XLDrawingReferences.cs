using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

/// <summary>
/// The changes of the workbook that also change the references in the charts, shapes and controls of a loaded file. ClosedXML has no
/// model of them, so the class keeps the changes. The save applies them in their order to the parts. Thus a workbook without such
/// references and a save without a change don't read these parts.
/// </summary>
internal sealed partial class XLDrawingReferences : ISheetListener, IWorkbookListener
{
    private readonly List<Change> _changes = [];

    /// <summary>
    /// The number of changes that the part of a sheet in the source has. The other parts have no change. Two sheets can have the same part.
    /// </summary>
    private readonly Dictionary<Uri, int> _appliedChanges = [];

    /// <summary>
    /// Can the source of the workbook have references in its charts, shapes or controls? If not, the class keeps no changes.
    /// </summary>
    internal bool HasReferences { get; set; }

    /// <summary>
    /// Are there changes that the parts of the source don't have?
    /// </summary>
    internal bool HasChanges => _changes.Count > 0;

    /// <summary>
    /// The number of changes that the parts of the source don't have.
    /// </summary>
    internal int ChangeCount => _changes.Count;

    /// <summary>
    /// Remove the changes, because the parts of the source have them now.
    /// </summary>
    internal void Clear()
    {
        _changes.Clear();
        _appliedChanges.Clear();
    }

    /// <summary>
    /// Keep that the part of a sheet in the source has the current changes. The save writes the part of a sheet before the parts of its
    /// shapes, and it can fail between them.
    /// </summary>
    internal void SetApplied(Uri sheetPart)
    {
        if (HasChanges)
            _appliedChanges[sheetPart] = _changes.Count;
    }

    /// <summary>
    /// Create an updater for the formulas in the part of a sheet.
    /// </summary>
    /// <param name="sheetName">The current name of the sheet.</param>
    /// <param name="sheetPart">The name of the part in the package.</param>
    internal FormulaUpdater CreateUpdater(string sheetName, Uri sheetPart) => new(this, sheetName, _appliedChanges.GetValueOrDefault(sheetPart));

    /// <summary>
    /// Create an updater for the formulas in the parts of the charts, shapes and controls.
    /// </summary>
    /// <param name="sheetName">The current name of the sheet of the formulas, or an empty string.</param>
    /// <param name="firstChange">The index of the first change that the formulas don't have.</param>
    /// <param name="convert">A function that converts each formula after the changes, or <c>null</c>.</param>
    internal FormulaUpdater CreateUpdater(string sheetName, int firstChange = 0, Func<string, string>? convert = null) => new(this, sheetName, firstChange, convert);

    /// <summary>
    /// Get the formula after the changes. The rules are the same as for a <see cref="XLDefinedName"/>.
    /// </summary>
    /// <param name="formula">The formula.</param>
    /// <param name="sheetName">The name of the sheet of the formula before the first change.</param>
    /// <param name="firstChange">The index of the first change.</param>
    private string UpdateFormula(string formula, string sheetName, int firstChange)
    {
        // The parser refuses an equals sign at the start, but the text of a chart can have it.
        var oldFormula = formula.TrimFormulaEqual();
        var newFormula = ApplyChanges(oldFormula, sheetName, firstChange);
        if (newFormula == oldFormula)
            return formula;

        return oldFormula.Length < formula.Length ? "=" + newFormula : newFormula;
    }

    private string ApplyChanges(string formula, string sheetName, int firstChange)
    {
        try
        {
            var references = FormulaReferences.ForFormula(formula);
            for (var i = firstChange; i < _changes.Count; i++)
            {
                var change = _changes[i];
                if (change.UpdateFormula is not null && change.IsUsedBy(references, sheetName))
                {
                    var newFormula = change.UpdateFormula(formula, sheetName);
                    if (newFormula != formula)
                    {
                        formula = newFormula;
                        references = FormulaReferences.ForFormula(formula);
                    }
                }

                if (change.NewSheetName is { } newSheetName && XLHelper.SheetComparer.Equals(sheetName, change.SheetName))
                    sheetName = newSheetName;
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
            NewSheetName = newSheetName,
            UpdateFormula = (formula, sheetName) => FormulaConverter.ModifyA1(formula, sheetName, 1, 1, visitor),
            UpdatePivotSource = source => source.IsOnSheet(oldSheetName) ? PivotSource.Create(newSheetName, source.Name[(oldSheetName.Length + 1)..]) : source
        });
    }

    void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor)
    {
        Add(new Change(visitor.ChangedSheetName)
        {
            ChangedSheet = visitor,
            UpdateFormula = (formula, sheetName) => FormulaConverter.ModifyA1(formula, sheetName, 1, 1, visitor),
            UpdatePivotSource = source => source.IsOnSheet(visitor.ChangedSheetName) ? null : source
        });
    }

    void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor)
    {
        Add(new Change(visitor.ChangedSheetName)
        {
            ChangedSheet = visitor,
            UpdateFormula = (formula, sheetName) => FormulaConverter.ModifyA1(formula, sheetName, 1, 1, visitor)
        });
    }

    void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
    {
        // Excel writes the area of the cells in a chart. A structured reference in the link of a shape or a control stays the same.
        if (rename is XLNameRename nameRename)
        {
            Add(new Change(string.Empty)
            {
                NameRename = nameRename,
                UpdateFormula = nameRename.Rename
            });
        }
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

    private void AddFormulaChange(string sheetName, CopyVisitor visitor)
    {
        Add(new Change(sheetName)
        {
            UpdateFormula = (formula, formulaSheetName) => FormulaConverter.ModifyA1(formula, formulaSheetName, 1, 1, visitor)
        });
    }

    private void Add(Change change)
    {
        if (HasReferences)
            _changes.Add(change);
    }

    /// <summary>
    /// Get the name that a sheet had before a change. Two sheets never have the same name at one time, so the last name is sufficient.
    /// </summary>
    private string GetSheetNameBefore(string sheetName, int change)
    {
        for (var i = _changes.Count - 1; i >= change; i--)
        {
            if (_changes[i].NewSheetName is { } newSheetName && XLHelper.SheetComparer.Equals(sheetName, newSheetName))
                sheetName = _changes[i].SheetName;
        }

        return sheetName;
    }

    /// <summary>
    /// The quotes can be before or after the name of the file. In quotes, the name of the sheet has two quotes for each quote.
    /// </summary>
    [GeneratedRegex(@"^(?:(?<start>'(?:\[[^\]]*\])?|\[[^\]]*\]')(?<sheet>(?:[^']|'')+)'!(?<pivot>.*)|(?<start>(?:\[[^\]]*\])?)(?<name>.*))$", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
    private static partial Regex PivotSourceRegex();

    /// <summary>
    /// Updates the formulas of one sheet.
    /// </summary>
    internal sealed class FormulaUpdater
    {
        private readonly XLDrawingReferences _references;
        private readonly string _sheetName;
        private readonly int _firstChange;
        private readonly Func<string, string>? _convert;

        /// <summary>
        /// The new formulas. The series of a chart often have the same categories, and a control has its links in more than one part.
        /// </summary>
        private readonly Dictionary<string, string> _newFormulas = [];

        /// <param name="references">The changes.</param>
        /// <param name="sheetName">The current name of the sheet of the formulas.</param>
        /// <param name="firstChange">The index of the first change that the formulas don't have.</param>
        /// <param name="convert">A function that converts each formula after the changes, or <c>null</c>.</param>
        internal FormulaUpdater(XLDrawingReferences references, string sheetName, int firstChange, Func<string, string>? convert = null)
        {
            _references = references;
            _sheetName = references.GetSheetNameBefore(sheetName, firstChange);
            _firstChange = firstChange;
            _convert = convert;
        }

        internal string Update(string formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
                return formula;

            if (!_newFormulas.TryGetValue(formula, out var newFormula))
            {
                newFormula = _references.UpdateFormula(formula, _sheetName, _firstChange);
                newFormula = _convert?.Invoke(newFormula) ?? newFormula;
                _newFormulas.Add(formula, newFormula);
            }

            return newFormula;
        }
    }

    /// <summary>
    /// A change of the workbook.
    /// </summary>
    /// <param name="SheetName">The name of the changed sheet before the change.</param>
    private sealed record Change(string SheetName)
    {
        /// <summary>
        /// The new name, if the change is a new name of the sheet. This change also applies to the first and the last sheet of a 3D
        /// reference.
        /// </summary>
        internal string? NewSheetName { get; init; }

        /// <summary>
        /// The visitor of the sheet, if the change is a delete or a move of the sheet.
        /// </summary>
        internal SheetRangeEndVisitor? ChangedSheet { get; init; }

        /// <summary>
        /// The new name of a defined name, if the change is this rename. Then the change has no name of a sheet.
        /// </summary>
        internal XLNameRename? NameRename { get; init; }

        /// <summary>
        /// A function with the formula and the name of its sheet before the change.
        /// </summary>
        internal Func<string, string, string>? UpdateFormula { get; init; }

        /// <summary>
        /// A function that returns null if the pivot table is gone.
        /// </summary>
        internal Func<PivotSource, PivotSource?>? UpdatePivotSource { get; init; }

        internal bool IsUsedBy(FormulaReferences references, string formulaSheetName)
        {
            // The rename does the check of the formula.
            if (NameRename is not null)
                return true;

            if (ChangedSheet is not null)
                return ChangedSheet.IsUsedBy(references);

            if (references.ContainsSheet(SheetName))
                return true;

            return NewSheetName is not null
                ? references.ContainsSheetRangeEnd(SheetName)
                : references.References.Count > 0 && XLHelper.SheetComparer.Equals(formulaSheetName, SheetName);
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
