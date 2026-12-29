using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

[DebuggerDisplay("{_name}:{_formula}")]
internal class XLDefinedName : IXLDefinedName, IWorkbookListener
{
    private readonly XLDefinedNames _container;
    private String _name;
    private String _formula;
    private FormulaReferences _references;

    /// <param name="container">The collection of the workbook or of the sheet. The constructor does not add the name to it.</param>
    /// <param name="name">The name.</param>
    /// <param name="validateName">Throw if the name breaks a rule of Excel?</param>
    /// <param name="formula">The formula of the name.</param>
    /// <param name="comment">The comment of the name.</param>
    /// <param name="isUserText">
    /// Is the formula from the user? A user writes the name of a table without brackets. In a file or in a different sheet, the
    /// same text is a defined name. The collection can get this name later.
    /// </param>
    internal XLDefinedName(XLDefinedNames container, String name, Boolean validateName, String formula, String? comment, Boolean isUserText)
    {
        // Excel accepts invalid names per grammar (e.g. `[Foo]Bar`) as a valid name and they can
        // encountered in existing workbooks. We shouldn't throw exception on load.
        if (validateName)
        {
            if (!XLHelper.ValidateName("named range", name, out var error))
                throw new ArgumentException(error, nameof(name));
        }

        _container = container;
        _name = name;
        SetFormula(formula, isUserText);
        Visible = true;
        Comment = comment;
    }

    public bool IsValid => !_references.ContainsRefError;

    public String Name
    {
        get => _name;
        set
        {
            if (_name == value)
                return;

            if (!XLHelper.ValidateName("named range", value, out var error))
                throw new ArgumentException(error, nameof(value));

            // The rename of a deleted name must not add it again. A new name can have the old text.
            if (!IsInContainer)
            {
                _name = value;
                return;
            }

            // The new text can differ only in the case of its letters.
            if (!XLHelper.NameComparer.Equals(_name, value) && _container.Contains(value))
                throw new InvalidOperationException($"There is already a name '{value}'.");

            var oldName = _name;
            _container.Delete(oldName);
            _name = value;
            _container.Add(value, this);
            _container.OnRenamed(oldName, value);
        }
    }

    public IXLRanges Ranges => _references.GetExternalRanges(_container.Workbook, new Point(1, 1));

    public String? Comment { get; set; }

    public Boolean Visible { get; set; }

    public XLNamedRangeScope Scope => _container.Scope;

    public String RefersTo
    {
        get => _formula;
        set => WriteFormula(value, isUserText: true);
    }

    /// <summary>
    /// Set the formula for an operation of the library, for example a shift of cells.
    /// </summary>
    internal void WriteFormula(String formula) => WriteFormula(formula, isUserText: false);

    private void WriteFormula(String formula, bool isUserText)
    {
        var oldFormula = _formula;
        SetFormula(formula, isUserText);

        // A shift of cells sets each name again, also if its formula stays the same.
        if (_formula != oldFormula && IsInContainer)
            _container.OnChanged(_name);
    }

    IXLDefinedName IXLDefinedName.CopyTo(IXLWorksheet targetSheet) => CopyTo((XLWorksheet)targetSheet);

    void IXLDefinedName.Delete()
    {
        if (IsInContainer)
            _container.Delete(Name);
    }

    /// <summary>
    /// Is this object in the collection of its workbook or sheet? After a delete, a new name can have the same text.
    /// </summary>
    private bool IsInContainer => _container.TryGetScopedValue(_name, out var definedName) && ReferenceEquals(definedName, this);

    /// <summary>
    /// Get sheet references found in the formula in A1. Doesn't return tables or name references,
    /// only what has col/row coordinates.
    /// </summary>
    internal IReadOnlyList<String> SheetReferencesList => _references.SheetReferences.Select(x => x.GetA1()).ToList();

    internal XLDefinedName CopyTo(XLWorksheet targetSheet)
    {
        var sheet = _container.Worksheet;
        if (targetSheet == sheet)
            throw new InvalidOperationException("Cannot copy named range to the worksheet it already belongs to.");

        if (sheet is null)
            throw new InvalidOperationException("Cannot copy workbook scoped defined name.");

        var targetTables = targetSheet.Tables.ToDictionary<XLTable, Area>(x => x.SheetRange);
        var tableRenames = new Dictionary<string, string>();
        foreach (var table in sheet.Tables)
        {
            if (targetTables.TryGetValue(table.SheetRange, out var targetTable))
            {
                tableRenames.Add(table.Name, targetTable.Name);
            }
        }

        var formula = sheet.Workbook.GetFormulaForCopy(_formula, targetSheet.Workbook);
        var copiedFormula = FormulaConverter.ModifyA1(formula, sheet.Name, 1, 1, new RenameRefModVisitor
        {
            Sheets = new Dictionary<string, string> { { sheet.Name, targetSheet.Name } },
            Tables = tableRenames,
        });
        var copiedName = new XLDefinedName(targetSheet.DefinedNames, Name, false, copiedFormula, Comment, isUserText: false) { Visible = Visible };
        return targetSheet.DefinedNames.Add(Name, copiedName);
    }

    public IXLDefinedName SetRefersTo(IXLRangeBase range)
    {
        return SetRefersTo(RangeToFixed(range));
    }

    public IXLDefinedName SetRefersTo(IXLRanges ranges)
    {
        var unionFormula = string.Join(",", ranges.Select(RangeToFixed));
        return SetRefersTo(unionFormula);
    }

    public IXLDefinedName SetRefersTo(String formula)
    {
        RefersTo = formula;
        return this;
    }

    public override string ToString()
    {
        return _formula;
    }

    /// <summary>
    /// Add a range to the formula of the name.
    /// </summary>
    /// <param name="rangeAddress">The absolute address of the range with its sheet.</param>
    internal void Add(String rangeAddress)
    {
        WriteFormula(_formula + "," + rangeAddress);
    }

    void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
    {
        RenameFormulaSheet(oldSheetName, newSheetName);
    }

    void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor) => ChangeSheet(visitor);

    void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor) => ChangeSheet(visitor);

    private void ChangeSheet(SheetRangeEndVisitor visitor)
    {
        if (visitor.IsUsedBy(_references))
            WriteFormula(FormulaConverter.ModifyA1(_formula, visitor.ChangedSheetName, 1, 1, visitor));
    }

    void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
    {
        // A defined name of a file can have a formula that the setter does not accept.
        var renamedFormula = rename.Rename(_formula, _container.SheetName);
        if (renamedFormula == _formula)
            return;

        _references = FormulaReferences.ForFormula(renamedFormula);
        _formula = renamedFormula;
        if (IsInContainer && !rename.KeepsResults)
            _container.OnChanged(_name);
    }

    private void RenameFormulaSheet(string oldSheetName, string newSheetName)
    {
        if (_references.ContainsSheet(oldSheetName) || _references.ContainsSheetRangeEnd(oldSheetName))
            WriteFormula(FormulaConverter.ModifyA1(_formula, newSheetName, 1, 1, RenameRefModVisitor.ForSheet(oldSheetName, newSheetName)));
    }

    /// <summary>
    /// Get the text of the formula for a file.
    /// </summary>
    internal string GetFileText() => FormulaTransformation.GetFileText(RefersTo, _container.Workbook, _container.Worksheet);

    [MemberNotNull(nameof(_formula), nameof(_references))]
    private void SetFormula(String value, bool isUserText)
    {
        if (value is null)
            throw new ArgumentNullException();

        var formula = value.TrimFormulaEqual();
        if (string.IsNullOrWhiteSpace(formula))
            throw new ArgumentException("Formula can't be empty.");

        // The visitor doesn't change a reference, so the sheet and the cell of the formula don't matter.
        formula = FormulaTransformation.FixFutureFunctions(formula, string.Empty, new Point(1, 1));
        if (isUserText)
            formula = FormulaTransformation.AddTableBrackets(formula, _container.Workbook, _container.Worksheet);

        var references = FormulaReferences.ForFormula(formula);
        if (references.References.Any())
        {
            // `[MS-XLSX] 2.2.2.5: The formula MUST NOT use the local-cell-reference production
            // rule.` Excel will refuse to load a workbook with such a defined name (e.g. `A1`).
            // In theory, defined name should support bang references as a replacement for local
            // references, but ClosedParser doesn't support it yet.
            throw new ArgumentException($"Formula '{formula}' contains references without a sheet.");
        }

        _references = references;
        _formula = formula;
    }

    private static string RangeToFixed(IXLRangeBase range)
    {
        return range.RangeAddress.ToStringFixed(XLReferenceStyle.A1, true);
    }
}
