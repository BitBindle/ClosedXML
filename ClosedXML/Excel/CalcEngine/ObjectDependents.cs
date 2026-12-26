using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The formulas whose precedent areas a change of a table or of a defined name can change. The engine looks for the
/// areas of only these formulas again, not of all formulas of the workbook.
/// </summary>
internal sealed class ObjectDependents
{
    /// <summary>
    /// The area of each formula that depends on a table or on a defined name.
    /// </summary>
    private readonly Dictionary<XLCellFormula, SheetArea> _formulaAreas = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The formulas that have the name of a table. The workbook does not need to have the table.
    /// </summary>
    private readonly Dictionary<string, HashSet<XLCellFormula>> _tableFormulas = new(XLTables.NameComparer);

    /// <summary>
    /// The formulas with a structured reference without a table name. The key is the name of the sheet.
    /// </summary>
    private readonly Dictionary<string, HashSet<XLCellFormula>> _sheetFormulas = new(XLHelper.SheetComparer);

    /// <summary>
    /// The formulas that have a defined name. The workbook does not need to have the name. The first key is the name. The
    /// second key is the sheet where the search for the name starts. If the sheet does not have the name, the formula uses
    /// the name of the workbook.
    /// </summary>
    private readonly Dictionary<string, Dictionary<string, HashSet<XLCellFormula>>> _nameFormulas = new(XLHelper.NameComparer);

    /// <summary>
    /// The formulas that can depend on each table and on each defined name, for example through <c>INDIRECT</c>.
    /// </summary>
    private readonly HashSet<XLCellFormula> _anyObjectFormulas = new(ReferenceEqualityComparer.Instance);

    internal void Add(SheetArea formulaArea, XLCellFormula formula, FormulaDependencies dependencies)
    {
        if (dependencies.Tables.Count == 0 && !dependencies.HasTableOfCell && !dependencies.HasAllCells && dependencies.Names.Count == 0)
            return;

        _formulaAreas.Add(formula, formulaArea);
        foreach (var tableName in dependencies.Tables)
            Add(_tableFormulas, tableName, formula);

        if (dependencies.HasTableOfCell)
            Add(_sheetFormulas, formulaArea.Name, formula);

        foreach (var name in dependencies.Names)
        {
            if (!_nameFormulas.TryGetValue(name.Name, out var sheets))
            {
                sheets = new Dictionary<string, HashSet<XLCellFormula>>(XLHelper.SheetComparer);
                _nameFormulas.Add(name.Name, sheets);
            }

            Add(sheets, name.SheetName ?? formulaArea.Name, formula);
        }

        if (dependencies.HasAllCells)
            _anyObjectFormulas.Add(formula);
    }

    internal void Remove(XLCellFormula formula, FormulaDependencies dependencies)
    {
        if (!_formulaAreas.Remove(formula, out var formulaArea))
            return;

        foreach (var tableName in dependencies.Tables)
            Remove(_tableFormulas, tableName, formula);

        if (dependencies.HasTableOfCell)
            Remove(_sheetFormulas, formulaArea.Name, formula);

        foreach (var name in dependencies.Names)
        {
            // A formula can have the same name with its sheet and without it, e.g. `Sheet1!Cost+Cost`.
            if (!_nameFormulas.TryGetValue(name.Name, out var sheets))
                continue;

            Remove(sheets, name.SheetName ?? formulaArea.Name, formula);
            if (sheets.Count == 0)
                _nameFormulas.Remove(name.Name);
        }

        _anyObjectFormulas.Remove(formula);
    }

    internal void RenameSheet(string oldSheetName, string newSheetName)
    {
        List<XLCellFormula>? movedFormulas = null;
        foreach (var (formula, formulaArea) in _formulaAreas)
        {
            if (XLHelper.SheetComparer.Equals(formulaArea.Name, oldSheetName))
                (movedFormulas ??= new List<XLCellFormula>()).Add(formula);
        }

        foreach (var formula in movedFormulas ?? [])
            _formulaAreas[formula] = new SheetArea(newSheetName, _formulaAreas[formula].Area);

        if (_sheetFormulas.Remove(oldSheetName, out var sheetFormulas))
            _sheetFormulas.Add(newSheetName, sheetFormulas);

        foreach (var sheets in _nameFormulas.Values)
        {
            if (!sheets.Remove(oldSheetName, out var nameFormulas))
                continue;

            // A formula can have the new name of the sheet before the sheet gets it.
            if (sheets.TryGetValue(newSheetName, out var otherFormulas))
                otherFormulas.UnionWith(nameFormulas);
            else
                sheets.Add(newSheetName, nameFormulas);
        }
    }

    /// <summary>
    /// Use the new name for the formulas that have the old name of a table.
    /// </summary>
    /// <returns>The changed formulas.</returns>
    internal IReadOnlyCollection<XLCellFormula> RenameTable(string oldName, string newName)
    {
        if (!_tableFormulas.Remove(oldName, out var renamedFormulas))
            return [];

        // A formula can have the new name of the table before the table gets it.
        if (_tableFormulas.TryGetValue(newName, out var otherFormulas))
            otherFormulas.UnionWith(renamedFormulas);
        else
            _tableFormulas.Add(newName, renamedFormulas);

        return renamedFormulas;
    }

    /// <summary>
    /// Find the formulas that a change of the tables affects.
    /// </summary>
    /// <param name="tableNames">The names of the changed tables.</param>
    /// <param name="sheets">
    /// The sheets of the changed tables. The result has each formula of these sheets that uses the table of its cell.
    /// A change can put a cell in a table or remove it from a table.
    /// </param>
    internal Dictionary<XLCellFormula, SheetArea> Find(IEnumerable<string> tableNames, IEnumerable<XLWorksheet> sheets)
    {
        var formulas = new HashSet<XLCellFormula>(_anyObjectFormulas, ReferenceEqualityComparer.Instance);
        foreach (var tableName in tableNames)
        {
            if (_tableFormulas.TryGetValue(tableName, out var tableFormulas))
                formulas.UnionWith(tableFormulas);
        }

        foreach (var sheet in sheets)
        {
            if (_sheetFormulas.TryGetValue(sheet.Name, out var sheetFormulas))
                formulas.UnionWith(sheetFormulas);
        }

        return GetAreas(formulas);
    }

    /// <summary>
    /// Find the formulas that a change of the defined names affects.
    /// </summary>
    /// <param name="names">
    /// The changed names. The scope is <c>null</c> for a name with the scope of the workbook. A renamed name has the old name
    /// and the new name.
    /// </param>
    /// <param name="workbook">The workbook with the names after the change.</param>
    internal Dictionary<XLCellFormula, SheetArea> Find(IEnumerable<(XLWorksheet? Scope, string Name)> names, XLWorkbook workbook)
    {
        var formulas = new HashSet<XLCellFormula>(_anyObjectFormulas, ReferenceEqualityComparer.Instance);
        foreach (var (scope, name) in names)
        {
            if (!_nameFormulas.TryGetValue(name, out var sheets))
                continue;

            if (scope is not null)
            {
                if (sheets.TryGetValue(scope.Name, out var sheetFormulas))
                    formulas.UnionWith(sheetFormulas);

                continue;
            }

            foreach (var (sheetName, sheetFormulas) in sheets)
            {
                // A name of the sheet hides the name of the workbook. If the name of the sheet is new, it is also one of the names.
                if (!workbook.TryGetWorksheet(sheetName, out XLWorksheet? sheet) || !sheet.DefinedNames.TryGetScopedValue(name, out _))
                    formulas.UnionWith(sheetFormulas);
            }
        }

        return GetAreas(formulas);
    }

    private Dictionary<XLCellFormula, SheetArea> GetAreas(HashSet<XLCellFormula> formulas)
    {
        var result = new Dictionary<XLCellFormula, SheetArea>(formulas.Count, ReferenceEqualityComparer.Instance);
        foreach (var formula in formulas)
            result.Add(formula, _formulaAreas[formula]);

        return result;
    }

    private static void Add(Dictionary<string, HashSet<XLCellFormula>> index, string key, XLCellFormula formula)
    {
        if (!index.TryGetValue(key, out var formulas))
        {
            formulas = new HashSet<XLCellFormula>(ReferenceEqualityComparer.Instance);
            index.Add(key, formulas);
        }

        formulas.Add(formula);
    }

    private static void Remove(Dictionary<string, HashSet<XLCellFormula>> index, string key, XLCellFormula formula)
    {
        if (!index.TryGetValue(key, out var formulas))
            return;

        formulas.Remove(formula);
        if (formulas.Count == 0)
            index.Remove(key);
    }
}
