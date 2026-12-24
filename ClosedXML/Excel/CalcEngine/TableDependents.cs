using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The formulas whose precedent areas a change of a table can change. The engine looks for the areas of only these
/// formulas again, not of all formulas of the workbook.
/// </summary>
internal sealed class TableDependents
{
    /// <summary>
    /// The area of each formula that depends on a table.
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
    /// The formulas that can depend on each table, for example through <c>INDIRECT</c>.
    /// </summary>
    private readonly HashSet<XLCellFormula> _anyTableFormulas = new(ReferenceEqualityComparer.Instance);

    internal void Add(SheetArea formulaArea, XLCellFormula formula, FormulaDependencies dependencies)
    {
        if (dependencies.Tables.Count == 0 && !dependencies.HasTableOfCell && !dependencies.HasAllCells)
            return;

        _formulaAreas.Add(formula, formulaArea);
        foreach (var tableName in dependencies.Tables)
            Add(_tableFormulas, tableName, formula);

        if (dependencies.HasTableOfCell)
            Add(_sheetFormulas, formulaArea.Name, formula);

        if (dependencies.HasAllCells)
            _anyTableFormulas.Add(formula);
    }

    internal void Remove(XLCellFormula formula, FormulaDependencies dependencies)
    {
        if (!_formulaAreas.Remove(formula, out var formulaArea))
            return;

        foreach (var tableName in dependencies.Tables)
            Remove(_tableFormulas, tableName, formula);

        if (dependencies.HasTableOfCell)
            Remove(_sheetFormulas, formulaArea.Name, formula);

        _anyTableFormulas.Remove(formula);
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
    }

    /// <summary>
    /// Find the formulas that a change of the tables affects.
    /// </summary>
    /// <param name="tableNames">The names of the changed tables. A renamed table has the old name and the new name.</param>
    /// <param name="sheets">
    /// The sheets of the changed tables. The result has each formula of these sheets that uses the table of its cell.
    /// A change can put a cell in a table or remove it from a table.
    /// </param>
    internal Dictionary<XLCellFormula, SheetArea> Find(IEnumerable<string> tableNames, IEnumerable<XLWorksheet> sheets)
    {
        var formulas = new HashSet<XLCellFormula>(_anyTableFormulas, ReferenceEqualityComparer.Instance);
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
        var formulas = index[key];
        formulas.Remove(formula);
        if (formulas.Count == 0)
            index.Remove(key);
    }
}
