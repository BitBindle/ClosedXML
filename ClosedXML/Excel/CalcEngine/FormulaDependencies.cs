using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// A list of objects a cell formula depends on. If one of them changes,
    /// the formula value might no longer be accurate and needs to be recalculated.
    /// </summary>
    internal class FormulaDependencies
    {
        private readonly HashSet<SheetArea> _areas = new();
        private readonly HashSet<XLName> _names = new();

        /// <summary>
        /// Most formulas don't use a table, so the set exists only for the other formulas.
        /// </summary>
        private HashSet<string>? _tables;

        /// <summary>
        /// Most formulas don't use a different workbook, so the set exists only for the other formulas.
        /// </summary>
        private HashSet<int>? _externalBooks;

        /// <summary>
        /// List of areas the formula depends on. It is likely a superset of accurate
        /// result for unusual formulas, but if a value in an areas changes, the dependent
        /// formula should be marked as dirty.
        /// </summary>
        public IReadOnlyCollection<SheetArea> Areas => _areas;

        /// <summary>
        /// A collection of names in the formula and in the formulas of these names. A name without
        /// a sheet uses the sheet of the formula. If a name changes (added, deleted, redefined),
        /// the formula dependencies should be refreshed, because new name might refer to
        /// different references (e.g. a name previously referred to <c>A5</c> and is redefined
        /// to <c>B7</c> or just value <c>7</c> =&gt; formula no longer depends on <c>A5</c>).
        /// </summary>
        public IReadOnlyCollection<XLName> Names => _names;

        /// <summary>
        /// The names of the tables in the structured references of the formula. The workbook can be without
        /// such a table. If a table changes, the areas of the formula can change.
        /// </summary>
        public IReadOnlyCollection<string> Tables => (IReadOnlyCollection<string>?)_tables ?? [];

        /// <summary>
        /// Does the formula have a structured reference without a table name? It uses the table that contains the
        /// cell of the formula.
        /// </summary>
        internal bool HasTableOfCell { get; set; }

        /// <summary>
        /// Does the formula depend on all cells, because only the calculation can find the areas?
        /// </summary>
        internal bool HasAllCells { get; set; }

        /// <summary>
        /// The settings of the workbook that the functions of the formula can read. For example, <c>SUBTOTAL</c> ignores the
        /// rows that a filter hides, so a change of a filter changes its result.
        /// </summary>
        internal CalculationSettings Settings { get; set; }

        /// <summary>
        /// The numbers of the different workbooks in the formula, for example <c>1</c> for <c>[1]Sheet1!A1</c>.
        /// </summary>
        internal IReadOnlyCollection<int> ExternalBooks => (IReadOnlyCollection<int>?)_externalBooks ?? [];

        /// <summary>
        /// Can a change of a table change the dependencies? If not, the formula can still have a new result, for example
        /// through <c>INDIRECT</c>.
        /// </summary>
        internal bool CanChangeWithTable => HasTableOfCell || Tables.Count > 0;

        internal bool HasSameDependencies(FormulaDependencies other)
        {
            return HasTableOfCell == other.HasTableOfCell &&
                   HasAllCells == other.HasAllCells &&
                   Settings == other.Settings &&
                   _areas.SetEquals(other._areas) &&
                   _names.SetEquals(other._names) &&
                   Tables.Count == other.Tables.Count &&
                   Tables.All(other.Tables.Contains) &&
                   ExternalBooks.Count == other.ExternalBooks.Count &&
                   ExternalBooks.All(other.ExternalBooks.Contains);
        }

        internal void AddAreas(List<SheetArea> sheetAreas)
        {
            _areas.UnionWith(sheetAreas);
        }

        internal void AddName(XLName name)
        {
            _names.Add(name);
        }

        internal void AddTable(string tableName)
        {
            _tables ??= new HashSet<string>(XLTables.NameComparer);
            _tables.Add(tableName);
        }

        internal void AddExternalBook(int number)
        {
            Settings |= CalculationSettings.ExternalBook;
            _externalBooks ??= [];
            _externalBooks.Add(number);
        }

        internal void RenameTable(string oldName, string newName)
        {
            if (_tables is not null && _tables.Remove(oldName))
                _tables.Add(newName);
        }

        internal void RenameSheet(string oldSheetName, string newSheetName)
        {
            // The renaming is done for every formula, so only allocate when needed.
            List<(SheetArea Original, SheetArea Replacement)>? areasToRename = null;
            foreach (var areaInFormula in _areas)
            {
                if (XLHelper.SheetComparer.Equals(areaInFormula.Name, oldSheetName))
                {
                    var renamedArea = new SheetArea(newSheetName, areaInFormula.Area);
                    areasToRename ??= new List<(SheetArea Original, SheetArea Replacement)>();
                    areasToRename.Add((areaInFormula, renamedArea));
                }
            }

            if (areasToRename is not null)
            {
                foreach (var (original, replacement) in areasToRename)
                {
                    _areas.Remove(original);
                    _areas.Add(replacement);
                }
            }

            List<(XLName Original, XLName Replacement)>? namesToRename = null;
            foreach (var nameInFormula in _names)
            {
                if (nameInFormula.SheetName is not null &&
                    XLHelper.SheetComparer.Equals(nameInFormula.SheetName, oldSheetName))
                {
                    var renamedName = new XLName(newSheetName, nameInFormula.Name);
                    namesToRename ??= new List<(XLName Original, XLName Replacement)>();
                    namesToRename.Add((nameInFormula, renamedName));
                }
            }

            if (namesToRename is not null)
            {
                foreach (var (original, replacement) in namesToRename)
                {
                    _names.Remove(original);
                    _names.Add(replacement);
                }
            }
        }
    }
}
