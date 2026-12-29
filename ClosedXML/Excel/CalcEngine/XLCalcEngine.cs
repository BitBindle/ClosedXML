using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Excel.CalcEngine.Visitors;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Exceptions;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// CalcEngine parses strings and returns Expression objects that can
    /// be evaluated.
    /// </summary>
    /// <remarks>
    /// <para>This class has three extensibility points:</para>
    /// <para>Use the <b>RegisterFunction</b> method to define custom functions.</para>
    /// </remarks>
    internal class XLCalcEngine : ISheetListener, IWorkbookListener
    {
        private readonly CultureInfo _culture;
        private readonly FunctionRegistry _functions;
        private readonly FormulaParser _parser;
        private readonly CalculationVisitor _visitor;
        private DependencyTree? _dependencyTree;
        private XLCalculationChain? _chain;
        private HashSet<(XLWorksheet? Scope, string Formula)> _evaluatedNames = new();

        /// <summary>
        /// The nodes of the formulas of defined names. A lambda that calls itself evaluates its name for each call.
        /// </summary>
        private readonly Dictionary<string, ValueNode> _nameNodes = new();

        /// <summary>
        /// The areas that changed after the load of a workbook, before the dependency tree exists. The tree needs a
        /// parse of all formulas. So a change only adds its area here, and the first read of a result builds the tree.
        /// </summary>
        private readonly List<(XLWorksheet Sheet, Area Area)> _pendingChanges = new();

        /// <summary>
        /// The areas whose merged ranges or tables changed after the load of a workbook, before the dependency tree exists. The
        /// change can block a spill range for an input value of a data table, or allow it. It does not change the value of a cell.
        /// </summary>
        /// <remarks>
        /// After a load, a blocked dynamic array formula is always dirty. So only a workbook with a data table needs the areas.
        /// </remarks>
        private readonly HashSet<(XLWorksheet Sheet, Area Area)> _pendingSpillChanges = new();

        /// <summary>
        /// Did the workbook get a data table? The value stays <c>true</c> after the delete of the table.
        /// </summary>
        private bool _hasDataTable;

        /// <summary>
        /// The settings that changed after the load of a workbook, before the dependency tree exists.
        /// </summary>
        private CalculationSettings _pendingSettings;

        /// <summary>
        /// The numbers of the different workbooks that got values after the load of a workbook, before the dependency tree exists.
        /// </summary>
        private readonly HashSet<int> _pendingExternalBooks = [];

        /// <summary>
        /// The number of items in <see cref="_pendingChanges"/> that starts a search for areas that can be joined.
        /// </summary>
        private int _pendingChangesLimit = MinPendingChangesLimit;

        private const int MinPendingChangesLimit = 1024;

        /// <summary>
        /// The names of the tables that changed after the last update of the dependency tree. A change of a table only
        /// adds its name here. The next read of a result updates the areas of the formulas that depend on the tables.
        /// </summary>
        private readonly HashSet<string> _changedTables = new(XLTables.NameComparer);

        /// <summary>
        /// The sheets of the tables in <see cref="_changedTables"/>.
        /// </summary>
        private readonly HashSet<XLWorksheet> _changedTableSheets = new();

        /// <summary>
        /// Did a table get a new name after the last update of the dependency tree? The text of <c>INDIRECT</c> can have the
        /// old name or the new name.
        /// </summary>
        private bool _hasRenamedTable;

        /// <summary>
        /// The defined names that changed after the last update of the dependency tree. As for a table, a change only adds the
        /// name here. The scope is <c>null</c> for a name with the scope of the workbook.
        /// </summary>
        private readonly HashSet<(XLWorksheet? Scope, string Name)> _changedNames = new();

        /// <summary>
        /// The formulas that the load of the workbook calculated, or whose results it set. The value is <c>null</c> after the
        /// load.
        /// </summary>
        private List<(XLWorksheet Sheet, Point Point, XLCellFormula Formula)>? _formulasCalculatedInLoad;

        /// <summary>
        /// Can a formula have a result from a file, while no dependency tree exists? If not, each formula is dirty
        /// until the engine builds the tree.
        /// </summary>
        private bool _hasLoadedResults;

        /// <summary>
        /// Is a recalculation in progress? Code of the caller can evaluate a formula during a recalculation.
        /// </summary>
        private bool _isRecalculating;

        /// <summary>
        /// <see cref="CalculateSpills"/> calculated the workbook, and no content changed after it.
        /// </summary>
        internal bool SpillsAreCurrent { get; private set; }

        /// <summary>
        /// The number of changes that can make a formula of the workbook dirty.
        /// </summary>
        internal long ContentVersion { get; private set; }

        /// <inheritdoc cref="_isRecalculating"/>
        internal bool IsRecalculating => _isRecalculating;

        /// <summary>
        /// The culture for the text of a number. The minus sign is always a hyphen, because .NET has other signs for some cultures,
        /// e.g. in Hebrew.
        /// </summary>
        internal CultureInfo NumberTextCulture => field ??= GetNumberTextCulture(_culture);

        private static CultureInfo GetNumberTextCulture(CultureInfo culture)
        {
            if (culture.NumberFormat.NegativeSign == "-")
                return culture;

            var result = (CultureInfo)culture.Clone();
            result.NumberFormat.NegativeSign = "-";
            return result;
        }

        /// <param name="culture">The culture of the conversions in formulas.</param>
        /// <param name="wrongArgumentCountAsErrorValue">See <see cref="LoadOptions.WrongArgumentCountAsErrorValue"/>.</param>
        public XLCalcEngine(CultureInfo culture, bool wrongArgumentCountAsErrorValue = false)
        {
            _culture = culture.WithGregorianCalendar();
            _functions = GetFunctionTable();
            _parser = new FormulaParser(_functions, wrongArgumentCountAsErrorValue);
            _visitor = new CalculationVisitor(_functions);
            _dependencyTree = null;
            _chain = null;
        }

        /// <summary>
        /// Parses a string into an <see cref="Formula"/>.
        /// </summary>
        /// <param name="expression">String to parse.</param>
        /// <returns>An formula that can be evaluated.</returns>
        public Formula Parse(string expression)
        {
            var formula = _parser.GetAst(expression, isA1: true);
            formula.MarkLastOperation();
            return formula;
        }

        /// <summary>
        /// Throw if <see cref="AddNormalFormula"/> throws for a formula that the parser can't read. Call it before a change
        /// that the exception must not stop in the middle.
        /// </summary>
        internal void ThrowIfNotAddable(XLCellFormula formula)
        {
            if (_chain is not null && _dependencyTree is not null)
                formula.GetAst(this);
        }

        /// <summary>
        /// Add an array formula to the calc engine to manage dirty tracking and evaluation.
        /// </summary>
        internal void AddArrayFormula(Area range, XLCellFormula arrayFormula, XLWorksheet sheet)
        {
            OnContentChanged();
            if (_chain is not null && _dependencyTree is not null)
            {
                var area = new SheetArea(sheet.Name, range);
                _dependencyTree.AddFormula(area, arrayFormula, sheet.Workbook);
                _chain.AppendArea(area);
            }
        }

        /// <summary>
        /// Add a formula to the calc engine to manage dirty tracking and evaluation.
        /// </summary>
        /// <param name="point">The cell of the formula.</param>
        /// <param name="sheetName">The name of the sheet of the formula.</param>
        /// <param name="formula">The formula.</param>
        /// <param name="workbook">The workbook of the formula.</param>
        /// <param name="skipUnparsable">Do not throw for a formula that the parser can't read?</param>
        internal void AddNormalFormula(SheetPoint point, string sheetName, XLCellFormula formula, XLWorkbook workbook, bool skipUnparsable)
        {
            _hasDataTable |= formula.Type == FormulaType.DataTable;
            OnContentChanged();
            if (_chain is not null && _dependencyTree is not null)
            {
                var pointArea = new SheetArea(sheetName, formula.Type == FormulaType.DataTable ? formula.Range : new Area(point.Point));
                try
                {
                    _dependencyTree.AddFormula(pointArea, formula, workbook);
                }
                catch (ExpressionParseException) when (skipUnparsable)
                {
                    // The calculation of the cell throws the same exception and reports the cell.
                }

                _chain.AddLast(point);
            }
        }

        /// <summary>
        /// Throw the exception that <see cref="AddNormalFormula"/> throws for the formula. The caller calls the method before its
        /// first change.
        /// </summary>
        internal void ThrowIfUnparsable(XLCellFormula formula)
        {
            // Without the tree, only the calculation reads the formula.
            if (_dependencyTree is not null)
                _ = formula.GetAst(this);
        }

        /// <summary>
        /// Remove formula from dependency tree (=precedents won't mark
        /// it as dirty) and remove <paramref name="point"/> from the chain.
        /// Note that even if formula is used by many cells (e.g. array formula),
        /// it is fully removed from dependency tree, but each cells referencing
        /// the formula must be removed individually from calc chain.
        /// </summary>
        internal void RemoveFormula(SheetPoint point, XLCellFormula formula)
        {
            OnContentChanged();
            if (_chain is not null && _dependencyTree is not null)
            {
                _dependencyTree.RemoveFormula(formula);

                // A write of a formula that the parser can't read throws. The cell has the formula, but the chain does not.
                if (_chain.Contains(point))
                    _chain.Remove(point);
            }
        }

        /// <summary>
        /// Call after a clear of all cells of a sheet. All formulas become dirty, as after a delete of some rows.
        /// </summary>
        internal void OnClearedSheet(XLWorksheet sheet)
        {
            // The chain and the tree have the removed formulas.
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        internal void OnAddedSheet(XLWorksheet sheet)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        internal void OnDeletingSheet(XLWorksheet sheet)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        internal void OnMovedSheet(XLWorksheet sheet)
        {
            // 3D references depend on the order of sheets.
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        public void OnInsertAreaAndShiftDown(XLWorksheet sheet, Area area)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        public void OnInsertAreaAndShiftRight(XLWorksheet sheet, Area area)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        public void OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        public void OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            Purge(sheet.Workbook.WorksheetsInternal);
        }

        private void Purge(XLWorksheets sheets)
        {
            ForgetChainAndTree();

            // Mark everything as dirty, because there can be stale values
            foreach (var sheet in sheets)
            {
                sheet.Internals.CellsCollection.FormulaSlice.MarkDirty(Area.Full);
            }
        }

        private void ForgetChainAndTree()
        {
            OnContentChanged();
            _dependencyTree = null;
            _chain = null;
            ForgetPendingChanges();
        }

        internal void MarkDirty(XLWorksheet sheet, Point point)
        {
            MarkDirty(sheet, new Area(point, point));
        }

        internal void MarkDirty(XLWorksheet sheet, Area area)
        {
            OnContentChanged();
            if (!HasCleanFormulas)
                return;

            OnHeaderCellsChanged(sheet, area);
            if (_dependencyTree is not null)
            {
                var bookArea = new SheetArea(sheet.Name, area);
                _dependencyTree.MarkDirty(bookArea);
            }
            else
            {
                AddPendingChange(sheet, area);
            }
        }

        /// <summary>
        /// Can a formula be clean? Without a tree and a result of a file, all formulas are dirty.
        /// </summary>
        private bool HasCleanFormulas => _dependencyTree is not null || _hasLoadedResults;

        /// <summary>
        /// A header cell has the name of a column, so its change can change the areas of the structured references.
        /// </summary>
        private void OnHeaderCellsChanged(XLWorksheet sheet, Area area)
        {
            foreach (var table in sheet.Tables)
            {
                if (table.IsHeaderRowIn(area))
                    OnTableChanged(sheet, table.Name);
            }
        }

        /// <summary>
        /// Call after a change of the area, the rows or the fields of a table, and after an add or a remove. Also call it for the
        /// old name and the new name of a table, if the formulas do not get the new name.
        /// </summary>
        /// <param name="sheet">The sheet of the table.</param>
        /// <param name="tableName">The name of the table.</param>
        internal void OnTableChanged(XLWorksheet sheet, string tableName)
        {
            OnContentChanged();
            if (!HasCleanFormulas)
                return;

            _changedTables.Add(tableName);
            _changedTableSheets.Add(sheet);
            AddFunctionOfTable(tableName);
        }

        /// <summary>
        /// The name of a function is a value only if no table has the text, e.g. <c>YEAR</c> in <c>TYPE(YEAR)</c>. The dependencies of
        /// the formula have the text as a name.
        /// </summary>
        private void AddFunctionOfTable(string tableName)
        {
            if (FunctionNames.IsFunction(tableName))
                _changedNames.Add((null, tableName));
        }

        /// <summary>
        /// Call after a rename of a table. The formulas already have the new name. They keep their results, so they do not
        /// become dirty.
        /// </summary>
        /// <param name="oldName">The old name of the table.</param>
        /// <param name="table">The table with its new name.</param>
        /// <param name="isNewNameUsed">Did a formula have the new name before the rename? It now gets a different result.</param>
        internal void OnTableRenamed(string oldName, XLTable table, bool isNewNameUsed)
        {
            OnContentChanged();

            if (!HasCleanFormulas)
                return;

            // The filter gets the name of the table, so it can give a different answer, also for a different case.
            if (table.Worksheet.Workbook.CalculationNameFilter is not null)
                OnTableChanged(table.Worksheet, table.Name);

            // The text of a formula also has the new case of the name.
            OnFormulaTextChanged(table.Worksheet.Workbook);

            // INDIRECT also ignores the case of a name.
            if (XLTables.NameComparer.Equals(oldName, table.Name))
                return;

            AddFunctionOfTable(oldName);
            AddFunctionOfTable(table.Name);
            _hasRenamedTable = true;
            _dependencyTree?.RenameTable(oldName, table.Name);

            var isChanged = _changedTables.Remove(oldName);
            if (isChanged || isNewNameUsed)
                OnTableChanged(table.Worksheet, table.Name);
        }

        /// <summary>
        /// Call after an add or a delete of a defined name, and after a change of its formula.
        /// </summary>
        /// <param name="scope">The sheet of the name, or <c>null</c> for a name with the scope of the workbook.</param>
        /// <param name="name">The name. For a rename, call the method for the old name and the new name.</param>
        internal void OnNameChanged(XLWorksheet? scope, string name)
        {
            OnContentChanged();
            if (HasCleanFormulas)
                _changedNames.Add((scope, name));
        }

        /// <summary>
        /// Call after a change of the rows that a filter hides. Each formula that can call <c>SUBTOTAL</c> becomes dirty,
        /// also if it does not read these rows.
        /// </summary>
        internal void OnFilterChanged()
        {
            OnContentChanged();
            OnSettingChanged(CalculationSettings.FilteredRows);
        }

        /// <summary>
        /// Call after a change of the date system. Each formula becomes dirty, because each cell with a date has a different number.
        /// </summary>
        internal void OnDateSystemChanged(XLWorkbook wb)
        {
            Purge(wb.WorksheetsInternal);
        }

        /// <summary>
        /// Call after a change of the calculation mode. Each formula that can call <c>INFO</c> becomes dirty.
        /// </summary>
        internal void OnCalculationModeChanged(XLWorkbook wb)
        {
            OnFunctionSettingChanged(wb, CalculationSettings.CalculationMode, "INFO");
        }

        /// <summary>
        /// Call after the workbook has a new file. Each formula that can call <c>CELL</c> or <c>INDIRECT</c> becomes dirty.
        /// </summary>
        internal void OnFileNameChanged(XLWorkbook wb)
        {
            OnFunctionSettingChanged(wb, CalculationSettings.FileName, "CELL", "INDIRECT");
        }

        /// <summary>
        /// Call after the text of formulas changed, but not their values. Each formula that can call <c>FORMULATEXT</c>
        /// becomes dirty.
        /// </summary>
        /// <returns>Can the workbook have such a formula?</returns>
        internal bool OnFormulaTextChanged(XLWorkbook wb)
        {
            return OnFunctionSettingChanged(wb, CalculationSettings.FormulaText, "FORMULATEXT");
        }

        /// <summary>
        /// Call after a change of the values that the workbook has for a different workbook. Each formula with a reference to this
        /// different workbook becomes dirty.
        /// </summary>
        /// <param name="wb">The workbook.</param>
        /// <param name="number">The number of the different workbook in a formula.</param>
        internal void OnExternalBookChanged(XLWorkbook wb, int number)
        {
            if (!HasCleanFormulas || !ContainsText(wb, [$"[{number}]"]))
                return;

            OnContentChanged();
            if (_dependencyTree is not null)
                _dependencyTree.MarkExternalBookDependentsDirty(number);
            else if (_hasLoadedResults)
                _pendingExternalBooks.Add(number);
        }

        private bool OnFunctionSettingChanged(XLWorkbook wb, CalculationSettings setting, params string[] functionNames)
        {
            // Few workbooks have one of the functions. Without them, a loaded workbook does not need the dependency tree, and a
            // formula with unknown dependencies keeps its result.
            if (!HasCleanFormulas || !ContainsText(wb, functionNames))
                return false;

            OnContentChanged();
            OnSettingChanged(setting);
            return true;
        }

        private void OnSettingChanged(CalculationSettings setting)
        {
            if (_dependencyTree is not null)
                _dependencyTree.MarkSettingDependentsDirty(setting);
            else if (_hasLoadedResults)
                _pendingSettings |= setting;
        }

        /// <summary>
        /// Does a formula or a defined name contain one of the <paramref name="texts"/>? The text can also be a part of a different
        /// name.
        /// </summary>
        private static bool ContainsText(XLWorkbook wb, string[] texts)
        {
            if (NamesContainText(wb.DefinedNamesInternal))
                return true;

            foreach (var sheet in wb.WorksheetsInternal)
            {
                if (NamesContainText(sheet.DefinedNames))
                    return true;

                using var enumerator = sheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full);
                while (enumerator.MoveNext())
                {
                    if (enumerator.Current is { } formula && ContainsName(formula.A1))
                        return true;
                }
            }

            return false;

            bool NamesContainText(XLDefinedNames names) => names.Any<XLDefinedName>(x => ContainsName(x.RefersTo));

            bool ContainsName(string formula) => texts.Any(x => formula.Contains(x, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Call before the load of a workbook.
        /// </summary>
        internal void OnLoading() => _formulasCalculatedInLoad = new();

        /// <summary>
        /// Call after the load sets a result that the file does not have, or if the result in the file can be wrong. The formula and
        /// its dependents need a calculation.
        /// </summary>
        internal void OnResultSetInLoad(XLWorksheet sheet, Point point, XLCellFormula formula)
        {
            _formulasCalculatedInLoad?.Add((sheet, point, formula));
        }

        /// <summary>
        /// Call after the load of a workbook. A formula with a value in the file is not dirty. A formula without a
        /// value is dirty.
        /// </summary>
        internal void OnLoaded(XLWorkbook wb)
        {
            ForgetChainAndTree();
            _hasLoadedResults = wb.WorksheetsInternal.Any<XLWorksheet>(x => !x.Internals.CellsCollection.FormulaSlice.IsEmpty);

            // The load did not have all sheets and tables, so the results can be wrong.
            foreach (var (sheet, point, formula) in _formulasCalculatedInLoad ?? [])
            {
                formula.IsDirty = true;
                AddPendingChange(sheet, GetResultArea(formula, point));
            }

            _formulasCalculatedInLoad = null;
        }

        private bool HasChangedTables => _changedTables.Count > 0 || _hasRenamedTable;

        /// <summary>
        /// Did the content change without a mark of the dependent formulas?
        /// </summary>
        internal bool HasPendingChanges => _pendingChanges.Count > 0 || _pendingSpillChanges.Count > 0 || HasChangedTables || _changedNames.Count > 0 || _pendingSettings != CalculationSettings.None || _pendingExternalBooks.Count > 0;

        /// <summary>
        /// Mark the formulas that depend on a change after the load, or on a change of a table or a defined name, as dirty. Call
        /// it before code reads <see cref="XLCellFormula.IsDirty"/> of a formula.
        /// </summary>
        internal void ApplyPendingChanges(XLWorkbook wb)
        {
            // An unparsable formula fails or throws when it is calculated, so the tree can skip it.
            if (!HasPendingChanges)
                return;

            ReadFieldNamesBeforeCalculation(wb);
            EnsureChainAndTree(wb, skipUnparsable: true);
        }

        private void AddPendingChange(XLWorksheet sheet, Area area)
        {
            // Code often writes the cells of a row or a column one after the other, so join the areas to a larger one.
            while (_pendingChanges.Count > 0 && _pendingChanges[^1] is var last && ReferenceEquals(last.Sheet, sheet) &&
                   TryJoin(last.Area, area) is { } joined)
            {
                area = joined;
                _pendingChanges.RemoveAt(_pendingChanges.Count - 1);
            }

            _pendingChanges.Add((sheet, area));
            if (_pendingChanges.Count >= _pendingChangesLimit)
                CompactPendingChanges();

            static Area? TryJoin(Area first, Area second)
            {
                if (first.Covers(second))
                    return first;

                var haveSameColumns = first.LeftColumn == second.LeftColumn && first.RightColumn == second.RightColumn;
                if (haveSameColumns && first.BottomRow + 1 == second.TopRow)
                    return new Area(first.TopRow, first.LeftColumn, second.BottomRow, second.RightColumn);

                var haveSameRows = first.TopRow == second.TopRow && first.BottomRow == second.BottomRow;
                if (haveSameRows && first.RightColumn + 1 == second.LeftColumn)
                    return new Area(first.TopRow, first.LeftColumn, second.BottomRow, second.RightColumn);

                return null;
            }
        }

        /// <summary>
        /// Remove duplicates and join the areas of the same columns, so that the memory does not grow with each change.
        /// The areas contain the same cells as before. A larger area would mark formulas that no change affects.
        /// </summary>
        private void CompactPendingChanges()
        {
            var changes = _pendingChanges
                .GroupBy(x => (x.Sheet, x.Area.LeftColumn, x.Area.RightColumn))
                .SelectMany(x => x.OrderBy(change => change.Area.TopRow))
                .ToList();
            _pendingChanges.Clear();
            foreach (var change in changes)
            {
                if (_pendingChanges.Count > 0 && _pendingChanges[^1] is var last && ReferenceEquals(last.Sheet, change.Sheet) &&
                    last.Area.LeftColumn == change.Area.LeftColumn && last.Area.RightColumn == change.Area.RightColumn &&
                    change.Area.TopRow <= last.Area.BottomRow + 1)
                {
                    _pendingChanges[^1] = (last.Sheet, last.Area.Range(change.Area));
                }
                else
                {
                    _pendingChanges.Add(change);
                }
            }

            // If most of the areas stay, a compaction for each change would be slow.
            _pendingChangesLimit = Math.Max(MinPendingChangesLimit, 2 * _pendingChanges.Count);
        }

        private void ForgetPendingChanges()
        {
            _hasLoadedResults = false;
            _pendingSettings = CalculationSettings.None;
            _pendingExternalBooks.Clear();
            _pendingChanges.Clear();
            _pendingSpillChanges.Clear();
            _pendingChangesLimit = MinPendingChangesLimit;
            ForgetChangedObjects();
        }

        private void ForgetChangedObjects()
        {
            _changedTables.Clear();
            _hasRenamedTable = false;
            _changedTableSheets.Clear();
            _changedNames.Clear();
        }

        /// <summary>
        /// A formula or a value changed, so <see cref="CalculateSpills"/> can have a different result.
        /// </summary>
        internal void OnContentChanged()
        {
            SpillsAreCurrent = false;
            ContentVersion++;
        }

        /// <summary>
        /// Calculate the workbook, if it has a dirty dynamic array formula or a dirty data table. Then the cells have the values
        /// of the spill ranges and of the data tables. Call it before code reads the cells of the workbook without a formula. A
        /// formula that can't be calculated stays dirty, with its dependents. It fails when code reads its value.
        /// </summary>
        internal void CalculateSpills(XLWorkbook wb)
        {
            // Without a change, the calculation fails for the same formulas. So don't repeat it for each cell.
            if (SpillsAreCurrent || _isRecalculating)
                return;

            ApplyPendingChanges(wb);
            if (HasDirtyFormula(wb))
                CalculateFormulas(wb);

            SpillsAreCurrent = true;

            static bool HasDirtyFormula(XLWorkbook wb)
            {
                foreach (var sheet in wb.WorksheetsInternal)
                {
                    var formulas = sheet.Internals.CellsCollection.FormulaSlice;
                    if (formulas.Spills.HasDirtyFormula || formulas.GetDataTables().Any(static x => x.IsDirty))
                        return true;
                }

                return false;
            }
        }

        /// <summary>
        /// Calculate all formulas that need it. A formula that can't be calculated keeps its value and stays dirty, with
        /// its dependents. It does not stop the calculation of the other formulas.
        /// </summary>
        internal void CalculateFormulas(XLWorkbook wb)
        {
            var failed = new List<IXLCell>();
            try
            {
                Recalculate(wb, null, failed);
            }
            finally
            {
                // A cancellation can stop the calculation after a formula failed.
                foreach (var cell in failed)
                    MarkFailedDirty((XLCell)cell);
            }

            void MarkFailedDirty(XLCell cell)
            {
                if (cell.Formula is not { } formula)
                    return;

                // A dependent can use each cell of the formula, not only the first one.
                formula.IsDirty = true;
                MarkDirty(cell.Worksheet, GetResultArea(formula, cell.Point));
            }
        }

        private static Area GetResultArea(XLCellFormula formula, Point point)
        {
            return formula switch
            {
                { IsDynamic: true } => formula.GetSpillRange(point),
                { Type: FormulaType.Array or FormulaType.DataTable } => formula.Range,
                _ => new Area(point)
            };
        }

        /// <summary>
        /// Mark the formulas that read the <paramref name="area"/> as dirty. Unlike <see cref="MarkDirty(XLWorksheet, Area)"/>,
        /// build the dependency tree first if it doesn't exist.
        /// </summary>
        internal void MarkDependentsDirty(XLWorkbook wb, XLWorksheet sheet, Area area)
        {
            ReadFieldNamesBeforeCalculation(wb);

            // An unparsable formula fails or throws when it is calculated, so the tree can skip it.
            EnsureChainAndTree(wb, skipUnparsable: true);
            MarkDirty(sheet, area);
        }

        [MemberNotNull(nameof(_chain), nameof(_dependencyTree))]
        private void EnsureChainAndTree(XLWorkbook wb, bool skipUnparsable)
        {
            // Lazy, so initialize chain from wb, if it is empty
            if (_chain is null || _dependencyTree is null)
            {
                var chain = XLCalculationChain.CreateFrom(wb);
                var tree = DependencyTree.CreateFrom(wb, skipUnparsable, _hasLoadedResults);
                foreach (var (sheet, area) in _pendingChanges)
                    tree.MarkDirty(new SheetArea(sheet.Name, area));

                foreach (var (sheet, area) in _pendingSpillChanges)
                    tree.MarkSpillsDirty(new SheetArea(sheet.Name, area));

                if (HasChangedTables)
                {
                    tree.OnTablesChanged(_changedTables, _changedTableSheets, wb);

                    // The text of a structured reference depends on the table that contains the cell.
                    tree.MarkSettingDependentsDirty(CalculationSettings.FormulaText);
                }

                if (_changedNames.Count > 0)
                    tree.MarkNameDependentsDirty(_changedNames, wb);

                if (_pendingSettings != CalculationSettings.None)
                    tree.MarkSettingDependentsDirty(_pendingSettings);

                foreach (var number in _pendingExternalBooks)
                    tree.MarkExternalBookDependentsDirty(number);

                // If an exception occurs before, the engine keeps the changes for the next build of the tree.
                _chain = chain;
                _dependencyTree = tree;
                ForgetPendingChanges();
            }
            else if (HasChangedTables || _changedNames.Count > 0)
            {
                if (HasChangedTables)
                {
                    _dependencyTree.OnTablesChanged(_changedTables, _changedTableSheets, wb);
                    _dependencyTree.MarkSettingDependentsDirty(CalculationSettings.FormulaText);
                }

                if (_changedNames.Count > 0)
                    _dependencyTree.OnNamesChanged(_changedNames, wb);

                ForgetChangedObjects();
            }
        }

        /// <summary>
        /// Recalculate a workbook or a sheet.
        /// </summary>
        /// <param name="wb">The workbook.</param>
        /// <param name="recalculateSheetName">If set, only the formulas of this sheet are recalculated.</param>
        /// <param name="failed">
        /// If <c>null</c>, a cell that fails stops the recalculation with an exception. Otherwise a cell that is
        /// part of a cycle or whose formula throws keeps its value and is added to this collection. A cancellation
        /// still stops the recalculation.
        /// </param>
        /// <param name="records">
        /// If not <c>null</c>, each formula cell that uses an operation of a <see cref="XLCalculationRecordKind"/>
        /// is added to this collection, one time for each kind.
        /// </param>
        /// <remarks>
        /// The size of a spill range is known only after the calculation of its formula. So the recalculation goes
        /// through the chain again when a change of a spill range marks a calculated formula as dirty. If the spill
        /// range of a formula never stops changing, the formula is part of a cycle.
        /// </remarks>
        internal void Recalculate(XLWorkbook wb, string? recalculateSheetName, ICollection<IXLCell>? failed = null, ICollection<XLCalculationRecord>? records = null)
        {
            RecalculateOneTime(wb, recalculateSheetName, failed, records, results: null);
            if (_isRecalculating || _changedTables.Count == 0)
                return;

            // A new result of a header formula can be a name that a reference cannot have. Then the formulas of the column have
            // new results, and they can change a header of a different table. Two names can replace each other without an end.
            var results = CellResults.Create(failed, records);
            try
            {
                var tableCount = wb.WorksheetsInternal.Sum<XLWorksheet>(sheet => sheet.Tables.Count<XLTable>());
                for (var i = 0; i < tableCount && _changedTables.Count > 0; ++i)
                    RecalculateOneTime(wb, recalculateSheetName, failed, records, results);
            }
            finally
            {
                // The caller needs the failed cells also after an exception, because they are no longer dirty.
                results?.ReplaceIn(failed, records);
            }
        }

        /// <param name="wb">The workbook.</param>
        /// <param name="recalculateSheetName">If set, only the formulas of this sheet are recalculated.</param>
        /// <param name="failed">The collection for the failed cells.</param>
        /// <param name="records">The collection for the records.</param>
        /// <param name="results">
        /// If not <c>null</c>, the method adds the failed cells and the records to this object and not to the collections.
        /// </param>
        private void RecalculateOneTime(XLWorkbook wb, string? recalculateSheetName, ICollection<IXLCell>? failed, ICollection<XLCalculationRecord>? records, CellResults? results)
        {
            ReadFieldNamesBeforeCalculation(wb);

            // An exception can stop the recalculation when some spills are not calculated.
            OnContentChanged();
            var isOuterRecalculating = _isRecalculating;
            _isRecalculating = true;

            // The evaluation of a name can calculate the workbook. A cell can use the same name without a cycle.
            var outerEvaluatedNames = _evaluatedNames;
            _evaluatedNames = new HashSet<(XLWorksheet? Scope, string Formula)>();
            try
            {
                var dynamicFormulaCount = wb.WorksheetsInternal.Sum<XLWorksheet>(x => x.Internals.CellsCollection.FormulaSlice.Spills.Count);
                var passes = dynamicFormulaCount == 0 ? null : new SpillPasses(dynamicFormulaCount);
                var ownResults = passes is null || results is not null ? null : CellResults.Create(failed, records);
                try
                {
                    RecalculateChain(wb, recalculateSheetName, failed, records, passes, results ?? ownResults);
                }
                finally
                {
                    ownResults?.CopyTo(failed, records);
                }
            }
            finally
            {
                _isRecalculating = isOuterRecalculating;
                _evaluatedNames = outerEvaluatedNames;
                ReadFieldNamesAfterCalculation(wb);
            }
        }

        /// <summary>
        /// The calculation can give new results to header formulas. Put these names in the formulas of the workbook before other
        /// code can use the same names for different columns.
        /// </summary>
        private void ReadFieldNamesAfterCalculation(XLWorkbook wb)
        {
            if (_isRecalculating)
                return;

            foreach (var sheet in wb.WorksheetsInternal)
            {
                foreach (var table in sheet.Tables)
                    table.ReadFieldNamesAfterCalculation();
            }
        }

        /// <summary>
        /// Read the names of the table columns before the engine reads the formulas. A later read for each formula is slower.
        /// </summary>
        private void ReadFieldNamesBeforeCalculation(XLWorkbook wb)
        {
            if (_isRecalculating)
                return;

            foreach (var sheet in wb.WorksheetsInternal)
            {
                foreach (var table in sheet.Tables)
                    table.ReadFieldNamesBeforeCalculation();
            }
        }

        private void RecalculateChain(XLWorkbook wb, string? recalculateSheetName, ICollection<IXLCell>? failed, ICollection<XLCalculationRecord>? records, SpillPasses? passes, CellResults? results)
        {
            // A formula of the file that the parser can't read keeps its value. It throws only if it is dirty.
            EnsureChainAndTree(wb, skipUnparsable: failed is not null || _hasLoadedResults);

            var sheetMap = wb.WorksheetsInternal
                .ToDictionary<XLWorksheet, string, (XLWorksheet Sheet, ValueSlice ValueSlice, FormulaSlice FormulaSlice)>(
                    sheet => sheet.Name,
                    sheet => (sheet, sheet.Internals.CellsCollection.ValueSlice, sheet.Internals.CellsCollection.FormulaSlice),
                    XLHelper.SheetComparer);

            // A recalculation without records also replaces the recorder of the thread. Else a recalculation that
            // runs during another one (e.g. from code in the collection of records) reports into its current cell.
            var outerRecorder = CalculationRecorder.Current;
            var recorder = records is null ? null : new CalculationRecorder(records);
            CalculationRecorder.Current = recorder;
            try
            {
                // Each outer loop moves chain one cell ahead.
                while (_chain.MoveAhead() || TryStartNextPass())
                {
                    // Inner loop that pushes supporting formulas ahead of current.
                    // It ends when a cell has been calculated and thus chain can move ahead.
                    while (true)
                    {
                        var current = _chain.Current;
                        var sheetName = current.SheetName;

                        // Skip dirty cells from sheets that are not being recalculated
                        if (recalculateSheetName is not null && !XLHelper.SheetComparer.Equals(sheetName, recalculateSheetName))
                        {
                            // Even though cell is dirty, it's in the ignored sheet and
                            // thus chain can move ahead.
                            break;
                        }

                        if (!sheetMap.TryGetValue(sheetName, out var sheetInfo))
                        {
                            throw new InvalidOperationException($"Sheet of a calc chain cell {current} doesn't exist in the workbook.");
                        }

                        var cellFormula = sheetInfo.FormulaSlice.Get(current.Point);
                        if (cellFormula is null)
                        {
                            throw new InvalidOperationException($"Calculation chain contains a {current}, but the cell doesn't contain a formula.");
                        }

                        if (_chain.IsCurrentInCycle)
                        {
                            if (failed is null)
                                throw new InvalidOperationException($"Formula in a cell {current} is part of a cycle.");

                            AddFailedCell(failed, cellFormula, sheetInfo.Sheet, current.Point, results);
                            break;
                        }

                        if (!cellFormula.IsDirty)
                            break;

                        try
                        {
                            // The records of an array formula go to its first cell, the cell with the formula.
                            recorder?.BeginCell(sheetInfo.Sheet, GetFormulaCell(cellFormula, current).Point);
                            if (cellFormula.IsDynamic)
                            {
                                passes?.ThrowIfInCycle(cellFormula, current);
                                var (oldRange, newRange) = ApplyDynamicFormula(cellFormula, current.Point, sheetInfo.Sheet, recalculateSheetName);
                                cellFormula.IsDirty = false;
                                if (oldRange != newRange)
                                {
                                    passes?.CountRangeChange(cellFormula);
                                    if (MarkSpillDirty(cellFormula, sheetName, oldRange, newRange) && passes is not null)
                                        passes.NeedsNextPass = true;
                                }
                            }
                            else
                            {
                                ApplyFormula(cellFormula, current.Point, sheetInfo.Sheet, sheetInfo.ValueSlice,
                                    recalculateSheetName);
                                cellFormula.IsDirty = false;
                            }
                        }
                        catch (GettingDataException ex)
                        {
                            // The engine evaluates the cell again after the dirty cell.
                            recorder?.DiscardCell();
                            _chain.MoveToCurrent(ex.Point);
                            continue;
                        }
                        catch (Exception ex) when (failed is not null && ex is not (OperationCanceledException or OutOfMemoryException))
                        {
                            // The records go to the collection after the cell is no longer dirty. An exception
                            // of a collection is not a failure of the formula, so it stops the recalculation.
                            var failedKinds = recorder?.TakeCell() ?? default;
                            AddFailedCell(failed, cellFormula, sheetInfo.Sheet, current.Point, results);
                            WriteRecords(failedKinds);

                            break;
                        }

                        _formulasCalculatedInLoad?.Add((sheetInfo.Sheet, current.Point, cellFormula));
                        results?.OnCalculated(GetFormulaCell(cellFormula, current));
                        if (recorder is not null)
                            WriteRecords(recorder.TakeCell());

                        // Break out of the inner loop, a dirty cell has been
                        // calculated and thus chain can move ahead.
                        break;
                    }
                }
            }
            finally
            {
                CalculationRecorder.Current = outerRecorder;

                // Super important to clean up the chain for next recalculation.
                // Chain contains shared data and not cleaning it would cause hard
                // to diagnose issues.
                _chain.Reset();
            }

            bool TryStartNextPass()
            {
                if (passes is not { NeedsNextPass: true })
                    return false;

                passes.NeedsNextPass = false;
                _chain.Reset();
                return _chain.MoveAhead();
            }

            void WriteRecords(CalculationRecorder.CellKinds kinds)
            {
                if (results is null)
                    recorder?.Write(kinds);
                else if (kinds.Sheet is not null)
                    results.Records[new SheetPoint(kinds.Sheet.Name, kinds.Point)] = kinds;
            }
        }

        private static void AddFailedCell(ICollection<IXLCell> failed, XLCellFormula formula, XLWorksheet sheet, Point point, CellResults? results)
        {
            // The cell keeps its value. Its dependents use that value, because the cell is no longer dirty.
            formula.IsDirty = false;
            var cell = sheet.Cell(point.Row, point.Column);
            if (results is null)
                failed.Add(cell);
            else
                results.OnFailed(GetFormulaCell(formula, new SheetPoint(sheet.Name, point)), cell);
        }

        /// <summary>
        /// Get the cell that has the formula. An array formula can be calculated through each cell of its range.
        /// </summary>
        internal static SheetPoint GetFormulaCell(XLCellFormula formula, SheetPoint current)
        {
            return formula.Type == FormulaType.Array ? new SheetPoint(current.SheetName, formula.Range.FirstPoint) : current;
        }

        /// <summary>
        /// Mark the formulas that a change of a spill range affects as dirty.
        /// </summary>
        /// <returns><c>true</c> if a formula became dirty.</returns>
        private bool MarkSpillDirty(XLCellFormula formula, string sheetName, Area oldRange, Area newRange)
        {
            Debug.Assert(_dependencyTree is not null);
            var oldMarked = _dependencyTree.MarkDirty(new SheetArea(sheetName, oldRange), formula);
            var newMarked = _dependencyTree.MarkDirty(new SheetArea(sheetName, newRange), formula);
            return oldMarked || newMarked;
        }

        /// <summary>
        /// Mark the formulas that need a cell of the area for a spill range as dirty.
        /// </summary>
        internal void MarkSpillsDirty(XLWorksheet sheet, Area area)
        {
            OnContentChanged();
            if (_dependencyTree is not null)
                _dependencyTree.MarkSpillsDirty(new SheetArea(sheet.Name, area));
            else if (_hasLoadedResults && _hasDataTable)
                _pendingSpillChanges.Add((sheet, area));
        }

        /// <summary>
        /// Calculate a dynamic array formula and put the result in the cells.
        /// </summary>
        /// <returns>The spill range before and after the calculation.</returns>
        private (Area OldRange, Area NewRange) ApplyDynamicFormula(XLCellFormula formula, Point point, XLWorksheet sheet, string? recalculateSheetName)
        {
            Debug.Assert(_dependencyTree is not null);
            var (spillArea, values) = CalculateSpill(formula, point, sheet, recalculateSheetName, whatIf: null);
            _dependencyTree.SetSpillArea(new SheetPoint(sheet.Name, point), formula, spillArea);
            var oldRange = sheet.Internals.CellsCollection.FormulaSlice.Spills.SetValues(point, formula, values);
            return (oldRange, formula.GetSpillRange(point));
        }

        /// <summary>
        /// Calculate the result of a dynamic array formula, but do not change the cells.
        /// </summary>
        /// <returns>
        /// The area that the result needs and the values. If a different cell, a merged range or a table blocks the area, or if the
        /// result is too large, the only value is <c>#SPILL!</c>.
        /// </returns>
        private (Area SpillArea, XLCellValue[,] Values) CalculateSpill(XLCellFormula formula, Point point, XLWorksheet sheet, string? recalculateSheetName, WhatIf? whatIf)
        {
            var ctx = new CalcContext(this, _culture, sheet.Cell(point.Row, point.Column))
            {
                IsArrayCalculation = true,
                IsArrayFormula = true,
                RecalculateSheetName = recalculateSheetName,
                WhatIf = whatIf
            };
            var array = EvaluateArray(formula.A1, ctx);
            var spills = sheet.Internals.CellsCollection.FormulaSlice.Spills;
            var spillArea = new Area(point);
            XLCellValue[,]? values = null;
            if (array.Height <= XLHelper.MaxRowNumber - point.Row + 1 &&
                array.Width <= XLHelper.MaxColumnNumber - point.Column + 1 &&
                (long)array.Width * array.Height <= SpillTracker.MaxCells)
            {
                spillArea = new Area(point.Row, point.Column, point.Row + array.Height - 1, point.Column + array.Width - 1);
                if (spillArea == new Area(point) || !(whatIf?.IsBlocked(sheet, point, formula, spillArea) ?? spills.IsBlocked(point, formula, spillArea)))
                {
                    // Read all values before the first change of a cell. The read of a dirty cell stops the calculation.
                    values = ctx.AllocateArray<XLCellValue>(array.Height, array.Width);
                    for (var row = 0; row < array.Height; ++row)
                    {
                        ctx.ThrowIfCancelled();
                        for (var column = 0; column < array.Width; ++column)
                            values[row, column] = array[row, column].ToCellValue();
                    }
                }
            }

            return (spillArea, values ?? new XLCellValue[,] { { XLError.Spill } });
        }

        /// <summary>
        /// Calculate the values of all cells of a formula for the input values of a data table, but do not change the cells.
        /// </summary>
        internal XLCellValue[,] CalculateValues(XLCellFormula formula, Point point, XLWorksheet sheet, string? recalculateSheetName, WhatIf whatIf)
        {
            if (formula.IsDynamic)
                return CalculateSpill(formula, point, sheet, recalculateSheetName, whatIf).Values;

            if (formula.Type == FormulaType.Normal)
            {
                var address = new XLAddress(sheet, point.Row, point.Column, true, true);
                return new[,] { { EvaluateFormula(formula.A1, sheet.Workbook, sheet, address, recalculateSheetName: recalculateSheetName, whatIf: whatIf).ToCellValue() } };
            }

            var range = formula.Range;
            var masterCell = sheet.Cell(point.Row, point.Column);
            var array = EvaluateArrayFormula(formula.A1, masterCell, recalculateSheetName, whatIf).Broadcast(range.Height, range.Width);
            var ctx = new CalcContext(this, _culture, masterCell);
            var values = ctx.AllocateArray<XLCellValue>(range.Height, range.Width);
            for (var row = 0; row < range.Height; ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < range.Width; ++column)
                    values[row, column] = array[row, column].ToCellValue();
            }

            return values;
        }

        private void ApplyFormula(XLCellFormula formula, Point appliedPoint, XLWorksheet sheet, ValueSlice valueSlice, string? recalculateSheetName)
        {
            var formulaText = formula.A1;
            if (formula.Type == FormulaType.Normal)
            {
                var single = EvaluateFormula(
                    formulaText,
                    sheet.Workbook,
                    sheet,
                    new XLAddress(sheet, appliedPoint.Row, appliedPoint.Column, true, true),
                    recalculateSheetName: recalculateSheetName);
                valueSlice.SetCellValue(appliedPoint, single.ToCellValue());
            }
            else if (formula.Type == FormulaType.Array)
            {
                // The point can be any point in an array, so we can't use it.
                var range = formula.Range;
                var leftTopCorner = range.FirstPoint;
                var masterCell = sheet.Cell(leftTopCorner.Row, leftTopCorner.Column);
                var array = EvaluateArrayFormula(formulaText, masterCell, recalculateSheetName);

                // The array from formula can be smaller or larger than the
                // range of cells it should fit into. Broadcast it to the size.
                var result = array.Broadcast(range.Height, range.Width);

                // Copy value to the value slice
                for (var rowIdx = 0; rowIdx < result.Height; ++rowIdx)
                {
                    for (var colIdx = 0; colIdx < result.Width; ++colIdx)
                    {
                        var cellValue = result[rowIdx, colIdx];
                        var row = range.FirstPoint.Row + rowIdx;
                        var column = range.FirstPoint.Column + colIdx;
                        valueSlice.SetCellValue(new Point(row, column), cellValue.ToCellValue());
                    }
                }
            }
            else
            {
                Debug.Assert(formula.Type == FormulaType.DataTable && _dependencyTree is not null);
                var values = DataTableCalculation.Calculate(this, _culture, _dependencyTree, formula, sheet, recalculateSheetName);
                foreach (var point in formula.Range)
                    valueSlice.SetCellValue(point, values[point.Row - formula.Range.TopRow, point.Column - formula.Range.LeftColumn]);
            }
        }

        /// <summary>
        /// Evaluates a normal formula.
        /// </summary>
        /// <param name="expression">Expression to evaluate.</param>
        /// <param name="wb">Workbook where is formula being evaluated.</param>
        /// <param name="ws">Worksheet where is formula being evaluated.</param>
        /// <param name="address">Address of formula.</param>
        /// <param name="recursive">Should the data necessary for this formula (not deeper ones)
        /// be calculated recursively? Used only for non-cell calculations.</param>
        /// <param name="recalculateSheetName">
        /// If set, calculation  will allow dirty reads from other sheets than the passed one.
        /// </param>
        /// <param name="whatIf">The input values of a data table, or <c>null</c>.</param>
        /// <returns>The value of the expression.</returns>
        /// <remarks>
        /// If you are going to evaluate the same expression several times,
        /// it is more efficient to parse it only once using the <see cref="Parse"/>
        /// method and then using the Expression.Evaluate method to evaluate
        /// the parsed expression.
        /// </remarks>
        internal ScalarValue EvaluateFormula(string expression, XLWorkbook? wb = null, XLWorksheet? ws = null, IXLAddress? address = null, bool recursive = false, string? recalculateSheetName = null, WhatIf? whatIf = null)
        {
            if (wb is not null)
                CalculateSpills(wb);

            var ctx = new CalcContext(this, _culture, wb, ws, address, recursive)
            {
                RecalculateSheetName = recalculateSheetName,
                WhatIf = whatIf
            };
            var result = EvaluateFormula(expression, ctx);
            if (ctx.UseImplicitIntersection)
            {
                if (result.TryPickArray(out var array) && array is FirstResultArray results)
                    result = results.GetFirst();

                result = result.Match(
                    () => AnyValue.Blank,
                    logical => logical,
                    number => number,
                    text => text,
                    error => error,
                    array => array[0, 0].ToAnyValue(),
                    reference => reference);
            }

            return ToCellContentValue(result, ctx);
        }

        /// <summary>
        /// Evaluates a formula without implicit intersection of the result. A reference stays a reference, and an
        /// array stays an array. As <see cref="EvaluateFormula(string, XLWorkbook?, XLWorksheet?, IXLAddress?, bool, string?, WhatIf?)"/>
        /// with <c>recursive</c>, the engine calculates a dirty cell that the formula reads first.
        /// </summary>
        internal AnyValue EvaluateFormulaWithoutIntersection(string expression, XLWorksheet ws, IXLAddress? address)
        {
            CalculateSpills(ws.Workbook);
            var ctx = new CalcContext(this, _culture, ws.Workbook, ws, address, recursive: true);
            return FirstResultArray.ToAll(EvaluateFormula(expression, ctx));
        }

        private Array EvaluateArrayFormula(string expression, XLCell masterCell, string? recalculateSheetName, WhatIf? whatIf = null)
        {
            var ctx = new CalcContext(this, _culture, masterCell)
            {
                IsArrayCalculation = true,
                IsArrayFormula = true,
                RecalculateSheetName = recalculateSheetName,
                WhatIf = whatIf
            };
            return EvaluateArray(expression, ctx);
        }

        private Array EvaluateArray(string expression, CalcContext ctx)
        {
            var result = EvaluateFormula(expression, ctx);
            if (result.TryPickSingleOrMultiValue(out var single, out var multi, ctx))
                return new ScalarArray(single, 1, 1);

            return multi;
        }

        private ValueNode GetNameNode(string nameFormula)
        {
            if (_nameNodes.TryGetValue(nameFormula, out var node))
                return node;

            // Code can change the formulas of the names many times, so limit the memory.
            const int maxNodes = 1024;
            if (_nameNodes.Count >= maxNodes)
                _nameNodes.Clear();

            node = ParseNameFormula(nameFormula, isValid: true);
            _nameNodes.Add(nameFormula, node);
            return node;
        }

        /// <summary>
        /// Parse the formula of a defined name. The formula can still have a wrong number of arguments.
        /// </summary>
        /// <param name="nameFormula">The formula of the name.</param>
        /// <param name="isValid">
        /// Did the parser accept the formula when the name got it? This is not the case for a name of a different workbook.
        /// </param>
        internal ValueNode ParseNameFormula(string nameFormula, bool isValid)
        {
            return _parser.GetAst(nameFormula, isA1: true, isValid, isNameFormula: true).AstRoot;
        }

        /// <param name="nameFormula">The formula of the name.</param>
        /// <param name="nameScope">The sheet of the name, or <c>null</c> for a name with the scope of the workbook.</param>
        /// <param name="formulaContext">The context of the formula that uses the name.</param>
        internal AnyValue EvaluateName(string nameFormula, XLWorksheet? nameScope, CalcContext formulaContext)
        {
            FormulaParser.EnsureSufficientStack();

            // A name can refer to itself, e.g. through INDIRECT. The evaluation of a name formula in a scope
            // always gives the same result for a cell, so a repeated formula is a cycle that would overflow the stack.
            if (!_evaluatedNames.Add((nameScope, nameFormula)))
                throw new InvalidOperationException($"Name formula '{nameFormula}' is part of a cycle.");

            try
            {
                return GetNameNode(nameFormula).Accept(new CalcContext(formulaContext, nameScope), _visitor);
            }
            finally
            {
                _evaluatedNames.Remove((nameScope, nameFormula));
            }
        }

        /// <summary>
        /// Evaluate a text of a reference, e.g. for <c>INDIRECT</c>. The text can be a reference
        /// in A1 or R1C1 style, a structured reference or a name. Anything that isn't
        /// a reference is <c>#REF!</c>.
        /// </summary>
        internal AnyValue EvaluateReferenceText(string text, bool isA1, CalcContext ctx)
        {
            // The text T[[@Sales]] is the form of ClosedXML for a column. Excel needs an apostrophe before the character.
            if (ThisRowOperator.HasColumnWithoutApostrophe(text))
                return XLError.CellReference;

            ValueNode root;
            try
            {
                // The text has the form of a formula of a user, e.g. T[@Sales].
                root = _parser.GetAst(ThisRowOperator.Replace(text), isA1).AstRoot;
            }
            catch (ExpressionParseException)
            {
                return XLError.CellReference;
            }

            // A user can write the name of a table without the brackets.
            if (root is NameNode { Prefix: null } name && FormulaTransformation.IsTable(name.Name, ctx.Workbook, ctx.NameScope ?? (ctx.HasWorksheet ? ctx.Worksheet : null)))
                root = new StructuredReferenceNode(null, name.Name, StructuredReferenceArea.None, null, null);

            if (root is ReferenceNode referenceNode)
            {
                XLWorksheet? sheet = null;
                var prefix = referenceNode.Prefix;
                if (prefix is not null)
                {
                    if (prefix.File is not null || prefix.Sheet is null || !ctx.Workbook.TryGetWorksheet(prefix.Sheet, out sheet))
                        return XLError.CellReference;
                }

                var area = referenceNode.ReferenceArea;
                var isRelative = !isA1 && (
                    area.First.RowType == ReferenceAxisType.Relative || area.First.ColumnType == ReferenceAxisType.Relative ||
                    area.Second.RowType == ReferenceAxisType.Relative || area.Second.ColumnType == ReferenceAxisType.Relative);

                // A relative R1C1 reference needs a formula cell, but a name formula has none.
                if (isRelative && !ctx.HasFormulaAddress)
                    return XLError.CellReference;

                var anchor = isRelative ? ctx.FormulaPoint : default;
                return new Reference(new XLReference(area).ToRangeAddress(sheet, anchor));
            }

            // Excel does not read a different workbook that is not open.
            if (root is NameNode { Prefix.File: not null } || root is not (NameNode or StructuredReferenceNode or UnaryNode { Operation: UnaryOp.SpillRange }))
                return XLError.CellReference;

            // The text can't use a name of LET or a parameter of LAMBDA.
            var localNames = ctx.LocalNames;
            ctx.LocalNames = null;
            ctx.IsReferenceText = true;
            try
            {
                var value = root.Accept(ctx, _visitor);
                return value.IsReference ? value : XLError.CellReference;
            }
            finally
            {
                ctx.LocalNames = localNames;
                ctx.IsReferenceText = false;
            }
        }

        private AnyValue EvaluateFormula(string expression, CalcContext ctx)
        {
            var formula = Parse(expression);
            try
            {
                var result = GroupItemResults.ToFormulaResult(ctx, formula.AstRoot.Accept(ctx, _visitor));

                // A cell can't have a lambda.
                return result.IsLambda ? XLError.Calculation : ReferencesArray.ToFirstInNormalFormula(result, ctx);
            }
            catch (ExpressionParseException ex) when (ex.IsRecursion)
            {
                return XLError.NumberInvalid;
            }
        }

        /// <summary>
        /// Does the calculation have the function? If not, a call can be a call of a lambda that has a name.
        /// </summary>
        internal bool HasFunction(string name) => _functions.TryGetFunc(name, out _);

        /// <summary>
        /// Get the definition of a function, or <c>null</c> if the calculation does not have the function.
        /// </summary>
        internal FunctionDefinition? GetFunction(string name) => _functions.TryGetFunc(name, out var function) ? function : null;

        // build/get static keyword table
        internal static FunctionRegistry GetFunctionTable()
        {
            var fr = new FunctionRegistry();

            // register built-in functions (and constants)
            Database.Register(fr);
            Engineering.Register(fr);
            Information.Register(fr);
            Logical.Register(fr);
            Lookup.Register(fr);
            PivotTableData.Register(fr);
            ExternalData.Register(fr);
            DynamicArrays.Register(fr);
            ArrayShape.Register(fr);
            MathTrig.Register(fr);
            Text.Register(fr);
            Phonetics.Register(fr);
            RegularExpressions.Register(fr);
            XmlFilter.Register(fr);
            GroupedArrays.Register(fr);
            LambdaFunctions.Register(fr);
            Statistical.Register(fr);
            Distributions.Register(fr);
            Regression.Register(fr);
            ExponentialSmoothing.Register(fr);
            DateAndTime.Register(fr);
            Financial.Register(fr);
            Securities.Register(fr);
            ReferenceItemRules.Register(fr);

            return fr;
        }

        /// <summary>
        /// Convert any kind of formula value to value returned as a content of a cell.
        /// <list type="bullet">
        ///    <item><c>bool</c> - represents a logical value.</item>
        ///    <item><c>double</c> - represents a number and also date/time as serial date-time.</item>
        ///    <item><c>string</c> - represents a text value.</item>
        ///    <item><see cref="XLError" /> - represents a formula calculation error.</item>
        /// </list>
        /// </summary>
        private static ScalarValue ToCellContentValue(AnyValue value, CalcContext ctx)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
                return scalar;

            if (collection.TryPickT0(out var array, out var reference))
            {
                return array![0, 0];
            }

            if (reference!.TryGetSingleCellValue(out var cellValue, ctx))
                return cellValue;

            var intersected = reference.ImplicitIntersection(ctx.FormulaAddress);
            if (!intersected.TryPickT0(out var singleCellReference, out var error))
                return error;

            if (!singleCellReference!.TryGetSingleCellValue(out var singleCellValue, ctx))
                throw new InvalidOperationException("Got multi cell reference instead of single cell reference.");

            return singleCellValue;
        }

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            if (_dependencyTree is not null)
                _dependencyTree.RenameSheet(oldSheetName, newSheetName);
        }

        void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor)
        {
            // The method OnDeletingSheet already makes all formulas dirty.
        }

        void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor)
        {
            // The method OnMovedSheet already makes all formulas dirty.
        }

        void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
        {
            // The table already calls OnTableChanged for each change of its fields, and OnTableRenamed for its new name.
        }
    }

    /// <summary>
    /// The state of a recalculation of a workbook with dynamic array formulas. The recalculation can calculate a
    /// formula more than once.
    /// </summary>
    internal sealed class SpillPasses
    {
        private readonly Dictionary<XLCellFormula, int> _rangeChanges = new(ReferenceEqualityComparer.Instance);
        private readonly int _maxRangeChanges;

        internal SpillPasses(int dynamicFormulaCount)
        {
            // Each other formula can change the input of a formula, and also free or block its cells.
            _maxRangeChanges = 2 * dynamicFormulaCount + 10;
        }

        /// <summary>
        /// Did the change of a spill range mark a formula as dirty? The recalculation can already be after it.
        /// </summary>
        internal bool NeedsNextPass { get; set; }

        /// <summary>
        /// Count a change of the spill range of a formula.
        /// </summary>
        internal void CountRangeChange(XLCellFormula formula)
        {
            _rangeChanges[formula] = _rangeChanges.GetValueOrDefault(formula) + 1;
        }

        /// <summary>
        /// Call before a calculation of the formula. The limit makes sure that each recalculation ends. The dependents of
        /// the last spill range are already dirty, so they get the values of that range.
        /// </summary>
        /// <exception cref="InvalidOperationException">The range changed more often than possible without a cycle.</exception>
        internal void ThrowIfInCycle(XLCellFormula formula, SheetPoint point)
        {
            if (_rangeChanges.GetValueOrDefault(formula) > _maxRangeChanges)
                throw new InvalidOperationException($"Formula in a cell {point} is part of a cycle, because its spill range never stops changing.");
        }
    }

    /// <summary>
    /// The failed cells and the records of a recalculation that can calculate a formula more than once. Only the last result
    /// of a formula counts.
    /// </summary>
    internal sealed class CellResults
    {
        /// <summary>
        /// The calculated formulas. The value is the cell, if the calculation failed.
        /// </summary>
        private readonly OrderedDictionary<SheetPoint, IXLCell?> _cells = new();

        internal OrderedDictionary<SheetPoint, CalculationRecorder.CellKinds> Records { get; } = new();

        /// <returns>The object, or <c>null</c> if the caller needs no results.</returns>
        internal static CellResults? Create(ICollection<IXLCell>? failed, ICollection<XLCalculationRecord>? records)
        {
            return failed is null && records is null ? null : new CellResults();
        }

        internal void OnCalculated(SheetPoint point) => _cells[point] = null;

        internal void OnFailed(SheetPoint point, IXLCell cell) => _cells[point] = cell;

        /// <summary>
        /// Replace the results that the collections already have for the calculated formulas.
        /// </summary>
        internal void ReplaceIn(ICollection<IXLCell>? failed, ICollection<XLCalculationRecord>? records)
        {
            RemoveCalculated(failed, static cell => cell);
            RemoveCalculated(records, static record => record.Cell);
            CopyTo(failed, records);
        }

        internal void CopyTo(ICollection<IXLCell>? failed, ICollection<XLCalculationRecord>? records)
        {
            if (failed is not null)
            {
                foreach (var cell in _cells.Values.OfType<IXLCell>())
                    failed.Add(cell);
            }

            if (records is not null)
            {
                var recorder = new CalculationRecorder(records);
                foreach (var kinds in Records.Values)
                    recorder.Write(kinds);
            }
        }

        private void RemoveCalculated<T>(ICollection<T>? items, Func<T, IXLCell> getCell)
        {
            foreach (var item in items?.Where(item => IsCalculated((XLCell)getCell(item))).ToList() ?? [])
                items!.Remove(item);
        }

        private bool IsCalculated(XLCell cell)
        {
            var point = new SheetPoint(cell.Worksheet.Name, cell.Point);
            return _cells.ContainsKey(cell.Formula is { } formula ? XLCalcEngine.GetFormulaCell(formula, point) : point);
        }
    }

    internal delegate AnyValue CalcEngineFunction(CalcContext ctx, Span<AnyValue> arg);
}
