using System;
using System.Collections.Generic;
using System.Linq;
using RBush;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// <para>
    /// A dependency tree structure to hold all formulas of the workbook and reference
    /// objects they depend on. The key feature of dependency tree is to propagate
    /// dirty flag across formulas.
    /// </para>
    /// <para>
    /// When a data in a cell changes, all formulas that depend on it should be marked
    /// as dirty, but it is hard to find which cells are affected - that is what
    /// dependency tree does.
    /// </para>
    /// <para>
    /// Dependency tree must be updated, when structure of a workbook is updated:
    /// <list type="bullet">
    ///   <item>Sheet is added, renamed or deleted.</item>
    ///   <item>Name is added, renamed or deleted, or its formula changes.</item>
    ///   <item>Table is resized, renamed, added or deleted.</item>
    /// </list>
    /// Any such action changes what cells formula depends on and
    /// the formula dependencies must be updated.
    /// </para>
    /// </summary>
    internal class DependencyTree
    {
        /// <summary>
        /// The source of the truth, a storage of formula dependencies. The dependency tree is
        /// constructed from this collection.
        /// </summary>
        private readonly Dictionary<XLCellFormula, FormulaDependencies> _dependencies = new();

        /// <summary>
        /// Visitor to extract precedents of formulas.
        /// </summary>
        private readonly DependenciesVisitor _visitor;

        /// <summary>
        /// A dependency tree for each sheet (key is sheet name).
        /// </summary>
        private readonly Dictionary<string, SheetDependencyTree> _sheetTrees = new(XLHelper.SheetComparer);

        /// <summary>
        /// The formulas that depend on a table or on a defined name.
        /// </summary>
        private readonly ObjectDependents _objectDependents = new();

        /// <summary>
        /// The areas that the results of the dynamic array formulas need, also when a cell blocks the spill. The
        /// key is the sheet name. A formula in this tree doesn't read the cells of the area. A data table has the areas that the
        /// dynamic array formulas need for its input values, and its input cells.
        /// </summary>
        private readonly Dictionary<string, SheetDependencyTree> _spillTrees = new(XLHelper.SheetComparer);

        /// <summary>
        /// The area of each formula in <see cref="_spillTrees"/>.
        /// </summary>
        private readonly Dictionary<XLCellFormula, SheetArea> _spillAreas = new();

        /// <summary>
        /// The areas of each data table in <see cref="_spillTrees"/>, see <see cref="SetSpillAreas"/>.
        /// </summary>
        private readonly Dictionary<XLCellFormula, SheetArea[]> _dataTableSpillAreas = new(ReferenceEqualityComparer.Instance);

        /// <summary>
        /// The formulas that were already dirty when the tree got them from the workbook, e.g. a formula without a value
        /// in the file. No tree existed when they became dirty, so their dependents can be clean.
        /// </summary>
        private readonly HashSet<XLCellFormula> _formulasWithoutMark = new(ReferenceEqualityComparer.Instance);

        /// <summary>
        /// The formulas whose result can change after a change of a setting, see <see cref="FormulaDependencies.Settings"/>.
        /// </summary>
        private readonly Dictionary<XLCellFormula, Dependent> _settingDependents = new(ReferenceEqualityComparer.Instance);

        public DependencyTree()
        {
            _visitor = new DependenciesVisitor();
        }

        internal bool IsEmpty => _sheetTrees.All(sheetTree => sheetTree.Value.IsEmpty) && _dependencies.Count == 0;

        /// <param name="workbook">The workbook with the formulas.</param>
        /// <param name="skipUnparsable">Ignore a formula that the parser can't read?</param>
        /// <param name="hasCleanFormulas">
        /// Can a clean formula depend on a dirty formula? This is the case after a load.
        /// </param>
        internal static DependencyTree CreateFrom(XLWorkbook workbook, bool skipUnparsable = false, bool hasCleanFormulas = false)
        {
            var tree = new DependencyTree();
            var dataTables = new List<(string SheetName, XLCellFormula Formula)>();

            // Add tree before adding formulas, because formula can reference any sheet.
            foreach (var sheet in workbook.WorksheetsInternal)
                tree.AddSheetTree(sheet);

            foreach (var sheet in workbook.WorksheetsInternal)
            {
                using var enumerator = sheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(Area.Full);
                while (enumerator.MoveNext())
                {
                    var formula = enumerator.Current;
                    if (formula is null)
                        continue;

                    if (hasCleanFormulas && formula.IsDirty)
                        tree._formulasWithoutMark.Add(formula);

                    var point = enumerator.Point;
                    var keepsResult = hasCleanFormulas && !formula.IsDirty;
                    try
                    {
                        if (formula.Type == FormulaType.Normal)
                        {
                            var bookArea = new SheetArea(sheet.Name, new Area(point, point));
                            tree.AddFormula(bookArea, formula, workbook, keepsResult);
                            if (formula.IsDynamic)
                                tree.SetSpillArea(new SheetPoint(sheet.Name, point), formula, formula.GetSpillRange(point));
                        }
                        else if (formula.Type == FormulaType.Array)
                        {
                            // Ignore all non-master cells
                            var isMasterCell = formula.Range.FirstPoint == point;
                            if (isMasterCell)
                            {
                                var bookArea = new SheetArea(sheet.Name, formula.Range);
                                tree.AddFormula(bookArea, formula, workbook, keepsResult);
                            }
                        }
                        else if (formula.Type == FormulaType.DataTable)
                        {
                            tree.AddFormula(new SheetArea(sheet.Name, formula.Range), formula, workbook, keepsResult);
                            if (!formula.IsDirty)
                                dataTables.Add((sheet.Name, formula));
                        }
                    }
                    catch (ExpressionParseException) when (skipUnparsable)
                    {
                        // The calculation of the cell throws the same exception and reports the cell.
                    }
                }
            }

            // The calculation of a table finds the areas that the spill ranges need for its input values. Without it, a spill range
            // can need each cell below the formula and to the right of it.
            foreach (var (sheetName, dataTable) in dataTables)
            {
                var spillAreas = DataTableCalculation.FindDependents(tree, sheetName, dataTable)
                    .Where(static x => x.Key.IsDynamic)
                    .Select(static x => new SheetArea(x.Value.SheetName, GetLargestSpillRange(x.Value.Point)))
                    .Concat(DataTableCalculation.GetInputAreas(sheetName, dataTable));
                tree.SetSpillAreas(new SheetArea(sheetName, dataTable.Range), dataTable, spillAreas);
            }

            return tree;
        }

        private static Area GetLargestSpillRange(Point point) => new(point, new Point(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber));

        /// <summary>
        /// Add a formula to the dependency tree.
        /// </summary>
        /// <param name="formulaArea">Area of a formula, for normal cells 1x1, for array can be larger.</param>
        /// <param name="formula">The cell formula.</param>
        /// <param name="workbook">Workbook that is used to find precedents (names ect.).</param>
        /// <param name="keepsResult">Does the formula have a result from a file? See <see cref="GetFormulaPrecedents"/>.</param>
        /// <returns>Added cell formula dependencies.</returns>
        /// <exception cref="ArgumentException">Formula already is in the tree.</exception>
        internal FormulaDependencies AddFormula(SheetArea formulaArea, XLCellFormula formula, XLWorkbook workbook, bool keepsResult = false)
        {
            var precedents = GetFormulaPrecedents(formulaArea, formula, workbook, keepsResult);
            AddDependencies(formulaArea, formula, precedents);
            return precedents;
        }

        private void AddDependencies(SheetArea formulaArea, XLCellFormula formula, FormulaDependencies precedents)
        {
            _dependencies.Add(formula, precedents);
            _objectDependents.Add(formulaArea, formula, precedents);
            if (precedents.Settings != CalculationSettings.None)
                _settingDependents.Add(formula, new Dependent(formulaArea, formula));

            foreach (var precedentArea in precedents.Areas)
            {
                // Add dependency to its sheet dependency tree. The formula might contain
                // a dependency for a sheet that doesn't exist in a workbook. Such dependencies
                // are ignored, until sheet is added.
                if (_sheetTrees.TryGetValue(precedentArea.Name, out var sheetTree))
                {
                    // Dependent worksheet exists
                    var dependent = new Dependent(formulaArea, formula);
                    sheetTree.AddDependent(precedentArea.Area, dependent);
                }
            }
        }

        /// <summary>
        /// Remove formula from the dependency tree.
        /// </summary>
        /// <param name="formula">Formula to remove.</param>
        internal void RemoveFormula(XLCellFormula formula)
        {
            RemoveSpillArea(formula);
            _formulasWithoutMark.Remove(formula);
            if (!_dependencies.Remove(formula, out var dependencies))
                return;

            _objectDependents.Remove(formula, dependencies);
            _settingDependents.Remove(formula);
            foreach (var precedentArea in dependencies.Areas)
            {
                // The add of a formula ignores a sheet that the workbook doesn't have.
                if (_sheetTrees.TryGetValue(precedentArea.Name, out var sheetTree))
                    sheetTree.RemoveDependent(precedentArea.Area, formula);
            }
        }

        /// <summary>
        /// Remove the dependencies of many formulas. All formulas of a table column can depend on the same area, so the
        /// method goes through the dependents of an area only one time.
        /// </summary>
        private void RemoveDependencies(HashSet<XLCellFormula> formulas)
        {
            var precedentAreas = new HashSet<SheetArea>();
            foreach (var formula in formulas)
            {
                if (!_dependencies.Remove(formula, out var dependencies))
                    continue;

                _objectDependents.Remove(formula, dependencies);
                _settingDependents.Remove(formula);
                precedentAreas.UnionWith(dependencies.Areas);
            }

            foreach (var precedentArea in precedentAreas)
            {
                if (_sheetTrees.TryGetValue(precedentArea.Name, out var sheetTree))
                    sheetTree.RemoveDependents(precedentArea.Area, formulas);
            }
        }

        /// <summary>
        /// Set the area that the result of a dynamic array formula needs. A change of a cell in the area, or of its
        /// merged ranges or tables, can block the spill or allow it.
        /// </summary>
        internal void SetSpillArea(SheetPoint formulaPoint, XLCellFormula formula, Area area)
        {
            var spillArea = new SheetArea(formulaPoint.SheetName, area);
            if (_spillAreas.TryGetValue(formula, out var oldArea) && oldArea.Equals(spillArea))
                return;

            RemoveSpillArea(formula);
            if (area.Width == 1 && area.Height == 1)
                return;

            var formulaArea = new SheetArea(formulaPoint.SheetName, new Area(formulaPoint.Point));
            _spillTrees[formulaPoint.SheetName].AddDependent(area, new Dependent(formulaArea, formula));
            _spillAreas.Add(formula, spillArea);
        }

        /// <summary>
        /// Set the areas that the results of dynamic array formulas need for the input values of a data table, and its input cells.
        /// The table changes, if a cell blocks a spill range for one input value. It also changes, if an array gets an input cell.
        /// </summary>
        internal void SetSpillAreas(SheetArea tableArea, XLCellFormula dataTable, IEnumerable<SheetArea> areas)
        {
            var spillAreas = areas.ToArray();
            if (_dataTableSpillAreas.TryGetValue(dataTable, out var oldAreas) && oldAreas.SequenceEqual(spillAreas))
                return;

            RemoveSpillArea(dataTable);
            if (spillAreas.Length == 0)
                return;

            foreach (var (sheetName, area) in spillAreas)
                _spillTrees[sheetName].AddDependent(area, new Dependent(tableArea, dataTable));

            _dataTableSpillAreas.Add(dataTable, spillAreas);
        }

        private void RemoveSpillArea(XLCellFormula formula)
        {
            if (_spillAreas.Remove(formula, out var spillArea))
                _spillTrees[spillArea.Name].RemoveDependent(spillArea.Area, formula);

            if (_dataTableSpillAreas.Remove(formula, out var areas))
            {
                foreach (var (sheetName, area) in areas)
                    _spillTrees[sheetName].RemoveDependent(area, formula);
            }
        }

        internal void AddSheetTree(IXLWorksheet sheet)
        {
            _spillTrees.Add(sheet.Name, new SheetDependencyTree());
            _sheetTrees.Add(sheet.Name, new SheetDependencyTree());
        }

        internal void RenameSheet(string oldSheetName, string newSheetName)
        {
            foreach (var formulaDependencies in _dependencies.Values)
                formulaDependencies.RenameSheet(oldSheetName, newSheetName);

            _objectDependents.RenameSheet(oldSheetName, newSheetName);

            var renamedSheetTree = _sheetTrees[oldSheetName];
            _sheetTrees.Remove(oldSheetName);
            _sheetTrees.Add(newSheetName, renamedSheetTree);

            foreach (var sheetTree in _sheetTrees.Values)
                sheetTree.RenameSheet(oldSheetName, newSheetName);

            foreach (var (formula, dependent) in _settingDependents.ToList())
                _settingDependents[formula] = dependent.RenameSheet(oldSheetName, newSheetName);

            _spillTrees.Remove(oldSheetName, out var renamedSpillTree);
            _spillTrees.Add(newSheetName, renamedSpillTree!);
            foreach (var spillTree in _spillTrees.Values)
                spillTree.RenameSheet(oldSheetName, newSheetName);

            foreach (var (formula, spillArea) in _spillAreas.ToList())
            {
                if (XLHelper.SheetComparer.Equals(spillArea.Name, oldSheetName))
                    _spillAreas[formula] = new SheetArea(newSheetName, spillArea.Area);
            }

            foreach (var areas in _dataTableSpillAreas.Values)
            {
                for (var i = 0; i < areas.Length; ++i)
                {
                    if (XLHelper.SheetComparer.Equals(areas[i].Name, oldSheetName))
                        areas[i] = new SheetArea(newSheetName, areas[i].Area);
                }
            }
        }

        /// <summary>
        /// Use the new name of a table for the formulas that have the old one. The formulas keep their areas and their results.
        /// </summary>
        internal void RenameTable(string oldName, string newName)
        {
            foreach (var formula in _objectDependents.RenameTable(oldName, newName))
                _dependencies[formula].RenameTable(oldName, newName);
        }

        /// <summary>
        /// Mark all formulas that depend (directly or transitively) on the area as dirty. The formulas whose result
        /// spills to a cell of the area are also dirty, because the change can block the spill or allow it.
        /// </summary>
        /// <param name="dirtyArea">The changed area.</param>
        /// <param name="spillingFormula">The formula that changed the area with its spill. The spill doesn't block itself.</param>
        /// <returns><c>true</c> if a formula became dirty.</returns>
        internal bool MarkDirty(SheetArea dirtyArea, XLCellFormula? spillingFormula = null)
        {
            // BFS vs DFS: Although the longest chain found in the wild is 1000
            // formulas long, attacker could supply malicious excel with recursion
            // leading to stack overflow => use queue even with extra allocation cost.
            var queue = new Queue<SheetArea>();
            queue.Enqueue(dirtyArea);
            return PropagateDirty(queue, FindSpills(dirtyArea, spillingFormula));
        }

        /// <summary>
        /// Find all formulas that depend (directly or transitively) on the areas or on the <paramref name="settings"/>.
        /// </summary>
        /// <returns>The formulas with their first cell.</returns>
        internal Dictionary<XLCellFormula, SheetPoint> FindDependents(IEnumerable<SheetArea> areas, CalculationSettings settings)
        {
            var formulas = new Dictionary<XLCellFormula, SheetPoint>(ReferenceEqualityComparer.Instance);
            var queue = new Queue<SheetArea>(areas);
            foreach (var dependent in FindSettingDependents(settings))
                Add(dependent);

            var visited = new HashSet<AreaDependents>();
            while (queue.TryDequeue(out var affectedArea))
            {
                foreach (var area in _sheetTrees[affectedArea.Name].FindDependentsAreas(affectedArea.Area))
                {
                    if (!visited.Add(area))
                        continue;

                    foreach (var dependent in area.Dependents)
                        Add(dependent);
                }
            }

            return formulas;

            void Add(Dependent dependent)
            {
                var area = dependent.FormulaArea.Area;
                if (!formulas.TryAdd(dependent.Formula, new SheetPoint(dependent.FormulaArea.Name, area.FirstPoint)))
                    return;

                var sheetName = dependent.FormulaArea.Name;
                if (dependent.Formula.IsDynamic)
                {
                    // The spill range can become smaller. A different formula can then spill to its cells.
                    var spillRange = new SheetArea(sheetName, dependent.Formula.GetSpillRange(area.FirstPoint));
                    foreach (var blocked in FindSpills(spillRange, dependent.Formula).ToArray())
                        Add(blocked);

                    // The spill range can become larger.
                    area = new Area(area.TopRow, area.LeftColumn, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);
                }

                queue.Enqueue(new SheetArea(sheetName, area));
            }
        }

        /// <summary>
        /// Update the areas of the formulas that depend on the changed tables. Mark these formulas and their dependents
        /// as dirty.
        /// </summary>
        /// <param name="tableNames">The names of the changed tables.</param>
        /// <param name="sheets">The sheets of the changed tables.</param>
        /// <param name="workbook">The workbook with the tables.</param>
        internal void OnTablesChanged(IEnumerable<string> tableNames, IEnumerable<XLWorksheet> sheets, XLWorkbook workbook)
        {
            UpdateDependents(_objectDependents.Find(tableNames, sheets), static x => x.CanChangeWithTable, workbook);
        }

        /// <summary>
        /// Update the areas of the formulas that use the changed defined names. Mark these formulas and their dependents
        /// as dirty.
        /// </summary>
        /// <param name="names">
        /// The changed names. The scope is <c>null</c> for a name with the scope of the workbook. A renamed name has the old
        /// name and the new name.
        /// </param>
        /// <param name="workbook">The workbook with the names.</param>
        internal void OnNamesChanged(IEnumerable<(XLWorksheet? Scope, string Name)> names, XLWorkbook workbook)
        {
            UpdateDependents(_objectDependents.Find(names, workbook), static x => x.Names.Count > 0, workbook);
        }

        /// <summary>
        /// Mark the formulas that use the changed defined names as dirty, with their dependents. The tree must already have the
        /// areas after the change.
        /// </summary>
        /// <inheritdoc cref="OnNamesChanged"/>
        internal void MarkNameDependentsDirty(IEnumerable<(XLWorksheet? Scope, string Name)> names, XLWorkbook workbook)
        {
            MarkDirty(_objectDependents.Find(names, workbook));
        }

        private void MarkDirty(Dictionary<XLCellFormula, SheetArea> formulas)
        {
            PropagateDirty(new Queue<SheetArea>(), formulas.Select(x => new Dependent(x.Value, x.Key)));
        }

        /// <param name="formulas">The formulas that become dirty, with their areas.</param>
        /// <param name="canChange">Can the change of the workbook change these dependencies?</param>
        /// <param name="workbook">The workbook after the change.</param>
        private void UpdateDependents(Dictionary<XLCellFormula, SheetArea> formulas, Func<FormulaDependencies, bool> canChange, XLWorkbook workbook)
        {
            var changedFormulas = new HashSet<XLCellFormula>(ReferenceEqualityComparer.Instance);
            var newDependencies = new List<(XLCellFormula Formula, FormulaDependencies Dependencies)>();
            foreach (var (formula, formulaArea) in formulas)
            {
                var oldDependencies = _dependencies[formula];
                if (!canChange(oldDependencies))
                    continue;

                // Most changes keep the areas of most formulas. The tree does not change for these formulas.
                var dependencies = GetFormulaPrecedents(formulaArea, formula, workbook, keepsResult: false);
                if (dependencies.HasSameDependencies(oldDependencies))
                    continue;

                changedFormulas.Add(formula);
                newDependencies.Add((formula, dependencies));
            }

            RemoveDependencies(changedFormulas);
            foreach (var (formula, dependencies) in newDependencies)
                AddDependencies(formulas[formula], formula, dependencies);

            MarkDirty(formulas);
        }

        /// <summary>
        /// Mark the dynamic array formulas that need a cell of the area for their spill as dirty, with their dependents.
        /// </summary>
        internal void MarkSpillsDirty(SheetArea area)
        {
            PropagateDirty(new Queue<SheetArea>(), FindSpills(area, null));
        }

        /// <summary>
        /// Mark the formulas that read one of the <paramref name="settings"/> as dirty, with their dependents.
        /// </summary>
        internal void MarkSettingDependentsDirty(CalculationSettings settings)
        {
            PropagateDirty(new Queue<SheetArea>(), FindSettingDependents(settings));
        }

        /// <summary>
        /// Mark the formulas that can read the different workbook with the <paramref name="number"/> as dirty, with their dependents.
        /// </summary>
        internal void MarkExternalBookDependentsDirty(int number)
        {
            PropagateDirty(new Queue<SheetArea>(), _settingDependents
                .Where(x => _dependencies[x.Key] is var dependencies && (dependencies.HasAllCells || dependencies.ExternalBooks.Contains(number)))
                .Select(x => x.Value));
        }

        private IEnumerable<Dependent> FindSettingDependents(CalculationSettings settings)
        {
            return _settingDependents
                .Where(x => (_dependencies[x.Key].Settings & settings) != CalculationSettings.None)
                .Select(x => x.Value);
        }

        private IEnumerable<Dependent> FindSpills(SheetArea dirtyArea, XLCellFormula? spillingFormula)
        {
            return _spillTrees[dirtyArea.Name].FindDependentsAreas(dirtyArea.Area)
                .SelectMany(spillArea => spillArea.Dependents)
                .Where(dependent => !ReferenceEquals(dependent.Formula, spillingFormula));
        }

        private bool PropagateDirty(Queue<SheetArea> queue, IEnumerable<Dependent> firstDependents)
        {
            var anyMarked = false;
            var visited = new HashSet<AreaDependents>();
            foreach (var dependent in firstDependents)
                MarkDependent(dependent);

            while (queue.Count > 0)
            {
                var affectedArea = queue.Dequeue();
                var sheetTree = _sheetTrees[affectedArea.Name];
                foreach (var area in sheetTree.FindDependentsAreas(affectedArea.Area))
                {
                    // Large areas (e.g. a full sheet of INDIRECT/OFFSET) are found again
                    // for each dirty formula, so process each area only once.
                    if (!visited.Add(area))
                        continue;

                    foreach (var dependent in area.Dependents)
                        MarkDependent(dependent);
                }
            }

            return anyMarked;

            void MarkDependent(Dependent dependent)
            {
                // Ensure we don't end up in an infinite cycle. The mark goes one time through a formula that did not
                // mark its dependents.
                if (!_formulasWithoutMark.Remove(dependent.Formula) && dependent.IsDirty)
                    return;

                dependent.MarkDirty();
                anyMarked = true;
                queue.Enqueue(dependent.FormulaArea);
            }
        }

        /// <summary>
        /// Find the objects that the formula depends on. The nesting of a formula and its names can be too deep for the visitor.
        /// Then the visitor does not find all areas, and the calculation of the cell throws.
        /// </summary>
        /// <param name="formulaArea">The area of the formula.</param>
        /// <param name="formula">The cell formula.</param>
        /// <param name="workbook">The workbook with the names and tables.</param>
        /// <param name="keepsResult">
        /// If the nesting is too deep, use only the areas and names that the visitor found? If not, the formula depends on all
        /// cells. A formula with a result from a file must not become dirty after a change of a different cell.
        /// </param>
        private FormulaDependencies GetFormulaPrecedents(SheetArea formulaArea, XLCellFormula formula, XLWorkbook workbook, bool keepsResult)
        {
            var context = new DependenciesContext(formulaArea, workbook);
            if (formula.Type == FormulaType.DataTable)
            {
                context.AddAreas(DataTableCalculation.GetPrecedents(formulaArea.Name, formula));
                return context.Dependencies;
            }

            var ast = formula.GetAst(workbook.CalcEngine);
            try
            {
                var rootReference = ast.AstRoot.Accept(context, _visitor);

                // If formula references are propagated to the root, make sure to add them.
                if (rootReference is not null)
                    context.AddAreas(rootReference);
            }
            catch (ExpressionParseException ex) when (ex.IsTooDeep)
            {
                if (!keepsResult)
                    context.AddAllCells();
            }

            return context.Dependencies;
        }

        /// <summary>
        /// An area that is referred by formulas in different cells, i.e. it
        /// contains precedent cells for a formula. If anything in the area
        /// potentially changes, all dependents might also change.
        /// </summary>
        private class AreaDependents : ISpatialData
        {
            /// <summary>
            /// An area in a sheet that is used by formulas, converted to RBush envelope.
            /// All RBush <c>double</c> coordinates are whole numbers.
            /// </summary>
            private readonly Envelope _area;

            private readonly List<Dependent> _dependents;

            internal AreaDependents(in Envelope area, Dependent firstDependent)
            {
                _area = area;
                _dependents = new List<Dependent> { firstDependent };
            }

            /// <summary>
            /// The area in a sheet on which some formulas depend on.
            /// </summary>
            /// <example><c>SIN(A4)</c> depends on <c>A4:A4</c> area.</example>.
            public ref readonly Envelope Envelope => ref _area;

            /// <summary>
            /// List of formulas that depend on the range, always at least one.
            /// </summary>
            internal IReadOnlyList<Dependent> Dependents => _dependents;

            internal void AddDependent(Dependent dependent)
            {
                _dependents.Add(dependent);
            }

            internal void RemoveDependent(XLCellFormula formula)
            {
                for (var i = 0; i < _dependents.Count; ++i)
                {
                    var dependent = _dependents[i];

                    // several different formulas can depend on same area,
                    // remove only dependent of the formula.
                    if (dependent.Formula != formula)
                        continue;

                    // Remove from list by moving the last element to the removed
                    // element place and decrease capacity.
                    _dependents[i] = _dependents[_dependents.Count - 1];

                    // Remove last item, capacity is unchanged, only list size is updated.
                    _dependents.RemoveAt(_dependents.Count - 1);
                }
            }

            internal void RemoveDependents(HashSet<XLCellFormula> formulas)
            {
                _dependents.RemoveAll(dependent => formulas.Contains(dependent.Formula));
            }

            internal void RenameSheet(string oldSheetName, string newSheetName)
            {
                for (var i = 0; i < _dependents.Count; ++i)
                {
                    _dependents[i] = _dependents[i].RenameSheet(oldSheetName, newSheetName);
                }
            }
        }

        /// <summary>
        /// A dependent on a precedent area. If the precedent area changes,
        /// the dependent might also now be invalid.
        /// </summary>
        private readonly struct Dependent
        {
            private readonly SheetArea _formulaArea;

            /// <summary>
            /// Area that is invalidated, when precedent area is marked as
            /// dirty. Generally, it is an area of formula (1x1 for normal
            /// formulas), larger for array formulas. It is the current spill
            /// range for dynamic array formulas. Cell formula by itself
            /// doesn't contain it's address to make it easier add/delete
            /// rows/cols.
            /// </summary>
            internal SheetArea FormulaArea => Formula.IsDynamic
                ? new SheetArea(_formulaArea.Name, Formula.GetSpillRange(_formulaArea.Area.FirstPoint))
                : _formulaArea;

            internal Dependent(SheetArea formulaArea, XLCellFormula formula)
            {
                _formulaArea = formulaArea;
                Formula = formula;
            }

            /// <summary>
            /// The formula that is affected by changes in precedent area.
            /// </summary>
            internal XLCellFormula Formula { get; }

            internal bool IsDirty => Formula.IsDirty;

            internal Dependent RenameSheet(string oldSheetName, string newSheetName)
            {
                return XLHelper.SheetComparer.Equals(_formulaArea.Name, oldSheetName)
                    ? new Dependent(new SheetArea(newSheetName, _formulaArea.Area), Formula)
                    : this;
            }

            internal bool MarkDirty() => Formula.IsDirty = true;
        }

        /// <summary>
        /// A dependency tree for a single worksheet.
        /// </summary>
        private class SheetDependencyTree
        {
            /// <summary>
            /// The precedent areas are not duplicated, though two areas might overlap.
            /// </summary>
            private readonly RBush<AreaDependents> _tree;

            /// <summary>
            /// All precedent areas in the sheet for all formulas in the workbook.
            /// </summary>
            /// <remarks>
            /// Not sure extra memory (at least 32 bytes per formula) is worth less CPU: O(1) vs O(log N)....
            /// </remarks>
            private readonly Dictionary<Area, AreaDependents> _precedentAreas;

            internal SheetDependencyTree()
            {
                _tree = new RBush<AreaDependents>();
                _precedentAreas = new Dictionary<Area, AreaDependents>();
            }

            internal bool IsEmpty => _tree.Count == 0;

            internal void AddDependent(Area precedentRange, Dependent dependent)
            {
                if (!_precedentAreas.TryGetValue(precedentRange, out var precedentArea))
                {
                    precedentArea = new AreaDependents(ToEnvelope(precedentRange), dependent);
                    _precedentAreas.Add(precedentRange, precedentArea);
                    _tree.Insert(precedentArea);
                }
                else
                {
                    precedentArea.AddDependent(dependent);
                }
            }

            internal IReadOnlyList<AreaDependents> FindDependentsAreas(Area dirtyRange)
            {
                return _tree.Search(ToEnvelope(dirtyRange));
            }

            /// <summary>
            /// Remove a dependency of <paramref name="formula"/> on a
            /// <paramref name="precedentRange"/> from the sheet dependency tree.
            /// </summary>
            /// <param name="precedentRange">A precedent area in the sheet.</param>
            /// <param name="formula">Formula depending on the <paramref name="precedentRange"/>.</param>
            internal void RemoveDependent(Area precedentRange, XLCellFormula formula)
            {
                if (!_precedentAreas.TryGetValue(precedentRange, out var precedentArea))
                    return;

                precedentArea.RemoveDependent(formula);
                RemoveUnused(precedentRange, precedentArea);
            }

            /// <summary>
            /// Remove the dependency of all <paramref name="formulas"/> on a <paramref name="precedentRange"/>.
            /// </summary>
            internal void RemoveDependents(Area precedentRange, HashSet<XLCellFormula> formulas)
            {
                if (!_precedentAreas.TryGetValue(precedentRange, out var precedentArea))
                    return;

                precedentArea.RemoveDependents(formulas);
                RemoveUnused(precedentRange, precedentArea);
            }

            private void RemoveUnused(Area precedentRange, AreaDependents precedentArea)
            {
                if (precedentArea.Dependents.Count > 0)
                    return;

                _tree.Delete(precedentArea);
                _precedentAreas.Remove(precedentRange);
            }

            internal void RenameSheet(string oldSheetName, string newSheetName)
            {
                // Area dependents instances are shared among _precedentAreas and _tree, so it is
                // enough to change _precedentAreas.
                foreach (var areaDependents in _precedentAreas.Values)
                    areaDependents.RenameSheet(oldSheetName, newSheetName);
            }

            private static Envelope ToEnvelope(Area range)
            {
                return new Envelope(range.LeftColumn, range.TopRow, range.RightColumn, range.BottomRow);
            }
        }
    }
}
