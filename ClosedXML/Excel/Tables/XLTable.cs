using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Dynamic;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Excel.InsertData;
using ClosedXML.Parser;
using CalcContext = ClosedXML.Excel.CalcEngine.CalcContext;
using TableExtensionList = DocumentFormat.OpenXml.Spreadsheet.TableExtensionList;

namespace ClosedXML.Excel
{
    [DebuggerDisplay("{Name}")]
    internal class XLTable : XLRange, IXLTable
    {
        private string? _name;
        internal bool _showTotalsRow;

        /// <summary>
        /// Does the table remove or move its totals row itself? The fields then keep their labels and functions.
        /// </summary>
        private bool _isTotalsRowKept;

        /// <summary>
        /// The direct constructor should only be used in <see cref="XLWorksheet.RangeFactory"/>.
        /// </summary>
        public XLTable(XLRangeAddress tableArea, IXLStyle defaultStyle)
            : base(tableArea, defaultStyle)
        {
            InitializeValues(false);
        }
        public override XLRangeType RangeType
        {
            get { return XLRangeType.Table; }
        }

        private XLRangeAddress? _lastRangeAddress;
        private Dictionary<String, XLTableField> _fieldNames = CreateFieldNames();

        internal Dictionary<String, XLTableField> FieldNames
        {
            get
            {
                if (HasCurrentFieldNames || HasHeldFieldNames)
                    return _fieldNames;

                RescanFieldNames();

                // If the scan throws, the next read scans the header row again. A calculation can change the text of a cell with
                // a formula. So the table does not keep the names of such a header row.
                if (!HasFieldNameFromFormula())
                    _lastRangeAddress = RangeAddress;

                return _fieldNames;
            }
        }

        /// <summary>
        /// Are the names the same as the texts of the header row? The value is always <c>false</c> if a formula gives a text.
        /// </summary>
        private Boolean HasCurrentFieldNames => _lastRangeAddress is { } lastRangeAddress && lastRangeAddress.Equals(RangeAddress);

        /// <summary>
        /// The number of the <see cref="FieldNameHold"/> objects of the table.
        /// </summary>
        private int _fieldNameHolds;

        /// <summary>
        /// Does the table not read its header row now? In a calculation, a reference means the column that had the name before
        /// the calculation. See <see cref="ReadFieldNamesAfterCalculation"/>.
        /// </summary>
        private Boolean HasHeldFieldNames =>
            _fieldNameHolds > 0 || (_fieldNames.Count > 0 && !_hasMovedFields && Worksheet.Workbook.CalcEngine.IsRecalculating);

        /// <summary>
        /// Keep the names until <see cref="ReleaseFieldNames"/>, also if a header formula gets a new result.
        /// </summary>
        /// <returns><c>false</c> if the table has no names to keep.</returns>
        internal bool TryHoldFieldNames()
        {
            if (!RangeAddress.IsValid || (ShowHeaderRow && !HasUniqueHeaderNames()))
                return false;

            _ = FieldNames;
            HoldFieldNames();
            return true;
        }

        /// <summary>
        /// Keep the last read names until <see cref="ReleaseFieldNames"/>, because an operation changes the header cells one after
        /// the other.
        /// </summary>
        internal void HoldLastFieldNames()
        {
            ReadUniqueFieldNames();
            HoldFieldNames();
        }

        internal void HoldFieldNames() => _fieldNameHolds++;

        internal void ReleaseFieldNames() => _fieldNameHolds--;

        /// <summary>
        /// Read the header row again at the next read of the names.
        /// </summary>
        private void ForgetFieldNames()
        {
            _lastRangeAddress = null;
            _lastChangeCounts = null;
        }

        /// <summary>
        /// Read the header row again at the next read of the names, if the sheet does not list the table. Such a table does not
        /// know the changes of its header cells, so an operation calls the method before its first change.
        /// </summary>
        private void ForgetFieldNamesOfRemovedTable()
        {
            if (!IsInTables)
                ForgetFieldNames();
        }

        /// <summary>
        /// Area of the range, including headings and totals, if table has them.
        /// </summary>
        internal Area Area => Area.FromRangeAddress(RangeAddress);

        /// <summary>
        /// Area of the autofilter. It does not have the totals row.
        /// </summary>
        internal Area FilterArea
        {
            get
            {
                var area = Area;
                return ShowTotalsRow && area.Height > 1 ? area.SliceFromTop(area.Height - 1) : area;
            }
        }

        /// <summary>
        /// Is the position of a field in the header row different from <see cref="XLTableField.Index"/>?
        /// </summary>
        private bool _hasMovedFields;

        /// <summary>
        /// The area that a change of the columns gives to the table. The fields already have the positions for this area.
        /// </summary>
        private Area? _areaOfMovedFields;

        /// <summary>
        /// Can a change of the columns use <see cref="XLTableField.Index"/>? If not, the next read finds the fields by their
        /// names. Without a header row, a read gives the correct positions.
        /// </summary>
        private bool HasFieldPositions => !ShowHeaderRow || !_hasMovedFields;

        /// <summary>
        /// Read the header row and the totals row after a copy, a clear or a sort of their cells. After a change of the
        /// columns, a read cannot find the field of a new name.
        /// </summary>
        internal void ReadFieldsAfterChange(Area changedArea)
        {
            if (!RangeAddress.IsValid)
                return;

            // The next read finds each field by its position.
            var isHeaderRowChanged = IsHeaderRowIn(changedArea);
            if (isHeaderRowChanged)
            {
                ForgetFieldNames();
                OnChanged();
            }

            var isTotalsRowChanged = IsTotalsRowIn(changedArea);
            if (isHeaderRowChanged || (isTotalsRowChanged && !HasFieldPositions))
            {
                var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
                if (isHeaderRowChanged)
                    MakeNamesUnique(headerCells, changedArea);

                if (HasUniqueNames(headerCells))
                    ReadFieldNamesWithoutCellChange(headerCells, changedArea: changedArea);
            }

            ReadTotals(changedArea);
        }

        /// <summary>
        /// Give each changed header cell that repeats a name a new text with a number. The other fields keep their names. An
        /// exception would come too late, because the copy already changed the cells.
        /// </summary>
        private void MakeNamesUnique(IReadOnlyList<XLCell> headerCells, Area changedArea)
        {
            var constantCells = headerCells.Where(cell => !IsCalculated(cell)).ToList();
            var usedNames = CreateNameSet(GetHeaderTexts(constantCells.Where(cell => !changedArea.Contains(cell.Point))));

            // The formulas can already use the result of a header formula. The number for an equal result would come too late.
            if (!_hasMovedFields)
            {
                usedNames.UnionWith(_fieldNames.Values
                    .Where(field => IsCalculatedAt(headerCells, field.Index) && !changedArea.Contains(headerCells[field.Index].Point))
                    .Select(field => field.LastReadName));
            }

            var repeatedTexts = constantCells
                .Where(cell => changedArea.Contains(cell.Point))
                .Select(cell => (Cell: cell, Text: cell.CachedValue.ToString(CultureInfo.CurrentCulture)))
                .Where(x => x.Text.Length > 0 && !usedNames.Add(x.Text))
                .ToList();
            foreach (var (cell, text) in repeatedTexts)
            {
                var name = GetUniqueName(usedNames, 2, text);
                cell.SetContent(name, setTableHeader: false, checkMergedRanges: false);
                usedNames.Add(name);
            }
        }

        /// <summary>
        /// Gets the names that the formulas of the workbook use now. Call the method before a change of the names.
        /// </summary>
        private List<(XLTableField Field, string Name)> GetNamesInFormulas() => _fieldNames.Values.Select(field => (field, field.LastReadName)).ToList();

        /// <summary>
        /// The fields that a shift, a sort or a resize removed. The formulas still have their names.
        /// </summary>
        private readonly List<(XLTableField Field, string Name)> _removedFields = [];

        /// <summary>
        /// Removes the field and not its name in the formulas. See <see cref="RenameRemovedFields"/>.
        /// </summary>
        private void RemoveFieldName(string name)
        {
            if (_fieldNames.Remove(name, out var field))
                _removedFields.Add((field, field.LastReadName));
        }

        /// <summary>
        /// Write <c>#REF!</c> in the references to the removed fields. A new field can have the name of a removed field. Call the
        /// method when the table and all cells have their new positions.
        /// </summary>
        internal void RenameRemovedFields()
        {
            if (_removedFields.Count > 0)
                RenameFieldsInFormulas([]);
        }

        /// <summary>
        /// Put the new names of the fields in all formulas of the workbook. A reference to a removed field becomes <c>#REF!</c>.
        /// </summary>
        /// <param name="oldNames">The fields and their names before the change.</param>
        /// <param name="isAfterCalculation">
        /// Do the totals still have the old names? If not, the change of the name already wrote the new formulas of the totals.
        /// </param>
        internal void RenameFieldsInFormulas(IEnumerable<(XLTableField Field, string Name)> oldNames, bool isAfterCalculation = false)
        {
            var renamedFields = new List<(XLTableField? Field, string OldName)>();
            var usedNames = CreateNameSet([]);

            // A new field can already have the name of a removed field, but no formula uses the new field yet.
            foreach (var (field, name) in _removedFields.Concat(oldNames).Where(x => usedNames.Add(x.Name)))
            {
                if (_fieldNames.GetValueOrDefault(field.LastReadName) != field)
                    renamedFields.Add((null, name));
                else if (field.LastReadName != name)
                    renamedFields.Add((field, name));
            }

            _removedFields.Clear();

            // Formulas do not use the object from IXLRange.AsTable.
            if (renamedFields.Count == 0 || !HasFormulas)
                return;

            var rename = new XLFieldRename(this, renamedFields, isAfterCalculation);
            var workbook = Worksheet.Workbook;
            workbook.WorksheetsInternal.OnReferencesRenamed(rename);

            // The calculation had the old text of the formulas.
            var isTextUsed = workbook.CalcEngine.OnFormulaTextChanged(workbook);
            if (isAfterCalculation && (!rename.KeepsResults || isTextUsed))
                OnChanged();
        }

        /// <summary>
        /// Give the fields the names of the header cells now, because a later read can start in a calculation. The next read
        /// puts the names in the empty cells and in the cells with a formula.
        /// </summary>
        /// <param name="headerCells">The cells of the header row.</param>
        /// <param name="isAfterCalculation">Did only a calculation change the cells?</param>
        /// <param name="changedArea">The cells that the user changed. An empty cell of the area gets a new name.</param>
        private void ReadFieldNamesWithoutCellChange(IReadOnlyList<XLCell> headerCells, bool isAfterCalculation = false, Area? changedArea = null)
        {
            ReadHeaderRow(headerCells, changeCells: false, isAfterCalculation: isAfterCalculation, changedArea: changedArea);
            if (headerCells.All(cell => !IsCalculated(cell) && cell.CachedValue.IsText && cell.CachedValue.GetText().Length > 0))
                _lastRangeAddress = RangeAddress;
        }

        /// <summary>
        /// Read the names now, if the header cells can have different texts than the fields. A header row with two equal constant
        /// texts gives no names.
        /// </summary>
        internal void ReadFieldNamesWithoutCellChange()
        {
            if (HasCurrentFieldNames || HasHeldFieldNames || !ShowHeaderRow || !RangeAddress.IsValid)
                return;

            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            if (HasUniqueNames(headerCells))
                ReadFieldNamesWithoutCellChange(headerCells);
        }

        /// <summary>
        /// Read the header row, if its cells can have different texts than the fields. A field that the caller holds uses the
        /// method. A header row with two equal constant texts gives no names, so the fields keep the last ones.
        /// </summary>
        internal void ReadChangedFieldNames()
        {
            if (HasCurrentFieldNames || HasHeldFieldNames || !ShowHeaderRow || !RangeAddress.IsValid)
                return;

            // A caller can read the names of all fields one after the other. Without a change of a cell, one read is sufficient.
            if (_lastChangeCounts == GetChangeCounts())
                return;

            ReadUniqueFieldNames();
            _lastChangeCounts = GetChangeCounts();
            _calculatedHeaderCells = null;
        }

        /// <summary>
        /// Read the names and write them to the empty header cells. A header row with two equal constant texts gives no names.
        /// </summary>
        internal void ReadUniqueFieldNames()
        {
            if (!HasCurrentFieldNames && ShowHeaderRow && RangeAddress.IsValid && HasUniqueHeaderNames())
                _ = FieldNames;
        }

        /// <summary>
        /// Does a header cell need a calculation?
        /// </summary>
        internal bool HasHeaderCellToCalculate()
        {
            return !HasCurrentFieldNames && ShowHeaderRow && RangeAddress.IsValid &&
                   ShownHeadersRow(false).Cells().Any(cell => cell.NeedsRecalculation);
        }

        private (XLRangeAddress, long, long, long) GetChangeCounts()
        {
            var cells = Worksheet.Internals.CellsCollection;
            return (RangeAddress, cells.ValueSlice.ChangeCount, cells.FormulaSlice.ChangeCount, Worksheet.Workbook.CalcEngine.ContentVersion);
        }

        /// <summary>
        /// The state of the workbook after the last read of a header row with a formula.
        /// </summary>
        private (XLRangeAddress Address, long ValueChanges, long FormulaChanges, long ContentVersion)? _lastChangeCounts;

        /// <summary>
        /// The header cells, their contents and the names that they gave, if the last read calculated them first.
        /// </summary>
        private List<(XLCell Cell, XLCellFormula? Formula, XLCellValue Value, String Name)>? _calculatedHeaderCells;

        /// <summary>
        /// Read the header row again at the next read of the names, because the cell of a new formula can get a different text.
        /// </summary>
        /// <remarks>A new formula in a totals cell replaces the total of the field.</remarks>
        internal void OnFormulaSet(Area changedArea)
        {
            if (IsTotalsRowIn(changedArea))
            {
                // After a change of the columns, only the names give the positions of the fields.
                if (!HasFieldPositions)
                    ReadFieldNamesWithoutCellChange();

                ReadTotals(changedArea);
            }

            // Each new formula of the sheet calls the method for each table. So compare the row first.
            if (_lastRangeAddress?.FirstAddress.RowNumber is { } headerRow &&
                headerRow >= changedArea.TopRow &&
                headerRow <= changedArea.BottomRow &&
                IsHeaderRowIn(changedArea))
                ForgetFieldNames();
        }

        /// <summary>
        /// Give the fields the new results of the header formulas and put these names in all formulas of the workbook. A
        /// calculation reads the formulas, so the change of the formulas comes after it. The formulas keep their results, because
        /// each reference stays at its column.
        /// </summary>
        internal void ReadFieldNamesAfterCalculation()
        {
            // No formula can use the names of a table that has no fields yet, for example during a load.
            if (HasCurrentFieldNames || HasHeldFieldNames || _fieldNames.Count == 0 || !ShowHeaderRow || !RangeAddress.IsValid)
                return;

            // A change of a different sheet can change a header cell only through a new result in this sheet.
            var cells = Worksheet.Internals.CellsCollection;
            var counts = (RangeAddress, cells.ValueSlice.ChangeCount, cells.FormulaSlice.ChangeCount);
            if (_changeCountsAfterCalculation == counts)
                return;

            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            if (headerCells.Any(IsCalculated) && HasUniqueNames(headerCells))
                ReadFieldNamesWithoutCellChange(headerCells, isAfterCalculation: true);

            _changeCountsAfterCalculation = counts;
        }

        /// <summary>
        /// The state of the sheet in the last call of <see cref="ReadFieldNamesAfterCalculation"/>.
        /// </summary>
        private (XLRangeAddress, long, long)? _changeCountsAfterCalculation;

        /// <summary>
        /// Read the names before a calculation, because a new name changes the formula of a total. In a calculation, that
        /// change stops the calculation too early.
        /// </summary>
        internal void ReadFieldNamesBeforeCalculation()
        {
            ReadFieldNamesAfterCalculation();
            if (HasCurrentFieldNames || !ShowHeaderRow || !RangeAddress.IsValid || !FieldsWithFunction.Any())
                return;

            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            if (!headerCells.Any(cell => cell.HasFormula) && HasUniqueNames(headerCells))
                _ = FieldNames;
        }

        /// <summary>
        /// Gets the position of the field with the name. A calculation must not change a cell, because a formula then keeps
        /// an old value. Thus the method reads <see cref="FieldNames"/> only if that read does not change a cell. A name in a
        /// formula first means the field that had the name before the calculation. After the calculation, the formula gets the new
        /// name of this field. A name in a text, for example for <c>INDIRECT</c>, means the new name.
        /// </summary>
        /// <param name="name">The name of the field.</param>
        /// <param name="context">
        /// The context of the formula that uses the name. It is necessary if <see cref="HasFieldNameFromFormula"/> is true.
        /// </param>
        internal Int32? GetFieldIndexForCalculation(string name, CalcContext? context = null)
        {
            if (!HasCurrentFieldNames && ShowHeaderRow)
            {
                // The table does not read its header row now, but a formula can also use a new text of it.
                var isHeld = HasHeldFieldNames;
                if ((context is { IsReferenceText: false } || (context is null && isHeld)) && !_hasMovedFields && _fieldNames.TryGetValue(name, out var knownField))
                    return knownField.Index;

                var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
                if (context is not null && headerCells.Any(IsCalculated))
                    return GetFieldIndexFromCalculatedCells(name, headerCells, context);

                var headerTexts = GetHeaderTexts(headerCells);
                var hasUniqueNames = HasUniqueNames(headerTexts);
                if (isHeld || !hasUniqueNames || headerCells.Any(cell => !cell.CachedValue.IsText) || headerTexts.Contains(string.Empty) || FieldsWithFunction.Any())
                    return FindName(name, hasUniqueNames ? GetFieldNames(headerTexts, null) : headerTexts);
            }

            return FieldNames.TryGetValue(name, out var field) ? field.Index : null;
        }

        /// <summary>
        /// Gets the position of the field with the name, when a formula gives the value of a header cell. The result does
        /// not depend on the order in which the engine calculates the cells.
        /// </summary>
        private Int32? GetFieldIndexFromCalculatedCells(string name, IReadOnlyList<XLCell> headerCells, CalcContext context)
        {
            // The formula of a header cell can use the other columns of its table. So look first at the cells that need no
            // calculation.
            for (var i = 0; i < headerCells.Count; ++i)
            {
                var cell = headerCells[i];
                if (!IsCalculated(cell) && name.Equals(cell.CachedValue.ToString(CultureInfo.CurrentCulture), StringComparison.CurrentCultureIgnoreCase))
                    return i;
            }

            var headerTexts = new List<string>(headerCells.Count);
            foreach (var cell in headerCells)
            {
                // The formula that uses the name can be in the header cell. It has no result yet.
                if (context.IsCalculatedNow(cell))
                {
                    headerTexts.Add(string.Empty);
                    continue;
                }

                // The method stops the calculation of the formula, if the cell needs a calculation first.
                _ = context.GetCellValue(cell.Worksheet, cell.Point.Row, cell.Point.Column);
                headerTexts.Add(cell.CachedValue.ToString(CultureInfo.CurrentCulture));
            }

            return FindName(name, HasUniqueNames(headerCells) ? GetFieldNames(headerCells, headerTexts) : headerTexts);
        }

        private static Int32? FindName(string name, List<string> names)
        {
            var index = names.FindIndex(headerName => headerName.Equals(name, StringComparison.CurrentCultureIgnoreCase));
            return index >= 0 ? index : null;
        }

        /// <summary>
        /// Does the calculation give the value of the cell? A dynamic array formula also gives the values of the cells of
        /// its spill range.
        /// </summary>
        internal static bool IsCalculated(XLCell cell) => cell.HasFormula || cell.SpillOwner is not null;

        private static bool IsCalculatedAt(IReadOnlyList<XLCell> headerCells, int index) => index < headerCells.Count && IsCalculated(headerCells[index]);

        /// <summary>
        /// Gets the area of an array formula or a data table. A cell of the area can't lose the formula alone. A dynamic array
        /// formula is in one cell only.
        /// </summary>
        private static Area? GetFormulaArea(XLCell cell)
        {
            return cell.Formula is { Type: FormulaType.Array or FormulaType.DataTable, IsDynamic: false } formula ? formula.Range : null;
        }

        /// <summary>
        /// Can the calculation of a formula in the header row change the result of <see cref="GetFieldIndexForCalculation"/>?
        /// </summary>
        internal bool HasFieldNameFromFormula()
        {
            return !HasCurrentFieldNames && ShowHeaderRow && ShownHeadersRow(false).Cells().Cast<XLCell>().Any(IsCalculated);
        }

        /// <summary>
        /// Gets the header cells with a formula and the names of their fields. The file has the names and not the formulas,
        /// because a header cell of Excel can have only a constant text. See also <see cref="ReplaceFormulasAcrossHeaderRow"/>.
        /// </summary>
        internal IEnumerable<(XLCell Cell, String Name)> GetHeaderCellsWithFormula()
        {
            if (!HasFieldNameFromFormula())
                yield break;

            var headerRow = Area.SliceFromTop(1);
            foreach (var field in Fields)
            {
                var cell = Worksheet.Cell(headerRow.TopRow, headerRow.LeftColumn + field.Index);
                if (IsCalculated(cell))
                    yield return (cell, field.LastReadName);
            }
        }

        /// <summary>
        /// Replace each formula that has cells in the header row and below it with its results. The file can't have the texts of
        /// the header cells and the formula of the other cells. Call the method after the calculation of the header cells.
        /// </summary>
        /// <returns><c>true</c> if the method replaced a formula.</returns>
        internal bool ReplaceFormulasAcrossHeaderRow()
        {
            if (!HasFieldNameFromFormula() || !HasUniqueHeaderNames())
                return false;

            var isReplaced = false;
            var headerRow = Area.SliceFromTop(1);
            foreach (var field in Fields)
            {
                var cell = Worksheet.Cell(headerRow.TopRow, headerRow.LeftColumn + field.Index);
                if (GetFormulaArea(cell) is not { } formulaArea || headerRow.Covers(formulaArea))
                    continue;

                cell.SetContent(field.LastReadName, false, false);
                isReplaced = true;
            }

            return isReplaced;
        }

        /// <summary>
        /// The fields whose totals cells have the formula of a function.
        /// </summary>
        internal IEnumerable<XLTableField> FieldsWithFunction => ShowTotalsRow && RangeAddress.IsValid ? _fieldNames.Values.Where(f => f.HasTotalWithFunction) : [];

        /// <summary>
        /// Change the totals of the fields to the contents of their totals cells. The content of the cell is the source of the
        /// total. A table of the sheet reads the cell after each change of the cell. See <see cref="ReadFieldsAfterChange"/>,
        /// <see cref="RefreshFieldsFromCells"/> and <see cref="OnFormulaSet"/>. A removed table does not know these changes, so
        /// it reads all totals before an operation that uses them.
        /// </summary>
        private void ReadTotals()
        {
            if (RangeAddress.IsValid)
                ReadTotals(Area);
        }

        /// <summary>
        /// Change the totals of the fields to the contents of their totals cells in the area.
        /// </summary>
        internal void ReadTotals(Area changedArea)
        {
            // In a move of the totals row, the cells of the row do not have the totals.
            if (!ShowTotalsRow || !HasFieldPositions || _isTotalsRowKept || Area.SliceFromBottom(1).Intersect(changedArea) is not { } totals)
                return;

            var firstIndex = totals.LeftColumn - Area.LeftColumn;
            foreach (var field in _fieldNames.Values.Where(f => f.Index >= firstIndex && f.Index < firstIndex + totals.Width))
                field.ReadTotalFromCell();
        }

        /// <summary>
        /// Write the names to the empty header cells before a shift of the columns. The name of an empty cell depends on its
        /// position, so the shift would change a name that the formulas use.
        /// </summary>
        internal void ReadFieldNames(XLCellShift shift)
        {
            if (!RangeAddress.IsValid || (shift.IsRowShift && IsMovedBy(shift)))
                return;

            if (IsHeaderRowIn(shift.MovedArea))
                ReadUniqueFieldNames();
        }

        /// <summary>
        /// Read the new formulas of the columns before an insert or a delete of cells.
        /// </summary>
        internal void ReadColumnFormulas(XLCellShift shift)
        {
            if (!RangeAddress.IsValid || !ChangesRows(shift))
                return;

            // An insert in only a part of the table moves cells out of the table.
            ReadColumnFormulas(isRemoval: !shift.IsInsert || !IsMovedBy(shift));
        }

        private void ReadColumnFormulas(Boolean isRemoval)
        {
            foreach (var field in _fieldNames.Values)
                field.ReadCalculatedColumnFormula(isRemoval);
        }

        /// <summary>
        /// Can the columns of the table have other data cells after the shift?
        /// </summary>
        private Boolean ChangesRows(XLCellShift shift)
        {
            // A shift to the right or to the left moves all rows of a table or none.
            if (!shift.IsRowShift)
                return false;

            var area = Area;
            var shiftArea = shift.Area;

            // An insert below the last data row can also add rows to the table.
            if (shiftArea.TopRow > area.BottomRow + 1 || shiftArea.LeftColumn > area.RightColumn || shiftArea.RightColumn < area.LeftColumn)
                return false;

            return !IsMovedBy(shift) || shiftArea.BottomRow >= area.TopRow;
        }

        /// <summary>
        /// Does the shift change all columns or all rows of the table? If not, the table keeps its area.
        /// </summary>
        internal Boolean IsMovedBy(XLCellShift shift) => shift.MovesFullWidthOf(Area);

        /// <summary>
        /// Move the fields with their header cells after a sort moved the cells to other columns.
        /// </summary>
        /// <param name="sortedArea">The sorted area. It has the header row.</param>
        /// <param name="oldColumns">The old column of each column of the sorted area.</param>
        internal void MoveFields(Area sortedArea, IReadOnlyList<Int32> oldColumns)
        {
            // If a change of the columns came before, the next read finds the fields by their names.
            if (!_hasMovedFields)
            {
                var area = Area;
                var fieldsByColumn = _fieldNames.ToLookup(pair => area.LeftColumn + pair.Value.Index);
                for (var i = 0; i < oldColumns.Count; ++i)
                {
                    var newColumn = sortedArea.LeftColumn + i;
                    var isInTable = newColumn >= area.LeftColumn && newColumn <= area.RightColumn;
                    foreach (var (name, field) in fieldsByColumn[oldColumns[i]])
                    {
                        if (isInTable)
                        {
                            field.Index = newColumn - area.LeftColumn;
                            field.CalculatedColumnFormula?.MoveToField();
                        }
                        else
                        {
                            RemoveFieldName(name);
                        }
                    }
                }

                // The sort did not move the totals cells.
                if (ShowTotalsRow && sortedArea.BottomRow < area.BottomRow)
                    ReadTotals(new Area(area.BottomRow, sortedArea.LeftColumn, area.BottomRow, sortedArea.RightColumn));
            }

            ForgetFieldNames();
            OnChanged();

            // As after a delete of columns, the sort does not change the formulas for a removed table. The garbage collector can
            // remove such a table, so the result would depend on it.
            if (IsInTables)
                RenameRemovedFields();
        }

        /// <summary>
        /// Does the area have a cell of the header row? An insert can move the table out of the sheet. Then the table has
        /// no cells.
        /// </summary>
        internal Boolean IsHeaderRowIn(Area area)
        {
            // Each new formula of the sheet calls the method for each table. So compare the row first.
            var headerRow = RangeAddress.FirstAddress.RowNumber;
            return headerRow >= area.TopRow && headerRow <= area.BottomRow &&
                   ShowHeaderRow && RangeAddress.IsValid && Area.SliceFromTop(1).Intersect(area) is not null;
        }

        /// <summary>
        /// Does the area have a cell of the totals row?
        /// </summary>
        private Boolean IsTotalsRowIn(Area area)
        {
            // Each new formula of the sheet calls the method for each table. So compare the row first.
            var totalsRow = RangeAddress.LastAddress.RowNumber;
            return totalsRow >= area.TopRow && totalsRow <= area.BottomRow &&
                   ShowTotalsRow && RangeAddress.IsValid && Area.SliceFromBottom(1).Intersect(area) is not null;
        }

        private void RescanFieldNames(bool hasTotalsCells = true)
        {
            if (ShowHeaderRow)
            {
                ReadHeaderRow(ShownHeadersRow(false).Cells().Cast<XLCell>().ToList(), changeCells: true, hasTotalsCells);
            }
            else
            {
                Int32 colCount = ColumnCount();

                // The delete of a column does not remove its field. A field outside the table must not block its name.
                foreach (var (name, field) in _fieldNames)
                {
                    if (field.Index >= colCount)
                        RemoveFieldName(name);
                }

                for (Int32 i = 1; i <= colCount; i++)
                {
                    if (_fieldNames.Values.All(f => f.Index != i - 1))
                    {
                        var name = GetUniqueName(_fieldNames.Keys, i);

                        _fieldNames.Add(name, new XLTableField(this, name) { Index = i - 1 });
                    }
                }

                // Each change of the columns already set the positions of these fields.
                _hasMovedFields = false;
            }
        }

        /// <param name="headerCells">The cells of the header row.</param>
        /// <param name="changeCells">Write the names to the cells?</param>
        /// <param name="hasTotalsCells">
        /// Does the totals row have the totals of the fields? If not, a field with a new name keeps its total.
        /// </param>
        /// <param name="isAfterCalculation">
        /// Keep the results of the totals? If not, a total becomes dirty with its new name.
        /// </param>
        /// <param name="changedArea">The cells that the user changed. An empty cell of the area gets a new name.</param>
        private void ReadHeaderRow(IReadOnlyList<XLCell> headerCells, bool changeCells, bool hasTotalsCells = true, bool isAfterCalculation = false, Area? changedArea = null)
        {
            var names = GetFieldNames(headerCells, GetHeaderTexts(headerCells), changedArea);
            var oldNames = GetNamesInFormulas();
            var fieldsByIndex = _fieldNames.Values.ToLookup(field => field.Index);
            var newFieldNames = CreateFieldNames();
            var isNewField = new bool[names.Count];
            for (var i = 0; i < names.Count; ++i)
            {
                // Some methods write a header cell and do not change the field. The field has the old name, but it
                // stays at its position. After some changes of the columns, only the name can find the field.
                var field = _hasMovedFields ? _fieldNames.GetValueOrDefault(names[i]) : fieldsByIndex[i].FirstOrDefault();
                isNewField[i] = field is null;
                newFieldNames.Add(names[i], field ?? new XLTableField(this, names[i]) { Index = i });
            }

            _fieldNames = newFieldNames;
            _hasMovedFields = false;

            // A new name writes the total, and the write reads the totals of all fields at that position.
            for (var i = 0; i < names.Count; ++i)
                newFieldNames[names[i]].Index = i;

            for (var i = 0; i < names.Count; ++i)
            {
                var name = names[i];
                var field = newFieldNames[name];
                field.CalculatedColumnFormula?.MoveToField();
                if (field.LastReadName != name && isAfterCalculation)
                    field.SetNameAfterCalculation(name);
                else if (field.LastReadName != name)
                    field.SetNameFromCell(name, hasTotalsCells);
                else if (isNewField[i] && ShowTotalsRow)
                    field.ReadTotalFromCell();

                // Field names are the source of the truth that is projected
                // to the cells and field names can be only text. Fix the cell,
                // so cell fulfills its job of being dependent on the field name. A cell
                // with a formula can keep it, and only the file has the name in this cell.
                // An old result must not replace a formula.
                var cell = headerCells[i];
                if (changeCells && !cell.CachedValue.Equals(name) && !KeepsFormula(cell) && !cell.NeedsRecalculation)
                    cell.SetContent(name, false, false);
            }

            RenameFieldsInFormulas(oldNames, isAfterCalculation);
        }

        /// <summary>
        /// Does a read of the names keep the formula of the header cell? The names replace a formula of several cells, because it
        /// can also have cells below the header row, and then the file needs the formula.
        /// </summary>
        private static bool KeepsFormula(XLCell cell) => IsCalculated(cell) && GetFormulaArea(cell) is null or { Width: 1, Height: 1 };

        private static List<string> GetHeaderTexts(IEnumerable<IXLCell> headerCells)
        {
            return headerCells.Select(cell => cell.CachedValue.ToString(CultureInfo.CurrentCulture)).ToList();
        }

        /// <summary>
        /// Gets the unique names that the texts of the header row give. An empty text gives a name that no other cell has.
        /// </summary>
        internal static List<string> GetFieldNames(List<string> headerTexts)
        {
            return GetFieldNames(headerTexts, null);
        }

        /// <param name="headerCells">The cells of the header row.</param>
        /// <param name="headerTexts">The texts of the cells. The text of a formula can be newer than the names of the fields.</param>
        /// <param name="changedArea">The cells that the user changed. An empty cell of the area gets a new name.</param>
        private List<string> GetFieldNames(IReadOnlyList<XLCell> headerCells, List<string> headerTexts, Area? changedArea = null)
        {
            var calculatedNames = new List<string>();
            var constantTexts = CreateNameSet(GetHeaderTexts(headerCells.Where(cell => !IsCalculated(cell))));
            foreach (var field in _hasMovedFields ? [] : _fieldNames.Values.Where(field => field.Index < headerCells.Count))
            {
                var cell = headerCells[field.Index];
                if (IsCalculated(cell))
                    calculatedNames.Add(field.LastReadName);
                else if (headerTexts[field.Index].Length == 0 && changedArea?.Contains(cell.Point) != true && constantTexts.Add(field.LastReadName))
                    headerTexts[field.Index] = field.LastReadName;
            }

            return GetFieldNames(headerTexts, headerCells.Select(IsCalculated).ToList(), calculatedNames);
        }

        /// <summary>
        /// Gets the unique names that the header row gives. The result of a formula gets a number, if a different cell has the
        /// same text. Excel does this for a new text of a header cell. An exception would come too late, because the
        /// calculation already changed the cell.
        /// </summary>
        /// <param name="headerTexts">The texts of the header cells.</param>
        /// <param name="isCalculated">Does a formula give the text? The value is <c>null</c> if no cell has a formula.</param>
        /// <param name="calculatedNames">
        /// The names of the fields with a header formula before the last calculation. An empty cell does not get such a name,
        /// because the formulas of the workbook can use it.
        /// </param>
        internal static List<string> GetFieldNames(List<string> headerTexts, IReadOnlyList<bool>? isCalculated, IReadOnlyList<string>? calculatedNames = null)
        {
            var names = new List<string>(headerTexts);
            var usedNames = CreateNameSet(Array.Empty<string>());
            var calculatedColumns = new List<int>();
            var emptyColumns = new List<int>();
            for (var i = 0; i < names.Count; ++i)
            {
                // Be careful here. Fields names may actually be whitespace, but not empty
                if (isCalculated is not null && isCalculated[i])
                    calculatedColumns.Add(i);
                else if (names[i].Length == 0)
                    emptyColumns.Add(i);
                else if (!usedNames.Add(names[i]))
                    throw DuplicateFieldName(names[i]);
            }

            // The cell of a formula keeps its result, but an empty cell gets the name as its text. So the name of an empty cell
            // must not depend on a result, because the result can be old.
            var namesOfFormulas = calculatedNames is null || emptyColumns.Count == 0
                ? []
                : calculatedNames.Where(usedNames.Add).ToList();
            foreach (var column in emptyColumns)
                SetUniqueName(column, column + 1);

            usedNames.ExceptWith(namesOfFormulas);
            foreach (var column in calculatedColumns.Where(column => names[column].Length > 0))
            {
                if (!usedNames.Add(names[column]))
                    SetUniqueName(column, 2, names[column]);
            }

            foreach (var column in calculatedColumns.Where(column => names[column].Length == 0))
                SetUniqueName(column, column + 1);

            return names;

            void SetUniqueName(int column, int number, string text = "Column")
            {
                names[column] = GetUniqueName(usedNames, number, text);
                usedNames.Add(names[column]);
            }
        }

        /// <summary>
        /// Moves the fields to their new columns and removes the fields of deleted columns. The name of a header cell can
        /// not find a field, because a new column can have the name of a deleted column. Call the method before the table
        /// gets its new area.
        /// </summary>
        internal void ShiftFields(XLCellShift shift)
        {
            if (shift.IsRowShift || shift.Sheet != Worksheet || !RangeAddress.IsValid)
                return;

            var area = Area;
            var isPartial = shift.Area.TopRow > area.TopRow || shift.Area.BottomRow < area.BottomRow;
            if (isPartial)
                return;

            // An insert does not move a table over all columns of the sheet, also if it moves all its cells out of the sheet.
            var movedArea = area.HasFullRowWidth && shift.IsInsert ? area : shift.Apply(area);
            if (movedArea is not { } newArea || !HasFieldPositions)
                return;

            // A delete also does not move this table.
            if (area.HasFullRowWidth)
                newArea = area;

            foreach (var (name, field) in GetFieldsToMove().ToList())
            {
                var column = area.LeftColumn + field.Index;
                if (shift.Apply(new Area(area.TopRow, column, area.BottomRow, column)) is { } newColumn)
                    field.Index = newColumn.LeftColumn - newArea.LeftColumn;
                else
                    RemoveFieldName(name);
            }

            if (newArea != area)
                _areaOfMovedFields = newArea;
            else if (shift.Area.LeftColumn <= area.RightColumn)
                // The address does not change if the table ends at the last column of the sheet.
                ForgetFieldNames();
        }

        /// <summary>
        /// Keeps the fields at their columns when the table gets new columns at its left side. Call the method before the
        /// table gets its new address.
        /// </summary>
        internal void ExpandFields(XLRangeAddress newAddress)
        {
            if (!RangeAddress.IsValid || !HasFieldPositions)
                return;

            var newColumns = RangeAddress.FirstAddress.ColumnNumber - newAddress.FirstAddress.ColumnNumber;
            foreach (var field in GetFieldsToMove().Values)
                field.Index += newColumns;

            _areaOfMovedFields = Area.FromRangeAddress(newAddress);
        }

        /// <summary>
        /// Keeps the fields at their columns when the table gets a different range with the same header row. Call the method
        /// before the table gets its new address.
        /// </summary>
        private void KeepFieldsOf(XLRangeAddress newAddress)
        {
            var newArea = Area.FromRangeAddress(newAddress);
            var firstColumn = Area.LeftColumn;
            foreach (var (name, field) in _fieldNames)
            {
                var column = firstColumn + field.Index;
                if (column < newArea.LeftColumn || column > newArea.RightColumn)
                    RemoveFieldName(name);
            }

            ExpandFields(newAddress);
        }

        /// <summary>
        /// Give the table an address that can have a different first column. The cells do not move, so the settings of the
        /// autofilter get the new numbers of their columns.
        /// </summary>
        internal void ChangeColumns(XLRangeAddress newAddress)
        {
            Area? oldFilterArea = _autoFilter is not null && RangeAddress.IsValid ? FilterArea : null;
            RangeAddress = newAddress;
            if (oldFilterArea is { } oldArea && newAddress.IsValid)
                AutoFilter.OnRangeChanged(oldArea);
        }

        /// <summary>
        /// Gets the fields before a change of the columns. Does not read the header row, because its names can be equal.
        /// </summary>
        private Dictionary<String, XLTableField> GetFieldsToMove() => ShowHeaderRow ? _fieldNames : FieldNames;

        /// <summary>
        /// Gets the field name that the header cell at the <paramref name="position"/> gives. The
        /// name is the same as the name that the table gets when it reads the header row.
        /// </summary>
        /// <param name="position">The zero-based position of the field in the table.</param>
        /// <returns>The text of the header cell. Returns <c>null</c> if the position is not in the
        /// table, or if the header cell does not contain text.</returns>
        internal string? GetHeaderCellName(int position)
        {
            if (position >= ColumnCount())
                return null;

            var firstAddress = RangeAddress.FirstAddress;
            var cell = Worksheet.Cell(firstAddress.RowNumber, firstAddress.ColumnNumber + position);
            var value = cell.CachedValue;

            // The table changes a header cell with a number or a date to text. The text depends on the
            // culture, so the load uses the name from the table part for such a cell.
            return value.IsText ? value.GetText() : null;
        }

        /// <summary>
        /// Call after a change that can change the cells of a structured reference to the table.
        /// </summary>
        private void OnChanged()
        {
            if (IsInTables)
                XLTables.OnChanged(this, Name);
        }

        /// <summary>
        /// Is the object a table of the sheet? The object from <see cref="IXLRange.AsTable()"/> is not one.
        /// </summary>
        private bool IsInTables => Worksheet.Tables.IsListed(this);

        /// <summary>
        /// Did the user remove the table from the list of the sheet? The user can add it again.
        /// </summary>
        internal bool IsRemoved { get; set; }

        /// <summary>
        /// Can formulas use the table now, or after the user adds it again?
        /// </summary>
        private bool HasFormulas => IsInTables || (IsRemoved && !IsInAreaOfOtherTable());

        internal XLTableField AddField(string fieldName)
        {
            var field = new XLTableField(this, fieldName) { Index = _fieldNames.Count };
            _fieldNames.Add(fieldName, field);
            return field;
        }

        /// <summary>
        /// Removes the field and not its name. After a delete of cells, the name can be the name of a different field.
        /// </summary>
        internal void RemoveField(XLTableField field)
        {
            foreach (var (name, _) in _fieldNames.Where(pair => pair.Value == field))
                RemoveFieldName(name);

            RenameRemovedFields();
            OnChanged();
        }

        /// <summary>
        /// Finds the field of a range of cells by its position, because a header cell can have a different text than its field.
        /// </summary>
        /// <returns>The field of the first column of the range, or <c>null</c> if the table does not have the column.</returns>
        internal XLTableField? FindField(XLRangeAddress cells)
        {
            return HasColumn(cells) ? Field(cells.FirstAddress.ColumnNumber - Area.LeftColumn) : null;
        }

        /// <summary>
        /// Does the table have cells in the first column of the range?
        /// </summary>
        internal bool HasColumn(XLRangeAddress cells)
        {
            return cells.IsValid && RangeAddress.IsValid &&
                   Area.Intersect(Area.FromRangeAddress(cells)) is { } common && common.LeftColumn == cells.FirstAddress.ColumnNumber;
        }

        /// <summary>
        /// Forgets the columns of the fields after a change of the rows. The method does not read the header row, because the read
        /// throws if two header cells have the same text.
        /// </summary>
        internal void InvalidateFieldColumns()
        {
            foreach (var field in _fieldNames.Values)
                field.InvalidateColumn();
        }

        internal void RenameField(String oldName, String newName)
        {
            if (!_fieldNames.TryGetValue(oldName, out var field))
                throw new ArgumentException("The field does not exist in this table", "oldName");

            // A change of only the case finds the field itself.
            if (_fieldNames.TryGetValue(newName, out var fieldWithNewName) && fieldWithNewName != field)
                throw DuplicateFieldName(newName);

            _fieldNames.Remove(oldName);
            _fieldNames.Add(newName, field);
            OnChanged();
        }

        /// <summary>
        /// Throws when an operation moves two equal texts to the header row. The caller calls the method before it moves the
        /// cells.
        /// </summary>
        /// <param name="newHeaderCells">The cells that the operation moves to the header row.</param>
        internal void ThrowIfHeaderCellsRepeatName(IEnumerable<XLCell> newHeaderCells)
        {
            if (!HasCurrentFieldNames && !HasUniqueHeaderNames())
                return;

            // Read the header row before the change of the cells. The table finds an existing field by its position.
            _ = FieldNames;
            _ = GetFieldNames(GetHeaderTexts(newHeaderCells.Where(cell => !IsCalculated(cell))));
        }

        /// <summary>
        /// Throws when new values of the header cells give two fields the same name. The caller calls the method before
        /// it changes the cells.
        /// </summary>
        /// <param name="firstPoint">The cell that gets the first value.</param>
        /// <param name="values">The values for the cells from the <paramref name="firstPoint"/> to the right.</param>
        /// <param name="hasQuotePrefix">Is a <c>'</c> at the start of a text a quote prefix, that the cell does not keep?</param>
        internal void ThrowIfHeaderValuesRepeatName(Point firstPoint, IReadOnlyList<XLCellValue> values, bool hasQuotePrefix = true)
        {
            if (values.Count == 0)
                return;

            // The write of the values throws if a value is out of the sheet.
            var lastColumn = Math.Min(firstPoint.Column + values.Count - 1, XLHelper.MaxColumnNumber);
            if (!IsHeaderRowIn(new Area(firstPoint, new Point(firstPoint.Row, lastColumn))))
                return;

            if (!HasCurrentFieldNames && !HasUniqueHeaderNames())
                return;

            var area = Area;

            // Read the header row before the change of the cells. The table finds an existing field by the old name.
            var fieldNames = FieldNames;
            var firstIndex = firstPoint.Column - area.LeftColumn;
            var newNames = CreateNameSet(Array.Empty<string>());
            for (var i = Math.Max(0, -firstIndex); i < values.Count && firstIndex + i < area.Width; ++i)
            {
                // The table gives a unique name to a header without a text.
                var name = GetHeaderText(values[i], hasQuotePrefix);
                if (name.Length == 0)
                    continue;

                var isNameOfOtherField = fieldNames.TryGetValue(name, out var field) &&
                                         (field.Index < firstIndex || field.Index >= firstIndex + values.Count);
                if (isNameOfOtherField || !newNames.Add(name))
                    throw DuplicateFieldName(name);
            }
        }

        /// <summary>
        /// Gets the text that a header cell has after the write of the value.
        /// </summary>
        /// <param name="value">The value.</param>
        /// <param name="hasQuotePrefix">Is a <c>'</c> at the start of a text a quote prefix, that the cell does not keep?</param>
        internal static string GetHeaderText(XLCellValue value, bool hasQuotePrefix = true)
        {
            var text = value.ToString(CultureInfo.CurrentCulture);
            return hasQuotePrefix && value.IsText && text.StartsWith('\'') ? text.Substring(1) : text;
        }

        /// <summary>
        /// The names of the fields in the order of the columns, or <c>null</c> if the next read of the fields reads the header row.
        /// </summary>
        internal List<string>? CachedFieldNames =>
            HasCurrentFieldNames ? _fieldNames.OrderBy(pair => pair.Value.Index).Select(pair => pair.Key).ToList() : null;

        /// <summary>
        /// A new table can have two header cells with the same text. The table has no fields until a change of a cell
        /// corrects the header row.
        /// </summary>
        private bool HasUniqueHeaderNames()
        {
            return HasUniqueNames(ShownHeadersRow(false).Cells());
        }

        /// <summary>
        /// Can the table give each header cell a unique name? The result of a formula can be equal to a different text.
        /// </summary>
        private static bool HasUniqueNames(IEnumerable<IXLCell> headerCells)
        {
            return HasUniqueNames(GetHeaderTexts(headerCells.Where(cell => !IsCalculated((XLCell)cell))));
        }

        internal static bool HasUniqueNames(List<string> headerTexts)
        {
            var names = headerTexts.Where(name => name.Length > 0).ToList();
            return CreateNameSet(names).Count == names.Count;
        }

        private static ArgumentException DuplicateFieldName(string name)
        {
            return new ArgumentException($"The header row contains more than one field name '{name}'.");
        }

        private static HashSet<string> CreateNameSet(IEnumerable<string> names)
        {
            return new HashSet<string>(names, StringComparer.CurrentCultureIgnoreCase);
        }

        internal String? RelId { get; set; }

        /// <summary>
        /// Does the table in the file have no data row? The save writes such a table back. The value is <c>false</c> after
        /// the table gets a data row.
        /// </summary>
        internal Boolean IsLoadedWithoutData
        {
            get => _isLoadedWithoutData && RowCount() == (_showHeaderRow ? 1 : 0) + (_showTotalsRow ? 1 : 0);
            set => _isLoadedWithoutData = value;
        }

        private Boolean _isLoadedWithoutData;

        /// <summary>
        /// The id of the table part. It is unique in the workbook. A slicer refers to it. The value is null, until a
        /// load or a save sets it.
        /// </summary>
        internal UInt32? Id { get; set; }

        /// <summary>
        /// The largest <see cref="XLTableField.Id"/> that a field of the table has or had.
        /// </summary>
        internal UInt32 MaxFieldId { get; set; }

        /// <summary>
        /// Formats of the table elements. The load sets them, and the save writes them without a change.
        /// </summary>
        internal XLTableFormats Formats { get; set; } = XLTableFormats.None;

        /// <summary>
        /// The cell styles of the table elements. The load sets them, and the save writes them without a change.
        /// </summary>
        internal XLTableCellStyles CellStyles { get; set; } = XLTableCellStyles.None;

        /// <summary>
        /// The comment of the loaded table.
        /// </summary>
        internal String? Comment { get; set; }

        /// <summary>
        /// The extensions of the loaded table, for example the alternative text. The element is not in a document.
        /// </summary>
        internal TableExtensionList? Extensions { get; set; }

        public IXLTableRange? DataRange
        {
            get
            {
                XLRange range;

                var firstDataRowNumber = 1;
                var lastDataRowNumber = RowCount();

                if (_showHeaderRow)
                    firstDataRowNumber++;

                if (_showTotalsRow)
                    lastDataRowNumber--;

                if (firstDataRowNumber > lastDataRowNumber)
                    return null;

                range = Range(firstDataRowNumber, 1, lastDataRowNumber, ColumnCount());

                return new XLTableRange(range, this);
            }
        }

        private XLAutoFilter? _autoFilter;

        public XLAutoFilter AutoFilter
        {
            get
            {
                if (_autoFilter == null)
                    _autoFilter = new XLAutoFilter();

                // A delete of the other rows doesn't change ShowTotalsRow, so the table can have only the totals row.
                _autoFilter.Range = ShowTotalsRow && RowCount() > 1 ? Range(1, 1, RowCount() - 1, ColumnCount()) : AsRange();
                return _autoFilter;
            }
        }

        /// <summary>
        /// The autofilter, if something already uses it. The <see cref="XLAutoFilter.Range"/> can be out of date.
        /// </summary>
        internal XLAutoFilter? ExistingAutoFilter => _autoFilter;

        /// <summary>
        /// Does the table show an autofilter with a condition that can hide a row?
        /// </summary>
        internal bool HasFilterCondition => ShowAutoFilter && _autoFilter is { HasCondition: true };

        /// <summary>
        /// Can the autofilter have hidden a data row? A table without a header row shows no autofilter, but keeps the condition
        /// and the hidden rows.
        /// </summary>
        internal bool CanHaveFilteredRows => _showAutoFilter && _autoFilter is { HasCondition: true };

        public override IXLAutoFilter SetAutoFilter()
        {
            return AutoFilter;
        }

        protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            // The setter of ShowTotalsRow deletes the row before it changes the field, so read the field and not the property.
            if (_isLoadedWithoutData && newAddress.IsValid)
                _isLoadedWithoutData = DataRange is null;

            Worksheet.RelocateTable(this, oldAddress, newAddress);
            OnFilteredRowsChanged();

            // The table can block a spill in the new area and allow one in the old area.
            foreach (var address in new[] { oldAddress, newAddress })
            {
                if (address.IsValid)
                    Worksheet.InvalidateSpills(Excel.Area.FromRangeAddress(address));
            }

            // A delete and an insert can give the table its old address again, but not its old fields.
            ForgetFieldNames();

            // A table that is not in the tables of the sheet does not get the change of the columns before its new address.
            var hasFieldPositions = newAddress.IsValid && _areaOfMovedFields == Excel.Area.FromRangeAddress(newAddress);
            _areaOfMovedFields = null;
            if (!hasFieldPositions && (!oldAddress.IsValid || !newAddress.IsValid || oldAddress.ColumnSpan != newAddress.ColumnSpan))
                _hasMovedFields = true;

            OnChanged();
        }

        #region IXLTable Members

        public Boolean EmphasizeFirstColumn { get; set; }
        public Boolean EmphasizeLastColumn { get; set; }
        public Boolean ShowRowStripes { get; set; }
        public Boolean ShowColumnStripes { get; set; }

        private Boolean _showAutoFilter;

        public Boolean ShowAutoFilter
        {
            get { return _showHeaderRow && _showAutoFilter; }
            set
            {
                _showAutoFilter = value;
                OnFilteredRowsChanged();
            }
        }

        /// <summary>
        /// Tell the calculation engine about a change of the table that can change the rows of its autofilter.
        /// </summary>
        internal void OnFilteredRowsChanged()
        {
            if (_autoFilter is { HasCondition: true })
                Worksheet.Workbook.CalcEngine.OnFilterChanged();
        }

        public XLTableTheme Theme { get; set; } = XLTableTheme.TableStyleMedium2;

        public String Name
        {
            get { return _name ?? throw new InvalidOperationException("The table has no name."); }
            set
            {
                if (_name == value) return;

                ThrowIfNameIsNotValid(Worksheet.Workbook, value, nameof(value));
                ThrowIfNameIsUsed(Worksheet.Workbook.WorksheetsInternal, value, nameof(value), renamedTable: this);
                SetName(value, checkExcelRules: false);
            }
        }

        /// <summary>
        /// Throw when Excel does not accept the text as the name of a table. The method does not look at the names of the tables.
        /// </summary>
        /// <param name="workbook">The workbook of the table.</param>
        /// <param name="name">The text.</param>
        /// <param name="parameterName">The parameter of the caller that has the text.</param>
        internal static void ThrowIfNameIsNotValid(XLWorkbook workbook, String name, String parameterName)
        {
            if (!XLHelper.ValidateName("table", name, out var message) || !CheckExcelNameRules(workbook, name, out message))
                throw new ArgumentException(message, parameterName);
        }

        /// <summary>
        /// Throw when a table on one of the sheets has the name. Else the formulas of that table could use the new table.
        /// </summary>
        /// <param name="sheets">The sheets where the name must be unique. For a table in the file, these are all sheets of the workbook.</param>
        /// <param name="name">The new name. It must be a valid name.</param>
        /// <param name="parameterName">The parameter of the caller that has the name.</param>
        /// <param name="renamedTable">The table that gets the name, if it is a table of a sheet.</param>
        /// <exception cref="ArgumentException">A different table has the name.</exception>
        internal static void ThrowIfNameIsUsed(IEnumerable<XLWorksheet> sheets, String name, String parameterName, XLTable? renamedTable = null)
        {
            // A load can give two tables the same name, so look at each sheet.
            foreach (var sheet in sheets)
            {
                if (sheet.Tables.TryGetTable(name, out var table) && !ReferenceEquals(table, renamedTable))
                    throw new ArgumentException($"There is already a table named '{name}' in the workbook.", parameterName);
            }
        }

        /// <summary>
        /// The name of the table, or <c>null</c> while the worksheet creates the table and has not set the name yet.
        /// </summary>
        internal String? NameOrNull => _name;

        /// <summary>
        /// Set the name of the table.
        /// </summary>
        /// <param name="value">The new name.</param>
        /// <param name="checkExcelRules">
        /// If true, the method also applies the name rules of Excel. The name has no whitespace. After
        /// the first character, the name has only letters, digits, periods and underscores. The name is
        /// not a cell reference and not the name of a defined name. The load gives false, because other
        /// producers can write such names.
        /// </param>
        internal void SetName(String value, Boolean checkExcelRules)
        {
            if (_name == value) return;

            // Validation rules for table names
            var oldname = _name ?? string.Empty;
            var tableNames = Worksheet.Tables.Select<XLTable, string>(t => t.Name);
            if (!XLHelper.ValidateName("table", value, oldname, tableNames, out String message))
                throw new ArgumentException(message, nameof(value));

            if (checkExcelRules && !CheckExcelNameRules(Worksheet.Workbook, value, out message))
                throw new ArgumentException(message, nameof(value));

            // A table from IXLRange.AsTable is not in the list. A rename must not add it.
            var isInTables = oldname.Length > 0 &&
                             Worksheet.Tables.TryGetTable(oldname, out var listedTable) &&
                             ReferenceEquals(listedTable, this);

            if (!isInTables)
            {
                // The formulas mean a table of the workbook, so they stay the same.
                if (oldname.Length > 0)
                    _nameInTotals ??= oldname;

                _name = value;
                return;
            }

            // Two sheets can have tables with the same name. A pivot table and a formula use only the table that the lookup finds.
            var hasReferences = IsTableOfName();
            _name = value;
            Worksheet.Tables.Rename(oldname, this);
            if (hasReferences)
                Worksheet.Workbook.PivotCachesInternal.OnSourceRenamed(oldname, value);

            // The totals of a different table with the old name stay. After the rename, their name means their own table.
            var otherTables = Worksheet.Workbook.WorksheetsInternal
                .Select<XLWorksheet, XLTable?>(sheet => sheet.Tables.TryGetTable(oldname, out var table) && !ReferenceEquals(table, this) ? table : null)
                .OfType<XLTable>()
                .ToList();

            if (hasReferences)
            {
                var rename = new XLTableRename(new Dictionary<string, string> { { oldname, value } }, otherTables);
                Worksheet.Workbook.WorksheetsInternal.OnReferencesRenamed(rename);
                if (otherTables.Count == 0)
                {
                    Worksheet.Workbook.CalcEngine.OnTableRenamed(oldname, this, rename.HasFormulaWithNewName);
                    return;
                }
            }
            else
            {
                RenameTotals(oldname);
            }

            XLTables.OnChanged(this, oldname);
            OnChanged();
        }

        /// <summary>
        /// The name that the formulas of the totals have, if it is not the name of the table. The name of a removed table can change,
        /// and a different table can get the name and change it in all formulas. A table of the sheet never has this name.
        /// </summary>
        private string? _nameInTotals;

        /// <summary>
        /// The name that the formulas of the totals have. A removed table can have a different name.
        /// </summary>
        internal string NameInTotals => _nameInTotals ?? Name;

        /// <summary>
        /// Call after a rename of a different table, if the sheet does not have this table.
        /// </summary>
        internal void OnOtherTableRenamed(XLTableRename rename)
        {
            if (_name is not null && rename.TryGetNewName(NameInTotals, out var newName))
                _nameInTotals = newName;
        }

        /// <summary>
        /// Is the cell a total with a function?
        /// </summary>
        internal bool IsTotalWithFunction(XLWorksheet sheet, Point point)
        {
            return sheet == Worksheet && ShowTotalsRow && RangeAddress.IsValid && point.Row == Area.BottomRow && Area.Contains(point) &&
                   _fieldNames.Values.Any(field => field.HasTotalWithFunction && field.Index == point.Column - Area.LeftColumn);
        }

        /// <summary>
        /// Does the name of the table mean this table in a formula?
        /// </summary>
        internal bool IsTableOfName() => Worksheet.Workbook.TryGetTable(Name, out var table) && ReferenceEquals(table, this);

        /// <summary>
        /// Change the name in the formulas of the totals with a function. The other formulas stay the same.
        /// </summary>
        /// <param name="oldName">The name of the table in the formulas.</param>
        private void RenameTotals(string oldName)
        {
            if (!ShowTotalsRow || !RangeAddress.IsValid)
                return;

            var rename = new XLTableRename(new Dictionary<string, string> { { oldName, Name } });
            foreach (var field in _fieldNames.Values)
            {
                if (!field.HasTotalWithFunction || field.Index >= ColumnCount())
                    continue;

                var cell = (XLCell)ShownTotalsRow().Cell(field.Index + 1);
                var formula = cell.FormulaA1;
                var renamedFormula = rename.Rename(formula, Worksheet.Name);
                if (renamedFormula != formula && cell.Formula is { } source)
                    cell.WriteCopiedFormulaA1(source, renamedFormula);
            }
        }

        /// <summary>
        /// Change the name in the totals row of a removed table, if a formula is the one of a function for a field. The user can
        /// write a different formula in the totals row, and this formula stays.
        /// </summary>
        /// <param name="oldName">The name of the table in the formulas.</param>
        private void RenameTotalsOfRemovedTable(string oldName)
        {
            if (!ShowTotalsRow)
                return;

            // A sort can put the header cell of a field in a different column than its total.
            var rename = new XLTableRename(new Dictionary<string, string> { { oldName, Name } });
            var arguments = _fieldNames.Values.Select(field => field.GetArgumentOfFunction(oldName)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var cell in ShownTotalsRow().Cells().Cast<XLCell>().Where(cell => cell.HasFormula))
            {
                if (cell.Formula is { } source && XLTableField.TryGetFunction(cell.FormulaA1, out _, out var argument) && arguments.Contains(argument))
                    cell.WriteCopiedFormulaA1(source, rename.Rename(cell.FormulaA1, Worksheet.Name));
            }
        }

        /// <summary>
        /// Excel accepts only letters, digits, periods and underscores after the first character.
        /// A letter can have combining marks. Some letters have two UTF-16 code units (a surrogate pair).
        /// </summary>
        private static Boolean HasValidNameCharacters(String name)
        {
            for (var i = 1; i < name.Length; ++i)
            {
                var c = name[i];
                if (c is '.' or '_')
                    continue;

                var category = CharUnicodeInfo.GetUnicodeCategory(name, i);
                var isValid = category is UnicodeCategory.UppercaseLetter
                    or UnicodeCategory.LowercaseLetter
                    or UnicodeCategory.TitlecaseLetter
                    or UnicodeCategory.ModifierLetter
                    or UnicodeCategory.OtherLetter
                    or UnicodeCategory.NonSpacingMark
                    or UnicodeCategory.SpacingCombiningMark
                    or UnicodeCategory.EnclosingMark
                    or UnicodeCategory.DecimalDigitNumber;
                if (!isValid)
                    return false;

                // The category of a surrogate pair is the category of the pair. Skip the low surrogate.
                if (Char.IsHighSurrogate(c))
                    ++i;
            }

            return true;
        }

        private static Boolean CheckExcelNameRules(XLWorkbook workbook, String name, out String message)
        {
            // ECMA-376 Part 1, 18.5.1.2: the name has no spaces, and it is unique among the
            // defined names of the workbook. Excel also rejects a name that is a cell reference.
            if (name.Any(Char.IsWhiteSpace))
            {
                message = $"The table name '{name}' contains whitespace.";
                return false;
            }

            if (!HasValidNameCharacters(name))
            {
                message = $"The table name '{name}' contains a character that is not a letter, a digit, a period or an underscore.";
                return false;
            }

            if (XLHelper.IsValidA1Address(name) || XLHelper.IsValidRCAddress(name))
            {
                message = $"The table name '{name}' is a cell reference.";
                return false;
            }

            if (bool.TryParse(name, out _))
            {
                message = $"The table name '{name}' is a logical value.";
                return false;
            }

            if (workbook.HasDefinedName(name))
            {
                message = $"The table name '{name}' is the name of a defined name.";
                return false;
            }

            message = String.Empty;
            return true;
        }

        public Boolean ShowTotalsRow
        {
            get { return _showTotalsRow; }
            set
            {
                var isChanged = _showTotalsRow != value;

                // A read of the names can throw, so it is before the first change. The new totals row does not have the totals,
                // so a later read of a new name would lose them.
                if (isChanged && RangeAddress.IsValid)
                {
                    ForgetFieldNamesOfRemovedTable();
                    ReadChangedFieldNames();
                }

                // The table can insert a data row and the totals row.
                using var filterChange = value && isChanged ? Worksheet.BeginFilterChange() : null;
                if (value && isChanged)
                {
                    AddMissingDataRow(1);
                    InsertRowsBelow(1);
                }
                else if (isChanged)
                {
                    // The delete throws for a part of an array formula. Check it before the fields keep their totals.
                    var check = ArrayFormulaShiftCheck.CheckOperation(Worksheet);
                    if (RangeAddress.IsValid)
                        check.Delete(true, Area.SliceFromBottom(1));

                    using var resumer = check.Begin();
                    ReadTotals();
                    this.Fields.ForEach(f => f.KeepTotalsRowFormula());
                    DeleteTotalsRowAndKeepFields();
                }

                _showTotalsRow = value;

                // The totals row was the last row, so its delete removed the table.
                if (!RangeAddress.IsValid)
                    return;

                // Invalidate fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

                if (_showTotalsRow && isChanged)
                    this.Fields.ForEach(f => f.RestoreTotalsCell());

                // The getter sets the range, so a filter that the caller holds also gets the new range.
                _ = AutoFilter;

                OnChanged();
            }
        }

        public IXLRangeRow? HeadersRow()
        {
            return HeadersRow(true);
        }

        internal XLRangeRow? HeadersRow(Boolean scanForNewFieldsNames)
        {
            if (!ShowHeaderRow) return null;

            if (scanForNewFieldsNames)
            {
                var tempResult = FieldNames;
            }

            return FirstRow();
        }

        public IXLRangeRow? TotalsRow()
        {
            return ShowTotalsRow ? LastRow() : null;
        }

        /// <summary>
        /// Gets the header row of a table that shows the header row.
        /// </summary>
        /// <exception cref="InvalidOperationException">The table does not show the header row.</exception>
        internal XLRangeRow ShownHeadersRow(Boolean scanForNewFieldsNames)
        {
            return HeadersRow(scanForNewFieldsNames) ?? throw new InvalidOperationException("The table does not show the header row.");
        }

        /// <summary>
        /// Gets the totals row of a table that shows the totals row.
        /// </summary>
        /// <exception cref="InvalidOperationException">The table does not show the totals row.</exception>
        internal XLRangeRow ShownTotalsRow()
        {
            return ShowTotalsRow ? LastRow() : throw new InvalidOperationException("The table does not show the totals row.");
        }

        /// <summary>
        /// Gets the data range of a table that has data rows.
        /// </summary>
        /// <exception cref="InvalidOperationException">The table has no data rows.</exception>
        private IXLTableRange DataRangeOrThrow()
        {
            return DataRange ?? throw new InvalidOperationException("The table has no data rows.");
        }

        public IXLTableField Field(String fieldName)
        {
            return Field(GetFieldIndex(fieldName));
        }

        IXLTableField IXLTable.Field(Int32 fieldIndex)
        {
            return Field(fieldIndex);
        }

        internal XLTableField Field(Int32 fieldIndex)
        {
            return FieldNames.Values.First(f => f.Index == fieldIndex);
        }

        IEnumerable<IXLTableField> IXLTable.Fields => Fields;

        internal IEnumerable<XLTableField> Fields
        {
            get
            {
                // Read the names one time, because the read of a header row with a formula is slow for many columns.
                var fields = new XLTableField?[ColumnCount()];
                foreach (var tableField in FieldNames.Values)
                {
                    if (tableField.Index < fields.Length)
                        fields[tableField.Index] ??= tableField;
                }

                for (var i = 0; i < fields.Length; i++)
                    yield return fields[i] ?? Field(i);
            }
        }

        public IXLTable Resize(IXLRangeAddress rangeAddress)
        {
            return Resize(Worksheet.Range(rangeAddress));
        }

        public IXLTable Resize(string rangeAddress)
        {
            var range = Worksheet.Range(rangeAddress) ?? throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.", nameof(rangeAddress));
            return Resize(range);
        }

        public IXLTable Resize(IXLCell firstCell, IXLCell lastCell)
        {
            return Resize(Worksheet.Range(firstCell, lastCell));
        }

        public IXLTable Resize(string firstCellAddress, string lastCellAddress)
        {
            return Resize(Worksheet.Range(firstCellAddress, lastCellAddress));
        }

        public IXLTable Resize(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
        {
            return Resize(Worksheet.Range(firstCellAddress, lastCellAddress));
        }

        public IXLTable Resize(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
        {
            return Resize(Worksheet.Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn));
        }

        public IXLTable Resize(IXLRange range)
        {
            if (!this.ShowHeaderRow)
                throw new NotImplementedException("Resizing of tables with no headers not supported yet.");

            if (this.Worksheet != range.Worksheet)
                throw new InvalidOperationException("You cannot resize a table to a range on a different sheet.");

            // As in Excel, a range that ends above the totals row does not contain a new totals row.
            if (ShowTotalsRow && range.LastRow().RowNumber() < ShownTotalsRow().RowNumber())
                range = Worksheet.Range(Area.FromRangeAddress(range.RangeAddress).ExtendBelow(1));

            ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(Worksheet, Area.FromRangeAddress(range.RangeAddress));

            var totalsRowChanged = this.ShowTotalsRow ? range.LastRow().RowNumber() - ShownTotalsRow().RowNumber() : 0;
            var oldTotalsRowNumber = this.ShowTotalsRow ? ShownTotalsRow().RowNumber() : -1;

            // Check the insert and the delete of the totals row before the first change to the sheet.
            using var resumer = CheckResize(range, totalsRowChanged).Begin();
            using var filterChange = Worksheet.BeginFilterChange();

            var oldFields = FieldNames.Values.ToHashSet();
            var hasNewHeaderRow = false;

            // Force evaluation of f.Column field
            var tempArray = this.Fields.Select(f => f.Column).ToArray();

            ReadColumnFormulas(isRemoval: false);
            ReadTotals();
            _movedTotalsRowFormulas = GetMovedTotalsRowFormulas(range, totalsRowChanged);

            // An insert of the new totals row moves the old one out of the table. A new header row can remove a field whose column
            // stays, and its total stays in the old row. With more rows, the table deletes the old totals row.
            var newArea = Area.FromRangeAddress(range.RangeAddress);
            var totalsRowCount = ShowTotalsRow ? 1 : 0;
            var firstNewDataRow = Area.BottomRow - totalsRowCount + 1;
            var lastNewDataRow = newArea.BottomRow - totalsRowCount;
            using var newRowFormulas = newArea.TopRow == Area.TopRow && firstNewDataRow <= lastNewDataRow ? new NewRowFormulas(this, 0) : null;
            var canRemoveEachField = totalsRowChanged < 0 && newArea.TopRow != Area.TopRow;
            if (totalsRowChanged <= 0)
                WriteTableNameInTotals(point => canRemoveEachField || point.Column < newArea.LeftColumn || point.Column > newArea.RightColumn);
            var oldColumns = _fieldNames.Values.ToDictionary(f => f, f => Area.LeftColumn + f.Index);

            var firstRow = range.Row(1);
            var headersRow = ShownHeadersRow(true);
            if (!firstRow.FirstCell().Address.Equals(headersRow.FirstCell().Address)
                || !firstRow.LastCell().Address.Equals(headersRow.LastCell().Address))
            {
                hasNewHeaderRow = true;
                var headerCells = firstRow.Cells().Cast<XLCell>().ToList();

                // The check calculated the cells. A new calculation in the middle of the change can throw.
                var usedNames = CreateNameSet(GetHeaderTexts(headerCells));
                var co = 1;
                foreach (var c in headerCells)
                {
                    if (c.IsEmpty(XLCellsUsedOptions.Contents))
                    {
                        var name = GetUniqueName(usedNames, co);
                        c.SetValue(name, false, false);
                        usedNames.Add(name);
                    }

                    co++;
                }
            }

            Area? insertedColumns = null;
            if (totalsRowChanged < 0)
            {
                var totalsRowNumber = ShownTotalsRow().RowNumber();
                insertedColumns = Area.FromRangeAddress(range.RangeAddress);
                var rowBelowNewTotalsRow = range.Rows(r => r.RowNumber().Equals(totalsRowNumber + totalsRowChanged)).Single();
                ChangeCellsAndKeepFields(() => rowBelowNewTotalsRow.InsertRowsAbove(1));
                range = Worksheet.Range(range.FirstCell(), range.LastCell().CellAbove());

                // The insert can move the old totals row out of the sheet. The new row replaces it.
                _showTotalsRow = true;
            }
            else if (totalsRowChanged > 0)
            {
                // The delete moves the range object up. Keep the address that the caller gave. The delete is before the insert,
                // so the insert does not move a cell out of the sheet.
                var newAddress = range.RangeAddress;
                var oldTotalsRow = ShownTotalsRow().AsRange().RangeAddress;
                var newTotalsRowNumber = oldTotalsRow.FirstAddress.RowNumber + totalsRowChanged;
                DeleteTotalsRowAndKeepFields();
                Worksheet.Range(newTotalsRowNumber, oldTotalsRow.FirstAddress.ColumnNumber, newTotalsRowNumber, oldTotalsRow.LastAddress.ColumnNumber)
                    .InsertRowsAbove(1);

                // The last row of the new range replaces the deleted totals row.
                _showTotalsRow = true;
                range = Worksheet.Range(
                    newAddress.FirstAddress.RowNumber,
                    newAddress.FirstAddress.ColumnNumber,
                    newAddress.LastAddress.RowNumber,
                    newAddress.LastAddress.ColumnNumber);
            }

            // In the same header row, a field stays at its column. The name can't find the field of a formula, because the result
            // gets a number only while a different field has the same name. In a different row, a header without a field is a new
            // field.
            var isSameHeaderRow = range.RangeAddress.FirstAddress.RowNumber == RangeAddress.FirstAddress.RowNumber;
            var movedFields = new List<XLTableField>();
            if (isSameHeaderRow)
                KeepFieldsOf((XLRangeAddress)range.RangeAddress);
            else if (ShowTotalsRow && totalsRowChanged == 0)
                movedFields = RemoveTotalsOfOtherColumns(Area.FromRangeAddress(range.RangeAddress));

            ChangeColumns((XLRangeAddress)range.RangeAddress);
            if (!isSameHeaderRow)
                _hasMovedFields = true;

            // The new totals row does not have the totals yet.
            RescanFieldNames(hasTotalsCells: false);
            foreach (var formula in CalculatedColumnFormulas)
                formula.OnResized();

            newRowFormulas?.WriteToBlankCells(firstNewDataRow, lastNewDataRow);

            // The scan can find new names when the address stays the same.
            OnChanged();
            this.Fields.ForEach(f => f.InvalidateColumn());

            if (this.ShowTotalsRow)
            {
                foreach (var f in this._fieldNames.Values)
                {
                    var fieldColumn = f.Index + 1;
                    var c = ShownTotalsRow().Cell(fieldColumn);
                    if (!c.IsEmpty() && !c.HasFormula && hasNewHeaderRow && !oldFields.Contains(f))
                    {
                        f.SetTotalsRowLabelText(c.GetFormattedString());
                    }
                }

                var fieldsWithNewCell = totalsRowChanged != 0 ? _fieldNames.Values.ToList() : movedFields;
                foreach (var f in fieldsWithNewCell)
                {
                    f.RestoreTotalsRowFormula(_movedTotalsRowFormulas.GetValueOrDefault(f));
                    var fieldColumn = f.Index + 1;
                    var c = ShownTotalsRow().Cell(fieldColumn);
                    if (!string.IsNullOrEmpty(f.TotalsRowLabel))
                        f.WriteLabelTo((XLCell)c, setTableHeader: true);
                }

                // A cell of the same totals row can have the label or the formula of a removed field.
                foreach (var f in movedFields)
                    f.ReadTotalFromCell();

                // With more rows, the table already deleted the old totals row.
                if (totalsRowChanged <= 0)
                    RemoveOldTotals(oldColumns, oldTotalsRowNumber, insertedColumns);
                else
                    RestoreTotalsOfRemovedFields(oldColumns);
            }

            _movedTotalsRowFormulas = [];
            return this;
        }

        /// <summary>
        /// Write the name of the table in the formulas of the totals that a change puts outside the table. There, a reference
        /// without the name has no table. Call the method before the change, because the formula also needs new field names.
        /// </summary>
        /// <param name="isMovedOut">Does the change put this cell of the totals row outside the table?</param>
        private void WriteTableNameInTotals(Predicate<Point> isMovedOut)
        {
            // An object from IXLRange.AsTable has a name that no formula can use.
            if (!ShowTotalsRow || !HasFormulas || !IsMeantByName())
                return;

            var totals = Area.SliceFromBottom(1);
            for (var column = totals.LeftColumn; column <= totals.RightColumn; ++column)
            {
                var point = new Point(totals.TopRow, column);
                var cell = Worksheet.Cell(point.Row, point.Column);
                if (cell.HasFormula && isMovedOut(point) && XLHiddenTotalsRowFormula.Create(this, cell) is { } formula && formula.TryAddTableName())
                    formula.WriteTo(cell);
            }
        }

        /// <summary>
        /// Write the name of the table in the totals that leave the table. An insert or a delete of cells can move only some cells
        /// of a removed table, because the sheet does not check this table.
        /// </summary>
        internal void WriteTableNameInTotals(XLCellShift shift)
        {
            // Resize moves the totals row and handles the totals itself.
            if (RangeAddress.IsValid && !IsMovedBy(shift) && !_isTotalsRowKept)
                WriteTableNameInTotals(point => shift.Apply(new Area(point)) is { } newArea && !Area.Contains(newArea.FirstPoint));
        }

        /// <summary>
        /// Does the name in a formula mean this table? A removed table keeps its name, and the user can add it again. In the
        /// area of a different table, the references of a formula mean that table.
        /// </summary>
        internal bool IsMeantByName()
        {
            if (_name is null)
                return false;

            if (Worksheet.Workbook.TryGetTable(_name, out var tableOfName))
                return tableOfName == this;

            return !IsInAreaOfOtherTable();
        }

        private bool IsInAreaOfOtherTable()
        {
            return RangeAddress.IsValid && Worksheet.Tables.Any<XLTable>(table => table != this && table.RangeAddress.IsValid && table.Area.Intersects(Area));
        }

        /// <summary>
        /// Remove the totals of the fields that a new header row moves to a different column or removes. The totals row stays,
        /// so its cell would keep the total of a different field. A label and a formula of the user stay for a removed field.
        /// </summary>
        /// <param name="newArea">The new area of the table.</param>
        /// <returns>The moved fields. Their totals must get the new cells.</returns>
        private List<XLTableField> RemoveTotalsOfOtherColumns(Area newArea)
        {
            var headerCells = Worksheet.Range(newArea.SliceFromTop(1)).Cells().Cast<XLCell>().ToList();
            var names = GetFieldNames(GetHeaderTexts(headerCells), headerCells.Select(IsCalculated).ToList());
            var movedFields = new List<XLTableField>();
            var area = Area;
            ChangeCellsAndKeepFields(() =>
            {
                foreach (var field in _fieldNames.Values)
                {
                    var column = area.LeftColumn + field.Index;
                    var newIndex = FindName(field.LastReadName, names);
                    if (newArea.LeftColumn + newIndex == column)
                        continue;

                    if (newIndex is not null)
                    {
                        movedFields.Add(field);
                        if (field.GetCustomTotalsRowFormula() is { } formula)
                            _movedTotalsRowFormulas.Add(field, formula);
                    }

                    field.RemoveOldTotal(new Point(area.BottomRow, column), onlyFunction: newIndex is null);
                }
            });
            return movedFields;
        }

        /// <summary>
        /// Remove the totals from the cells of the old totals row that are not in the table now. A total of a removed column
        /// goes only if the table wrote its formula, because the formula has no column now.
        /// </summary>
        /// <param name="oldColumns">The old columns of the fields.</param>
        /// <param name="oldRow">The old totals row before the insert of the new row.</param>
        /// <param name="inserted">The columns with a new totals row. It is <c>null</c> if the row did not change.</param>
        private void RemoveOldTotals(Dictionary<XLTableField, int> oldColumns, int oldRow, Area? inserted)
        {
            foreach (var (field, column) in oldColumns)
            {
                var isMovedDown = column >= inserted?.LeftColumn && column <= inserted?.RightColumn;
                var row = isMovedDown ? oldRow + 1 : oldRow;

                // The insert can move the cell out of the sheet.
                if (row > XLHelper.MaxRowNumber || Area.Contains(new Point(row, column)))
                    continue;

                var isRemoved = IsRemovedField(field);
                if (inserted is not null || isRemoved)
                    field.RemoveOldTotal(new Point(row, column), isRemoved);
            }
        }

        /// <summary>
        /// Write the labels and the formulas of the user for the removed fields. The table deleted them with the old totals row,
        /// so they move to the new totals row. After a change of the header row, a different field can already have the cell.
        /// </summary>
        private void RestoreTotalsOfRemovedFields(Dictionary<XLTableField, int> oldColumns)
        {
            var area = Area;
            foreach (var (field, column) in oldColumns.Where(x => IsRemovedField(x.Key)))
            {
                var cell = Worksheet.Cell(area.BottomRow, column);
                var isInTable = column >= area.LeftColumn && column <= area.RightColumn;
                if (isInTable && !cell.IsEmpty(XLCellsUsedOptions.Contents))
                    continue;

                if (_movedTotalsRowFormulas.TryGetValue(field, out var formula))
                {
                    if (!isInTable && IsMeantByName())
                        formula.TryAddTableName();

                    formula.WriteTo(cell);
                }
                else if (field.TotalsRowLabelText is not null)
                    field.WriteLabelTo(cell, setTableHeader: false);

                if (isInTable)
                    Field(column - area.LeftColumn).ReadTotalFromCell();
            }
        }

        private bool IsRemovedField(XLTableField field) => _fieldNames.GetValueOrDefault(field.LastReadName) != field;

        private ArrayFormulaShiftCheck.OperationCheck CheckResize(IXLRange range, int totalsRowChanged)
        {
            TableResizeCheck.ThrowIfOtherRangeChanges(this, (XLRange)range, totalsRowChanged);

            // The fields get the names of these cells after the change. The method throws if two names are equal. The read of the
            // values calculates the formulas.
            var newHeaderCells = range.FirstRow().Cells().Cast<XLCell>().ToList();
            foreach (var cell in newHeaderCells)
                _ = cell.Value;

            _ = GetFieldNames(GetHeaderTexts(newHeaderCells), newHeaderCells.Select(IsCalculated).ToList());

            // A check without steps does not read the formulas of the sheet.
            var check = ArrayFormulaShiftCheck.CheckOperation(Worksheet).Resize(this);
            if (totalsRowChanged == 0)
                return check;

            var totalsRowNumber = ShownTotalsRow().RowNumber();
            if (totalsRowChanged < 0)
            {
                // An insert of one row above the new totals row, in the columns of the new range.
                var newRange = range.RangeAddress;
                check.Insert(true, totalsRowNumber + totalsRowChanged, 1, newRange.FirstAddress.ColumnNumber, newRange.LastAddress.ColumnNumber);
            }
            else
            {
                // A delete of the old totals row. Then an insert of the new totals row.
                var left = RangeAddress.FirstAddress.ColumnNumber;
                var right = RangeAddress.LastAddress.ColumnNumber;
                check.Delete(true, new Area(totalsRowNumber, left, totalsRowNumber, right));
                check.Insert(true, totalsRowNumber + totalsRowChanged, 1, left, right);
            }

            return check;
        }

        public IXLTable SetEmphasizeFirstColumn()
        {
            EmphasizeFirstColumn = true;
            return this;
        }

        public IXLTable SetEmphasizeFirstColumn(Boolean value)
        {
            EmphasizeFirstColumn = value;
            return this;
        }

        public IXLTable SetEmphasizeLastColumn()
        {
            EmphasizeLastColumn = true;
            return this;
        }

        public IXLTable SetEmphasizeLastColumn(Boolean value)
        {
            EmphasizeLastColumn = value;
            return this;
        }

        public IXLTable SetShowRowStripes()
        {
            ShowRowStripes = true;
            return this;
        }

        public IXLTable SetShowRowStripes(Boolean value)
        {
            ShowRowStripes = value;
            return this;
        }

        public IXLTable SetShowColumnStripes()
        {
            ShowColumnStripes = true;
            return this;
        }

        public IXLTable SetShowColumnStripes(Boolean value)
        {
            ShowColumnStripes = value;
            return this;
        }

        public IXLTable SetShowTotalsRow()
        {
            ShowTotalsRow = true;
            return this;
        }

        public IXLTable SetShowTotalsRow(Boolean value)
        {
            ShowTotalsRow = value;
            return this;
        }

        public IXLTable SetShowAutoFilter()
        {
            ShowAutoFilter = true;
            return this;
        }

        public IXLTable SetShowAutoFilter(Boolean value)
        {
            ShowAutoFilter = value;
            return this;
        }

        public new IXLRange Sort(String columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
                                 Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            var columns = XLTableSortReader.Read(this, columnsToSortBy, sortOrder);
            return SortDataRows(columns.Select(column => new XLSortElement(column.Column, column.Order, ignoreBlanks, matchCase)).ToList());
        }

        public new IXLRange Sort(Int32 columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
                                 Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            SortDataRows([new XLSortElement(columnToSortBy, sortOrder, ignoreBlanks, matchCase)]);
            return this;
        }

        public new IXLRange Sort()
        {
            SortDataRows(SortColumns.ToList());
            return this;
        }

        /// <summary>
        /// Sort only the data rows. The header row and the totals row stay at their place.
        /// </summary>
        /// <returns>The range of the data rows.</returns>
        private IXLRange SortDataRows(IReadOnlyList<IXLSortElement> columns)
        {
            // The table of the file has no data rows to sort.
            if (IsLoadedWithoutData)
                return this;

            var dataRange = DataRangeOrThrow();
            CopyColumns(columns, dataRange.SortColumns);
            var sortedRange = dataRange.Sort();

            // The sort throws for a wrong column number, so the table gets the columns after the sort.
            SortColumns.Clear();
            CopyColumns(dataRange.SortColumns, SortColumns);
            return sortedRange;

            static void CopyColumns(IEnumerable<IXLSortElement> source, IXLSortElements target)
            {
                foreach (var column in source)
                    target.Add(column.ElementNumber, column.SortOrder, column.IgnoreBlanks, column.MatchCase);
            }
        }

        public new IXLTable Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            base.Clear(clearOptions);
            return this;
        }

        IXLAutoFilter IXLTable.AutoFilter
        {
            get { return AutoFilter; }
        }

        #endregion IXLTable Members

        private void InitializeValues(Boolean setAutofilter)
        {
            ShowRowStripes = true;
            _showHeaderRow = true;
            if (setAutofilter)
                InitializeAutoFilter();
        }

        public void InitializeAutoFilter()
        {
            ShowAutoFilter = true;
        }

        /// <summary>
        /// Set the header row of a new table. The sheet can return an unused table object of the same cells, for example
        /// from <see cref="IXLRange.AsTable()"/>. The fields of that object can have different names.
        /// </summary>
        internal void InitializeHeaderRow(Boolean hasHeaderRow)
        {
            // The header cells can have new values since the last read of the fields.
            ForgetFieldNames();
            if (hasHeaderRow && _showHeaderRow)
                return;

            _showHeaderRow = hasHeaderRow;
            _fieldNames = CreateFieldNames();
        }

        /// <summary>
        /// Call when the table goes into the list of the sheet.
        /// </summary>
        /// <param name="readCells">
        /// Read the fields from the cells? If not, the caller sets the fields and their totals after this method.
        /// </param>
        internal void OnAddedToTables(bool readCells)
        {
            // From now on, each rename changes the name of the table in the totals.
            var nameInTotals = _nameInTotals;
            _nameInTotals = null;

            // An insert can move a removed table out of the sheet.
            if (!readCells || !RangeAddress.IsValid)
                return;

            // A header formula can use a total, so the totals get the name first.
            if (nameInTotals is not null)
                RenameTotalsOfRemovedTable(nameInTotals);

            // The header cells of a removed table can change.
            ForgetFieldNames();
            if (!_showHeaderRow)
            {
                ReadTotals(Area);
                return;
            }

            CalculateCells(Area.SliceFromTop(1));
            WriteNamesToEmptyHeaderCells();

            // A new table has no fields. Its first read makes them.
            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            if (_fieldNames.Count > 0 && HasUniqueNames(headerCells))
                ReadFieldNamesWithoutCellChange(headerCells);

            ReadTotals(Area);
        }

        /// <summary>
        /// Write a name to each header cell without content. The method does not calculate the other header cells.
        /// </summary>
        internal void WriteNamesToEmptyHeaderCells()
        {
            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            var usedNames = CreateNameSet(GetHeaderTexts(headerCells));
            for (var i = 0; i < headerCells.Count; ++i)
            {
                // Be careful here. Fields names may actually be whitespace, but not empty
                if (!headerCells[i].IsEmpty(XLCellsUsedOptions.Contents))
                    continue;

                var name = GetUniqueName(usedNames, i + 1);
                headerCells[i].SetValue(name, false, false);
                usedNames.Add(name);
            }
        }

        /// <summary>
        /// Use the names of the fields as the results of the header formulas that have no result yet. The formulas and their
        /// dependents still need a calculation.
        /// </summary>
        internal void SetMissingHeaderResults()
        {
            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>();
            foreach (var (cell, field) in headerCells.Zip(_fieldNames.Values.OrderBy(field => field.Index)))
            {
                // The reader gives an empty text to a cell of a text type without a value. A formula with a value is not dirty.
                if (cell.Formula is not { } formula || !(cell.CachedValue.IsBlank || (formula.IsDirty && cell.CachedValue.Equals(string.Empty))))
                    continue;

                cell.SetOnlyValue(field.LastReadName);
                Worksheet.Workbook.CalcEngine.OnResultSetInLoad(Worksheet, cell.Point, formula);
            }
        }

        private static Dictionary<string, XLTableField> CreateFieldNames()
        {
            return new Dictionary<string, XLTableField>(StringComparer.CurrentCultureIgnoreCase);
        }

        /// <summary>
        /// Gets a name for a field that has no text or no unique text in its header cell.
        /// </summary>
        /// <param name="usedNames">The names of the other fields. The collection ignores the case of a name.</param>
        /// <param name="number">The first number for the name. Without a text, it is the position of the field, from 1.</param>
        /// <param name="text">The text before the number.</param>
        private static String GetUniqueName(ICollection<string> usedNames, Int32 number, String text = "Column")
        {
            var name = AddNumber();
            while (usedNames.Contains(name))
            {
                number++;
                name = AddNumber();
            }

            return name;

            // The name must fit in the header cell.
            string AddNumber()
            {
                var suffix = number.ToInvariantString();
                return TableNameGenerator.Shorten(text, XLHelper.CellTextLimit - suffix.Length) + suffix;
            }
        }

        public Int32 GetFieldIndex(String name)
        {
            if (GetCalculatedFieldNames().TryGetValue(name, out var tableField))
                return tableField.Index;

            throw new ArgumentOutOfRangeException("The header row doesn't contain field name '" + name + "'.");
        }

        internal Boolean _showHeaderRow;

        public Boolean ShowHeaderRow
        {
            get { return _showHeaderRow; }
            set
            {
                if (_showHeaderRow == value) return;

                // The address changes before the header row does, so the property is not correct between the two changes.
                var isLoadedWithoutData = IsLoadedWithoutData;
                using var filterChange = Worksheet.BeginFilterChange();
                if (_showHeaderRow)
                {
                    AddMissingDataRow(0);
                    if (RowCount() == 1)
                        throw new InvalidOperationException("The table has only a header row, so the header row can't be hidden.");

                    // The loop below gives new names to cells with white space only. A header formula can read these cells.
                    ReadCalculatedFieldNames();
                    var headersRow = ShownHeadersRow(true);
                    var headerCells = headersRow.Cells().ToList();
                    var headerTexts = GetHeaderTexts(headerCells);
                    var usedNames = CreateNameSet(headerTexts);
                    for (var i = 0; i < headerCells.Count; ++i)
                    {
                        if (!String.IsNullOrWhiteSpace(headerTexts[i]))
                            continue;

                        var name = GetUniqueName(usedNames, i + 1);
                        ((XLCell)headerCells[i]).SetValue(name, setTableHeader: true, checkMergedRanges: true);
                        usedNames.Add(name);
                    }

                    // After the clear, no cell has the new results.
                    ReadCalculatedFieldNames();
                    ReplaceFormulasAcrossHeaderRow();
                    headersRow.ClearCells();
                    RangeAddress = new XLRangeAddress(
                        new XLAddress(Worksheet, RangeAddress.FirstAddress.RowNumber + 1,
                                      RangeAddress.FirstAddress.ColumnNumber,
                                      RangeAddress.FirstAddress.FixedRow,
                                      RangeAddress.FirstAddress.FixedColumn),
                        RangeAddress.LastAddress);
                }
                else
                {
                    // No row is above a table in the first row, so the table moves down.
                    var isInFirstRow = RangeAddress.FirstAddress.RowNumber == 1;
                    var asRange = Worksheet.Range(
                        isInFirstRow ? 1 : RangeAddress.FirstAddress.RowNumber - 1,
                        RangeAddress.FirstAddress.ColumnNumber,
                        RangeAddress.LastAddress.RowNumber,
                        RangeAddress.LastAddress.ColumnNumber);
                    var firstRow = asRange.FirstRow();
                    IXLRangeRow rangeRow;
                    if (!isInFirstRow && firstRow.IsEmpty(XLCellsUsedOptions.All) && !IsInOtherTableOrFilter(firstRow))
                    {
                        rangeRow = firstRow;
                        RangeAddress = new XLRangeAddress(
                            new XLAddress(Worksheet,
                                RangeAddress.FirstAddress.RowNumber - 1,
                                RangeAddress.FirstAddress.ColumnNumber,
                                RangeAddress.FirstAddress.FixedRow,
                                RangeAddress.FirstAddress.FixedColumn),
                            RangeAddress.LastAddress);
                    }
                    else
                    {
                        ThrowIfNoSpaceBelow(1);
                        var fAddress = RangeAddress.FirstAddress;
                        //var lAddress = RangeAddress.LastAddress;

                        rangeRow = (isInFirstRow ? firstRow.InsertRowsAbove(1, false) : firstRow.InsertRowsBelow(1, false)).First();

                        RangeAddress = new XLRangeAddress(
                            fAddress,
                            RangeAddress.LastAddress);
                    }

                    foreach (var f in Fields)
                        ((XLCell)rangeRow.Cell(f.Index + 1)).SetContent(f.Name, setTableHeader: true, checkMergedRanges: true);
                }

                _showHeaderRow = value;
                IsLoadedWithoutData = isLoadedWithoutData && DataRange is null;
                OnFilteredRowsChanged();

                // Invalidate fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());
                OnChanged();
            }
        }

        private Boolean IsInOtherTableOrFilter(IXLRangeBase range)
        {
            if (Worksheet.AutoFilter is { IsEnabled: true, Range: { RangeAddress.IsValid: true } filterRange } && filterRange.Intersects(range))
                return true;

            return Worksheet.Tables.Any<XLTable>(table => table != this && table.RangeAddress.IsValid && table.Intersects(range));
        }

        public IXLTable SetShowHeaderRow()
        {
            return SetShowHeaderRow(true);
        }

        public IXLTable SetShowHeaderRow(Boolean value)
        {
            ShowHeaderRow = value;
            return this;
        }

        public void ExpandTableRows(Int32 rows)
        {
            RangeAddress = new XLRangeAddress(
                RangeAddress.FirstAddress,
                new XLAddress(Worksheet, Math.Min(RangeAddress.LastAddress.RowNumber + rows, XLHelper.MaxRowNumber),
                                         RangeAddress.LastAddress.ColumnNumber,
                                         RangeAddress.LastAddress.FixedRow,
                                         RangeAddress.LastAddress.FixedColumn));
        }

        /// <summary>
        /// Add the rows above the table to the table.
        /// </summary>
        internal void ExpandToFirstCell(XLAddress firstAddress)
        {
            RangeAddress = new XLRangeAddress(firstAddress, RangeAddress.LastAddress);
        }

        private protected override XLRangeColumn GetColumn(XLRangeAddress address) => Worksheet.TableColumn(this, address);

        IXLPivotTable IXLRangeBase.CreatePivotTable(IXLCell targetCell, String name)
        {
            return CreatePivotTable(targetCell, name);
        }

        internal new XLPivotTable CreatePivotTable(IXLCell targetCell, String name)
        {
            return (XLPivotTable)targetCell.Worksheet.PivotTables.Add(name, targetCell, this);
        }

        public IEnumerable<dynamic> AsDynamicEnumerable()
        {
            // A table without data rows gives no objects.
            if (DataRange is not { } dataRange)
                yield break;

            var fieldNames = GetFieldsAfterCalculation().Select(field => field.Name).ToList();
            foreach (var row in dataRange.Rows())
            {
                var expando = new ExpandoObject();
                for (var i = 0; i < fieldNames.Count; ++i)
                {
                    var value = row.Cell(i + 1).Value;
                    // ExpandoObject supports IDictionary so we can extend it like this
                    IDictionary<string, object?> expandoDict = expando;
                    expandoDict[fieldNames[i]] = value;
                }

                yield return expando;
            }
        }

        public DataTable AsNativeDataTable()
        {
            var table = new DataTable(this.Name);

            // The types of the columns also need the new results.
            foreach (var (f, fieldName) in GetFieldsAfterCalculation())
            {
                Type type = typeof(object);
                if (f.IsConsistentDataType())
                {
                    var c = f.Column.Cells().Skip(this.ShowHeaderRow ? 1 : 0).First();
                    switch (c.DataType)
                    {
                        case XLDataType.Text:
                            type = typeof(String);
                            break;

                        case XLDataType.Boolean:
                            type = typeof(Boolean);
                            break;

                        case XLDataType.DateTime:
                            type = typeof(DateTime);
                            break;

                        case XLDataType.TimeSpan:
                            type = typeof(TimeSpan);
                            break;

                        case XLDataType.Number:
                            type = typeof(Double);
                            break;
                    }
                }

                table.Columns.Add(fieldName, type);
            }

            // A table without data rows gives a data table without rows.
            if (DataRange is not { } dataRange)
                return table;

            foreach (var row in dataRange.Rows())
            {
                var dr = table.NewRow();

                for (var i = 0; i < table.Columns.Count; ++i)
                    dr[i] = row.Cell(i + 1).Value.ToObject();

                table.Rows.Add(dr);
            }

            return table;
        }

        /// <summary>
        /// Gets the fields in the order of the columns, for code that then reads the data cells. The read of a data cell can
        /// calculate the workbook, and a new result in a header cell changes the name of a field. So calculate before.
        /// </summary>
        private List<(XLTableField Field, String Name)> GetFieldsAfterCalculation()
        {
            // The names in the empty header cells come first, because a data cell can also read them.
            _ = GetCalculatedFieldNames();
            var fields = Fields.Cast<XLTableField>().Select(field => (field, field.LastReadName)).ToList();
            CalculateCells(Area);
            return fields;
        }

        /// <summary>
        /// Calculate the header cells with a formula and read the names of the new results. Call it before code that uses the
        /// names and that can also calculate the workbook.
        /// </summary>
        /// <returns><c>false</c> if two header cells have the same constant text. Such a table has no names.</returns>
        internal bool ReadCalculatedFieldNames()
        {
            // The calculation itself can run code that searches a name.
            var canCalculate = !Worksheet.Workbook.CalcEngine.IsRecalculating;
            if (HasCurrentFieldNames || HasHeldFieldNames || HasCurrentCalculatedFieldNames(canCalculate))
                return true;

            if (canCalculate && ShowHeaderRow && ShownHeadersRow(false).Cells().Cast<XLCell>().Any(IsCalculated))
                HeaderRowCalculation.Calculate(Worksheet.Workbook, this);

            if (ShowHeaderRow && !HasUniqueHeaderNames())
                return false;

            _ = FieldNames;
            _lastChangeCounts = GetChangeCounts();
            _calculatedHeaderCells = canCalculate && !HasCurrentFieldNames
                ? ShownHeadersRow(false).Cells().Cast<XLCell>()
                    .Zip(_fieldNames.Values.OrderBy(field => field.Index), (cell, field) => (cell, cell.Formula, cell.CachedValue, field.LastReadName))
                    .ToList()
                : null;
            return true;
        }

        /// <summary>
        /// A loop over the rows can search a name for each row, and it can write a cell of the row. A new read of the names for
        /// each row is slow. Thus the method looks for a change of the workbook, and then for a change of the header cells.
        /// </summary>
        private bool HasCurrentCalculatedFieldNames(bool canCalculate)
        {
            if (_calculatedHeaderCells is null || _lastChangeCounts is not { } lastCounts || !lastCounts.Address.Equals(RangeAddress))
                return false;

            if (lastCounts == GetChangeCounts())
                return true;

            if (!canCalculate)
                return false;

            var workbook = Worksheet.Workbook;
            workbook.CalcEngine.CalculateSpills(workbook);
            for (var i = 0; i < _calculatedHeaderCells.Count; ++i)
            {
                var (cell, formula, value, name) = _calculatedHeaderCells[i];
                if (cell.Formula != formula || !cell.CachedValue.Equals(value) || cell.NeedsRecalculation)
                    return false;

                // A different read can change the names before the header cells get their old values again.
                if (!_fieldNames.TryGetValue(name, out var field) || field.Index != i || field.LastReadName != name)
                    return false;
            }

            _lastChangeCounts = GetChangeCounts();
            return true;
        }

        /// <summary>
        /// Gets the fields for a search by name. A name always means the column that has this name after the calculation of the
        /// header cells.
        /// </summary>
        /// <exception cref="ArgumentException">Two header cells have the same constant text.</exception>
        internal Dictionary<String, XLTableField> GetCalculatedFieldNames()
        {
            return ReadCalculatedFieldNames() ? _fieldNames : FieldNames;
        }

        /// <summary>
        /// Calculate the changed formulas of the workbook, if a cell of the area needs it. A formula that fails keeps its old
        /// value. It throws when code reads its value.
        /// </summary>
        private void CalculateCells(Area area)
        {
            var workbook = Worksheet.Workbook;

            // A formula of a different cell can fill a cell that a header formula reads.
            workbook.CalcEngine.CalculateSpills(workbook);
            CalculateFormulasIn([area]);
        }

        public IXLTable CopyTo(IXLWorksheet targetSheet)
        {
            if (targetSheet == Worksheet)
                throw new InvalidOperationException("Cannot copy table to the worksheet it already belongs to.");

            // The copy of a worksheet does not do these checks, because its target is a new sheet.
            var sheet = (XLWorksheet)targetSheet;
            ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(sheet, Area);
            sheet.CheckRangeNotOverlappingOtherEntities(sheet.Range(Area));

            // A table with two equal header texts has no fields. The read throws before the first change.
            ForgetFieldNamesOfRemovedTable();
            _ = FieldNames;
            ThrowIfFormulaHasNoR1C1Text(Area);

            var name = TableNameGenerator.GetCopyName(sheet.Workbook, Name, TableNameGenerator.GetTableNames(sheet.Workbook));
            using var copiedNames = new FieldNameHold();

            // The other rules of the sheet can use the source table, so they keep its name.
            var hasNewName = name != Name;
            HashSet<XLDataValidation> otherDataValidations = hasNewName ? new(sheet.DataValidations, ReferenceEqualityComparer.Instance) : [];
            HashSet<XLConditionalFormat> otherConditionalFormats = hasNewName ? new(sheet.ConditionalFormats, ReferenceEqualityComparer.Instance) : [];
            var copy = CopyTo(sheet, copyData: true, name, copiedNames);
            if (_nameInTotals is not null)
                copy.RenameTotalsOfRemovedTable(_nameInTotals);

            // A copied formula that uses the table refers to the copy, as in the copy of a sheet.
            if (hasNewName)
            {
                var newNames = new Dictionary<string, string> { { Name, name } };
                sheet.RenameTablesInFormulas([copy], copy.Area, newNames);
                var rename = new XLTableRename(newNames);
                foreach (var dataValidation in sheet.DataValidations.Where<XLDataValidation>(rule => !otherDataValidations.Contains(rule)))
                    dataValidation.RenameReferences(rename);

                foreach (var conditionalFormat in sheet.ConditionalFormats.Where<XLConditionalFormat>(rule => !otherConditionalFormats.Contains(rule)))
                    conditionalFormat.RenameReferences(rename, sheet, conditionalFormat.Areas[0].FirstPoint);
            }

            copiedNames.ReplaceChangedHeaderFormulas();
            return copy;
        }

        /// <summary>
        /// Update the table after a delete of the full totals row, or after an insert that moves the row out of the sheet.
        /// The last row of the table is now a data row.
        /// </summary>
        internal void OnLostTotalsRow()
        {
            _showTotalsRow = false;
            if (!_isTotalsRowKept)
                _fieldNames.Values.ForEach(field => field.ClearTotals());
        }

        private void DeleteTotalsRowAndKeepFields() => ChangeCellsAndKeepFields(() => ShownTotalsRow().Delete());

        private void ChangeCellsAndKeepFields(Action change)
        {
            _isTotalsRowKept = true;
            try
            {
                change();
            }
            finally
            {
                _isTotalsRowKept = false;
            }
        }

        /// <summary>
        /// Get the custom formulas of the totals row for its new position after <see cref="Resize(IXLRange)"/>.
        /// </summary>
        private Dictionary<XLTableField, XLHiddenTotalsRowFormula> GetMovedTotalsRowFormulas(IXLRange newRange, int totalsRowChanged)
        {
            var formulas = new Dictionary<XLTableField, XLHiddenTotalsRowFormula>();
            if (totalsRowChanged == 0)
                return formulas;

            var tableArea = Area;
            var newArea = Area.FromRangeAddress(newRange.RangeAddress);
            var insertedColumns = totalsRowChanged < 0 ? newArea : tableArea;
            var insert = new XLCellShift(Worksheet, new Area(newArea.BottomRow, insertedColumns.LeftColumn, newArea.BottomRow, insertedColumns.RightColumn), true, true);
            XLCellShift? delete = totalsRowChanged < 0 ? null : new XLCellShift(Worksheet, tableArea.SliceFromBottom(1), false, true);
            foreach (var field in Fields.Cast<XLTableField>())
            {
                if (field.GetCustomTotalsRowFormula() is not { } formula)
                    continue;

                formula.MoveTotalsRow(tableArea, newArea.BottomRow, delete, insert);
                formulas.Add(field, formula);
            }

            return formulas;
        }

        /// <summary>
        /// The custom formulas of the totals during <see cref="Resize(IXLRange)"/>, when the sheet does not have them.
        /// </summary>
        private Dictionary<XLTableField, XLHiddenTotalsRowFormula> _movedTotalsRowFormulas = [];

        /// <summary>
        /// The custom formulas of the totals that the sheet does not have. They need the new names of the fields.
        /// </summary>
        internal IEnumerable<XLHiddenTotalsRowFormula> TotalsRowFormulasWithoutCell => HiddenTotalsRowFormulas.Concat(_movedTotalsRowFormulas.Values);

        internal IEnumerable<XLCalculatedColumnFormula> CalculatedColumnFormulas => _fieldNames.Values.Select(f => f.CalculatedColumnFormula).OfType<XLCalculatedColumnFormula>();

        /// <summary>
        /// The custom formulas of a hidden totals row. The sheet does not have these formulas.
        /// </summary>
        internal IEnumerable<XLHiddenTotalsRowFormula> HiddenTotalsRowFormulas => _fieldNames.Values.Select(f => f.HiddenTotalsRowFormula).OfType<XLHiddenTotalsRowFormula>();

        /// <summary>
        /// Copy the table to the same cells of a different sheet.
        /// </summary>
        /// <param name="targetSheet">The sheet of the copy.</param>
        /// <param name="copyData">
        /// If false, the sheet already has the cells of the table and the visibility of its rows.
        /// </param>
        /// <param name="name">The name of the copy.</param>
        internal XLTable CopyTo(XLWorksheet targetSheet, bool copyData, string name)
        {
            using var copiedNames = new FieldNameHold();
            var copy = CopyTo(targetSheet, copyData, name, copiedNames);
            copiedNames.ReplaceChangedHeaderFormulas();
            return copy;
        }

        /// <summary>
        /// Copy the table as <see cref="CopyTo(XLWorksheet, bool, string)"/>, but do not calculate the copy. The copy keeps the
        /// names of its fields until the dispose of <paramref name="copiedNames"/>. Before that, the caller calls <see
        /// cref="FieldNameHold.ReplaceChangedHeaderFormulas"/>.
        /// </summary>
        internal XLTable CopyTo(XLWorksheet targetSheet, bool copyData, string name, FieldNameHold copiedNames)
        {
            var targetRange = targetSheet.Range(RangeAddress.WithoutWorksheet());

            // The names and the formulas of the totals must be new, and the table keeps them until the copy also has them.
            ReadCalculatedFieldNames();
            using var heldNames = new FieldNameHold([this]);

            // Copy all cells of the table, because its first row and its first column can be blank. The copy of a
            // sheet copies the cells before the tables, so it does not copy the data.
            if (copyData)
                CopyTo((IXLRangeBase)targetRange);

            // The name belongs to an existing table. A name from a file can break a rule of Excel.
            var newTable = (XLTable)targetSheet.Table(targetRange, name, addToTables: true, setAutofilter: true, checkExcelNameRules: false, hasHeaderRow: ShowHeaderRow, hasOwnFields: true);
            newTable._showTotalsRow = ShowTotalsRow;
            newTable._fieldNames = CreateFieldNames();
            newTable._hasMovedFields = false;
            foreach (var field in _fieldNames.Values.OrderBy(field => field.Index))
            {
                var copiedField = newTable.AddField(field.LastReadName);
                copiedField.CopyTotalsRowFrom(field);
                copiedField.CalculatedColumnFormula = field.CalculatedColumnFormula?.CopyTo(copiedField);
                copiedField.HeaderFormatValue = GetTargetFormat(field.HeaderFormatValue);
                copiedField.DataFormatValue = GetTargetFormat(field.DataFormatValue);
                copiedField.TotalFormatValue = GetTargetFormat(field.TotalFormatValue);
                copiedField.CellStyles = field.CellStyles;
            }

            copiedNames.AddCopy(newTable);
            newTable.RelId = null;
            newTable.EmphasizeFirstColumn = EmphasizeFirstColumn;
            newTable.EmphasizeLastColumn = EmphasizeLastColumn;
            newTable.ShowRowStripes = ShowRowStripes;
            newTable.ShowColumnStripes = ShowColumnStripes;
            newTable._showAutoFilter = _showAutoFilter;
            newTable.Theme = Theme;
            newTable.IsLoadedWithoutData = IsLoadedWithoutData;
            newTable.Formats = Formats.CopyTo(targetSheet.Workbook);
            newTable.CellStyles = CellStyles;
            newTable.Comment = Comment;
            newTable.Extensions = Extensions;

            if (!copyData)
                newTable.AutoFilter.CopyConditionsFrom(AutoFilter);
            else
                CopyFilterTo(newTable);

            newTable.OnChanged();
            return newTable;

            // The target can be in a different workbook, and each workbook must register its formats.
            XLDxfValue? GetTargetFormat(XLDxfValue? format)
            {
                return format is null ? null : targetSheet.Workbook.Styles.RegisterDxFormat(format);
            }
        }

        /// <summary>
        /// Calculate the header cells of a copy. The copy keeps the names of the source, so the name replaces each formula with
        /// a different result. The header row can also be empty, if the copy has only the table and not the cells.
        /// </summary>
        /// <returns><c>true</c> if the method changed a cell.</returns>
        internal bool ReplaceChangedHeaderFormulas()
        {
            if (!ShowHeaderRow)
                return false;

            CalculateCells(Area.SliceFromTop(1));
            var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
            var isReplaced = false;
            foreach (var (name, field) in GetFieldNames(headerCells, GetHeaderTexts(headerCells)).Zip(_fieldNames.Values.OrderBy(field => field.Index)))
            {
                if (name == field.LastReadName || field.LastReadName.Length == 0)
                    continue;

                // The cell can keep a different text, for example a merged cell. A repetition then changes nothing.
                var cell = headerCells[field.Index];
                var (oldFormula, oldValue) = (cell.Formula, cell.CachedValue);
                cell.SetContent(field.LastReadName, setTableHeader: false, checkMergedRanges: true);
                isReplaced |= cell.Formula != oldFormula || !cell.CachedValue.Equals(oldValue);
            }

            return isReplaced;
        }

        /// <summary>
        /// Copy the conditions of the filter and its hidden rows, also the ones that the user hid. A hidden row also hides
        /// the cells beside the table. If such a cell has content, copy nothing, because conditions without their hidden
        /// rows are not consistent.
        /// </summary>
        private void CopyFilterTo(XLTable newTable)
        {
            var targetSheet = newTable.Worksheet;
            var hiddenRows = new List<int>();
            if (CanHaveFilteredRows && DataRange is { RangeAddress: var dataAddress })
            {
                var rows = Worksheet.Internals.RowsCollection;
                for (var rowNumber = dataAddress.FirstAddress.RowNumber; rowNumber <= dataAddress.LastAddress.RowNumber; ++rowNumber)
                {
                    if (rows.TryGetValue(rowNumber, out var row) && row.IsHidden)
                        hiddenRows.Add(rowNumber);
                }
            }

            var area = newTable.Area;
            if (hiddenRows.Any(HasContentBesideTable))
                return;

            newTable.AutoFilter.CopyConditionsFrom(AutoFilter);
            foreach (var rowNumber in hiddenRows)
                targetSheet.Row(rowNumber).Hide();

            newTable.AutoFilter.OnHiddenRowsChanged();

            bool HasContentBesideTable(int rowNumber)
            {
                return (area.LeftColumn > 1 && HasContent(rowNumber, 1, area.LeftColumn - 1)) ||
                       (area.RightColumn < XLHelper.MaxColumnNumber && HasContent(rowNumber, area.RightColumn + 1, XLHelper.MaxColumnNumber));
            }

            bool HasContent(int rowNumber, int firstColumn, int lastColumn)
            {
                return !targetSheet.Range(rowNumber, firstColumn, rowNumber, lastColumn).IsEmpty(XLCellsUsedOptions.AllContents | XLCellsUsedOptions.Sparklines);
            }
        }

        #region Append and replace data

        public IXLRange? AppendData(IEnumerable? data, Boolean propagateExtraColumns = false)
        {
            return AppendData(data, transpose: false, propagateExtraColumns: propagateExtraColumns);
        }

        public IXLRange? AppendData(IEnumerable? data, bool transpose, Boolean propagateExtraColumns = false)
        {
            var castedData = data?.Cast<object>().ToArray() ?? Array.Empty<object>();
            if (!castedData.Any() || data is String)
                return null;

            var (rows, propCount, numberOfNewRows) = GetInsertedRows(castedData, transpose, isAppend: true, propagateExtraColumns);
            if (numberOfNewRows == 0)
                return null;

            using var filterChange = Worksheet.BeginFilterChange();
            AddMissingDataRow(numberOfNewRows);
            var lastRowOfOldRange = DataRangeOrThrow().LastRow();
            using var newRowFormulas = propagateExtraColumns ? null : new NewRowFormulas(this, propCount);
            lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
            this.Fields.ForEach(f => f.InvalidateColumn());

            var insertedRange = Worksheet.InsertData(((XLCell)lastRowOfOldRange.RowBelow().FirstCell()).Point, rows, propCount);

            if (propagateExtraColumns)
                PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());
            else
                newRowFormulas?.WriteBelow(lastRowOfOldRange.RowNumber(), insertedRange.ColumnCount());

            return insertedRange;
        }

        public IXLRange? AppendData(DataTable dataTable, Boolean propagateExtraColumns = false)
        {
            ArgumentNullException.ThrowIfNull(dataTable);
            return AppendData(dataTable.Rows.Cast<DataRow>(), propagateExtraColumns: propagateExtraColumns);
        }

        public IXLRange? AppendData<T>(IEnumerable<T>? data, Boolean propagateExtraColumns = false)
        {
            var materializedData = data?.ToArray() ?? Array.Empty<T>();
            if (!materializedData.Any() || data is String)
                return null;

            var (rows, propCount, numberOfNewRows) = GetInsertedRows(materializedData, transpose: false, isAppend: true, propagateExtraColumns);
            using var filterChange = Worksheet.BeginFilterChange();
            AddMissingDataRow(numberOfNewRows);
            var lastRowOfOldRange = DataRangeOrThrow().LastRow();
            using var newRowFormulas = propagateExtraColumns ? null : new NewRowFormulas(this, propCount);
            lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
            this.Fields.ForEach(f => f.InvalidateColumn());

            var insertedRange = Worksheet.InsertData(((XLCell)lastRowOfOldRange.RowBelow().FirstCell()).Point, rows, propCount);

            if (propagateExtraColumns)
                PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());
            else
                newRowFormulas?.WriteBelow(lastRowOfOldRange.RowNumber(), insertedRange.ColumnCount());

            return insertedRange;
        }

        public IXLRange ReplaceData(IEnumerable data, Boolean propagateExtraColumns = false)
        {
            return ReplaceData(data, transpose: false, propagateExtraColumns: propagateExtraColumns);
        }

        public IXLRange ReplaceData(IEnumerable data, bool transpose, Boolean propagateExtraColumns = false)
        {
            var castedData = data is null or String ? Array.Empty<object>() : data.Cast<object>().ToArray();
            var (rows, propCount, numberOfNewRows) = GetInsertedRows(castedData, transpose, isAppend: false, propagateExtraColumns);
            if (numberOfNewRows == 0)
                throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

            using var filterChange = Worksheet.BeginFilterChange();
            var missesDataRow = MissesDataRow;
            AddMissingDataRow(numberOfNewRows - (DataRange?.RowCount() ?? 1));
            var firstDataRowNumber = DataRangeOrThrow().FirstRow().RowNumber();
            var lastDataRowNumber = DataRangeOrThrow().LastRow().RowNumber();

            // Resize table
            var sizeDifference = numberOfNewRows - DataRangeOrThrow().RowCount();
            using var newRowFormulas = propagateExtraColumns || (sizeDifference <= 0 && !missesDataRow) ? null : new NewRowFormulas(this, propCount);
            if (sizeDifference > 0)
                DataRangeOrThrow().LastRow().InsertRowsBelow(sizeDifference);
            else if (sizeDifference < 0)
            {
                DataRangeOrThrow().Rows
                (
                    lastDataRowNumber + sizeDifference + 1 - firstDataRowNumber + 1,
                    lastDataRowNumber - firstDataRowNumber + 1
                )
                .Delete();

                // No propagation needed when reducing the number of rows
                propagateExtraColumns = false;
            }

            // The copy of the extra columns also reads the fields. The read throws if two header cells have the same text, so do it
            // before the first change.
            if (sizeDifference != 0 || propagateExtraColumns)
                // Invalidate table fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

            var replacedRange = Worksheet.InsertData(((XLCell)DataRangeOrThrow().FirstCell()).Point, rows, propCount);

            if (propagateExtraColumns)
                PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);
            else
                newRowFormulas?.WriteBelow(missesDataRow ? firstDataRowNumber - 1 : lastDataRowNumber, replacedRange.ColumnCount());

            return replacedRange;
        }

        public IXLRange ReplaceData(DataTable dataTable, Boolean propagateExtraColumns = false)
        {
            ArgumentNullException.ThrowIfNull(dataTable);
            return ReplaceData(dataTable.Rows.Cast<DataRow>(), propagateExtraColumns: propagateExtraColumns);
        }

        public IXLRange ReplaceData<T>(IEnumerable<T> data, Boolean propagateExtraColumns = false)
        {
            var materializedData = data?.ToArray() ?? Array.Empty<T>();
            if (!materializedData.Any() || data is String)
                throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

            var (rows, propCount, numberOfNewRows) = GetInsertedRows(materializedData, transpose: false, isAppend: false, propagateExtraColumns);
            using var filterChange = Worksheet.BeginFilterChange();
            var missesDataRow = MissesDataRow;
            AddMissingDataRow(numberOfNewRows - (DataRange?.RowCount() ?? 1));
            var firstDataRowNumber = DataRangeOrThrow().FirstRow().RowNumber();
            var lastDataRowNumber = DataRangeOrThrow().LastRow().RowNumber();

            // Resize table
            var sizeDifference = numberOfNewRows - DataRangeOrThrow().RowCount();
            using var newRowFormulas = propagateExtraColumns || (sizeDifference <= 0 && !missesDataRow) ? null : new NewRowFormulas(this, propCount);
            if (sizeDifference > 0)
                DataRangeOrThrow().LastRow().InsertRowsBelow(sizeDifference);
            else if (sizeDifference < 0)
            {
                DataRangeOrThrow().Rows
                (
                    lastDataRowNumber + sizeDifference + 1 - firstDataRowNumber + 1,
                    lastDataRowNumber - firstDataRowNumber + 1
                )
                .Delete();

                // No propagation needed when reducing the number of rows
                propagateExtraColumns = false;
            }

            // The copy of the extra columns also reads the fields. The read throws if two header cells have the same text, so do it
            // before the first change.
            if (sizeDifference != 0 || propagateExtraColumns)
                // Invalidate table fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

            var replacedRange = Worksheet.InsertData(((XLCell)DataRangeOrThrow().FirstCell()).Point, rows, propCount);

            if (propagateExtraColumns)
                PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);
            else
                newRowFormulas?.WriteBelow(missesDataRow ? firstDataRowNumber - 1 : lastDataRowNumber, replacedRange.ColumnCount());

            return replacedRange;
        }

        /// <summary>
        /// Insert a data row, if the loaded table has a header row, but no data row. The load does not do this, because the
        /// insert moves the cells below the table.
        /// </summary>
        /// <param name="otherNewRows">The number of rows that the caller inserts after this method.</param>
        /// <exception cref="InvalidOperationException">The sheet has no space for all new rows. The table did not change.</exception>
        private void AddMissingDataRow(int otherNewRows)
        {
            var isMissing = MissesDataRow;
            ThrowIfNoSpaceBelow(isMissing ? otherNewRows + 1 : otherNewRows);

            // The caller reads the fields after the change of the rows. The read throws if two header cells have the same text.
            if (isMissing || otherNewRows != 0)
            {
                ForgetFieldNamesOfRemovedTable();
                _ = FieldNames;
            }

            if (!isMissing)
                return;

            // The insert above a totals row expands the table.
            Worksheet.Range(Area.SliceFromTop(1)).InsertRowsBelow(1);
            if (!ShowTotalsRow)
                ExpandTableRows(1);

            Fields.ForEach(f => f.InvalidateColumn());
        }

        private bool MissesDataRow => IsLoadedWithoutData && ShowHeaderRow;

        /// <summary>
        /// Check that new rows do not move a row of the table or a value below the table out of the sheet. The new rows also must not
        /// be on cells of a different table or of the autofilter of the sheet.
        /// </summary>
        /// <param name="rows">The number of new rows. The check does nothing, if the number is not positive.</param>
        private void ThrowIfNoSpaceBelow(int rows)
        {
            if (rows <= 0)
                return;

            var area = Area;
            var firstLostRow = XLHelper.MaxRowNumber - rows + 1;
            if (area.BottomRow >= firstLostRow ||
                !Worksheet.Range(new Area(firstLostRow, area.LeftColumn, XLHelper.MaxRowNumber, area.RightColumn)).IsEmpty(XLCellsUsedOptions.AllContents))
                throw new InvalidOperationException($"The sheet has no space for {rows} new rows of the table '{Name}'.");

            ThrowIfNewRowsOverlap(area.BottomRow + 1, rows, area.LeftColumn, area.RightColumn);
        }

        /// <summary>
        /// Check that an insert of rows does not put this table on cells of a different table or autofilter. The insert also must not
        /// move only some cells of a different table.
        /// </summary>
        /// <param name="firstRow">The first new row.</param>
        /// <param name="rows">The number of new rows. All of them become rows of the table.</param>
        /// <param name="firstColumn">The first column of the insert.</param>
        /// <param name="lastColumn">The last column of the insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The insert puts a table on cells of a different table or autofilter, or it moves only some cells of a different table.
        /// </exception>
        internal void ThrowIfNewRowsOverlap(int firstRow, int rows, int firstColumn, int lastColumn)
        {
            var newArea = new Area(firstRow, firstColumn, firstRow + rows - 1, lastColumn);
            var insert = new XLCellShift(Worksheet, newArea, IsInsert: true, IsRowShift: true);
            TableOverlapCheck.ThrowIfShiftBreaksTables(Worksheet, [insert], this, Area.ExtendBelow(rows));
        }

        /// <summary>
        /// Gets the rows that the insert of the data writes, and their count. A transposed record is a column. The method
        /// reads each record one time, because a record can allow only one read. It reads all records before the table
        /// changes, because the read can throw.
        /// </summary>
        /// <param name="data">The records.</param>
        /// <param name="transpose">Is each record a column?</param>
        /// <param name="isAppend">Are the rows below the data rows of the table? If not, they replace the data rows.</param>
        /// <param name="propagateExtraColumns">Do the new rows get the values of the last data row in the columns without data?</param>
        /// <exception cref="ArgumentException">
        /// The sheet has no space for all columns of the data. Or the data gives two fields of a different table the same name.
        /// </exception>
        /// <exception cref="InvalidOperationException">The sheet has no space for all new rows.</exception>
        private (IEnumerable<IEnumerable<XLCellValue>> Rows, int PropCount, int RowCount) GetInsertedRows<T>(T[] data, bool transpose, bool isAppend, bool propagateExtraColumns)
        {
            using var reader = InsertDataReaderFactory.Instance.CreateReader((IEnumerable)data);
            var records = InsertedRows.Read(reader, transpose, data.Length);
            if (Area.LeftColumn + records.ColumnCount - 1 > XLHelper.MaxColumnNumber)
                throw new ArgumentException("Data would write out of the sheet.");

            // The check of the names needs the area of the new rows, so the rows must fit in the sheet.
            var replacedRows = isAppend ? 0 : DataRange?.RowCount() ?? 1;
            if (records.Rows.Count > 0)
                ThrowIfNoSpaceBelow(records.Rows.Count - replacedRows + (MissesDataRow ? 1 : 0));

            records.ThrowIfHeaderOfOtherTableRepeatsName(this, isAppend);

            // With this parameter, the new rows get the formulas of the last data row.
            var firstExtraColumn = Area.LeftColumn + Math.Max(records.ColumnCount, 1);
            if (propagateExtraColumns && records.Rows.Count > replacedRows && firstExtraColumn <= Area.RightColumn && DataRange is { } dataRange)
            {
                var lastRow = dataRange.RangeAddress.LastAddress.RowNumber;
                ThrowIfFormulaHasNoR1C1Text(new Area(lastRow, firstExtraColumn, lastRow, Area.RightColumn));
            }

            return (records.Rows, records.PropCount, records.Rows.Count);
        }

        /// <summary>
        /// Check that a copy of the cells can read all formulas. A cell can have a formula that the parser can't read. The check is
        /// before the first change, because the copy would stop in the middle. A copy does not read the formula of a data table.
        /// </summary>
        /// <exception cref="ParsingException">The parser can't read a formula.</exception>
        private void ThrowIfFormulaHasNoR1C1Text(Area area)
        {
            using var formulas = Worksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(area);
            while (formulas.MoveNext())
            {
                if (formulas.Current is { Type: not FormulaType.DataTable } formula)
                    _ = formula.GetFormulaR1C1(formulas.Point);
            }
        }

        /// <summary>
        /// The calculated column formulas of the columns without new data, for the new data rows. Create the object before the
        /// insert of the rows, because these rows have no formula. The insert also changes the references of the formulas.
        /// </summary>
        /// <remarks>
        /// The insert changes only a formula that the field has. So a field without a formula gets the formula of its cells until
        /// the dispose. The dispose also comes after an exception, because a later save would write the formula.
        /// </remarks>
        private sealed class NewRowFormulas : IDisposable
        {
            private readonly XLTable _table;
            private readonly List<XLTableField> _fields = [];
            private readonly List<XLTableField> _fieldsWithFormulaOfCells = [];

            /// <param name="table">The table before the change.</param>
            /// <param name="columnsWithData">The number of columns that get new data.</param>
            internal NewRowFormulas(XLTable table, int columnsWithData)
            {
                _table = table;
                foreach (var field in table._fieldNames.Values)
                {
                    if (field.Index < columnsWithData)
                        continue;

                    field.ReadCalculatedColumnFormula(isBeforeRemoval: false);
                    if (field.CalculatedColumnFormula is null)
                    {
                        field.CalculatedColumnFormula = XLCalculatedColumnFormula.CreateFromCells(field);
                        if (field.CalculatedColumnFormula is null)
                            continue;

                        _fieldsWithFormulaOfCells.Add(field);
                    }

                    _fields.Add(field);
                }
            }

            /// <summary>
            /// Write the formulas to the new data rows, as Excel does when a table gets new rows.
            /// </summary>
            /// <param name="previousLastDataRow">The new rows are below this row.</param>
            /// <param name="columnsWithData">The number of columns that have new data. One record can have more values than the others.</param>
            internal void WriteBelow(int previousLastDataRow, int columnsWithData)
            {
                var lastRow = _table.ShowTotalsRow ? _table.Area.BottomRow - 1 : _table.Area.BottomRow;
                foreach (var field in _fields)
                {
                    if (field.Index >= columnsWithData)
                        field.CalculatedColumnFormula?.WriteTo(previousLastDataRow + 1, lastRow);
                }
            }

            /// <summary>
            /// Write the formulas to the new data rows after a resize. The rows can have data of the user, and the resize can remove
            /// a field.
            /// </summary>
            internal void WriteToBlankCells(int firstRow, int lastRow)
            {
                foreach (var field in _fields)
                {
                    if (!_table.IsRemovedField(field))
                        field.CalculatedColumnFormula?.WriteTo(firstRow, lastRow, onlyBlankCells: true);
                }
            }

            public void Dispose()
            {
                foreach (var field in _fieldsWithFormulaOfCells)
                    field.CalculatedColumnFormula = null;
            }
        }

        private void PropagateExtraColumns(int numberOfNonExtraColumns, int previousLastDataRow)
        {
            var lastRow = ShowTotalsRow ? Area.BottomRow - 1 : Area.BottomRow;
            for (var i = numberOfNonExtraColumns; i < this.Fields.Count(); i++)
            {
                var field = this.Field(i);

                var cell = this.Worksheet.Cell(previousLastDataRow, field.Column.ColumnNumber());
                field.Column.Cells(c => c.Address.RowNumber > previousLastDataRow && c.Address.RowNumber <= lastRow)
                    .ForEach(c =>
                    {
                        if (cell.Formula is { Type: FormulaType.Normal })
                            ((XLCell)c).CopyFormulaFrom((XLCell)cell);
                        else if (cell.HasFormula)
                            ((XLCell)c).WriteFormulaR1C1(cell.FormulaR1C1);
                        else
                            ((XLCell)c).SetContent(cell.Value, setTableHeader: true, checkMergedRanges: true);
                    });
            }
        }

        /// <summary>
        /// Update headers fields and totals fields by data from the cells. Do not add a new fields or names.
        /// </summary>
        /// <param name="refreshArea">Area that contains cells with changed values that might affect header and totals fields.</param>
        internal void RefreshFieldsFromCells(Area refreshArea)
        {
            // An insert can move the table out of the sheet.
            if (!RangeAddress.IsValid)
                return;

            var tableArea = Area;
            if (ShowTotalsRow && !_isTotalsRowKept)
            {
                var totalsRow = tableArea.SliceFromBottom(1);
                var intersection = totalsRow.Intersect(refreshArea);
                if (intersection is not null)
                {
                    var totalsRowNumber = totalsRow.BottomRow;
                    var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
                    var hasNames = HasCurrentFieldNames || !ShowHeaderRow || HasUniqueHeaderNames();
                    for (var column = intersection.Value.LeftColumn; column <= intersection.Value.RightColumn; ++column)
                    {
                        // Two equal names are not valid, and the next write can correct them. Until then, the position gives the field.
                        var fieldIndex = column - totalsRow.LeftColumn;
                        var field = hasNames ? Field(fieldIndex) : _fieldNames.Values.FirstOrDefault(f => f.Index == fieldIndex);
                        if (field is null)
                            continue;

                        var value = valueSlice.GetCellValue(new Point(totalsRowNumber, column));

                        // Convert value to text, because Excel always converts values to text when replacing totals row.
                        field.SetTotalsRowLabelText(value.ToString(CultureInfo.CurrentCulture));
                    }
                }
            }

            if (ShowHeaderRow)
            {
                var headersRow = Area.SliceFromTop(1);
                var intersection = headersRow.Intersect(refreshArea);

                // Without unique names, the table has no fields to update. The next write can correct the header row.
                if (intersection is not null && (HasCurrentFieldNames || HasUniqueHeaderNames()))
                {
                    // Beside a header formula, the read of the fields below would put the old name in an empty cell.
                    if (!HasCurrentFieldNames && !HasHeldFieldNames)
                        ReadFieldNamesWithoutCellChange(ShownHeadersRow(false).Cells().Cast<XLCell>().ToList(), changedArea: refreshArea);

                    var headersRowNumber = headersRow.TopRow;
                    var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
                    var changedNames = new List<(XLTableField Field, string Name)>();
                    for (var column = intersection.Value.LeftColumn; column <= intersection.Value.RightColumn; ++column)
                    {
                        var fieldIndex = column - headersRow.LeftColumn;
                        var field = Field(fieldIndex);
                        var value = valueSlice.GetCellValue(new Point(headersRowNumber, column));

                        // Convert to text, because headers row of a table can be only
                        // string in OOXML and Excel converts it to string as well.
                        var name = value.ToString(CultureInfo.CurrentCulture);
                        if (field.LastReadName != name || !value.IsText)
                            changedNames.Add((field, name));
                    }

                    // The read of the fields above can change names and formulas.
                    var oldNames = GetNamesInFormulas();
                    RenameFieldsFromCells(changedNames);
                    RenameFieldsInFormulas(oldNames);
                }
            }
        }

        /// <summary>
        /// Uses the rich text of a cell as the label of its field, if the cell is in the totals row. The method does not write
        /// the cell, because the cell would lose the formats of the text.
        /// </summary>
        internal void SetTotalsRowLabelFromCell(Point point, string text)
        {
            if (!ShowTotalsRow || !RangeAddress.IsValid || !Area.SliceFromBottom(1).Contains(point))
                return;

            var fieldIndex = point.Column - Area.LeftColumn;
            var hasNames = HasCurrentFieldNames || !ShowHeaderRow || HasUniqueHeaderNames();
            var field = hasNames ? (XLTableField)Field(fieldIndex) : _fieldNames.Values.FirstOrDefault(f => f.Index == fieldIndex);
            field?.SetTotalsRowLabelFromCell(text);
        }

        /// <summary>
        /// Uses the new rich text of a cell as the name of its field, if the cell is in the header row. The method does not
        /// write the cell, because the cell would lose the formats of the text. Call it before the change of the cell.
        /// </summary>
        /// <returns>
        /// The text for the cell. It is different from the <paramref name="text"/> only for an empty text of a header cell,
        /// because the field must have a name.
        /// </returns>
        /// <exception cref="ArgumentException">A different field has the name.</exception>
        internal string SetFieldNameFromRichText(Point point, string text)
        {
            if (!IsHeaderRowIn(new Area(point)))
                return text;

            var fieldIndex = point.Column - Area.LeftColumn;
            if (!HasCurrentFieldNames)
            {
                var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
                var headerTexts = GetHeaderTexts(headerCells);
                if (!HasUniqueNames(headerCells))
                {
                    // The table has no names until a write corrects the header row.
                    headerTexts.RemoveAt(fieldIndex);
                    return text.Length > 0 ? text : GetUniqueName(CreateNameSet(headerTexts), fieldIndex + 1);
                }

                // The next read of the names gives the same name. The name of a formula result can be different from the text.
                if (text.Length > 0 && headerTexts[fieldIndex] == text && !IsCalculated(headerCells[fieldIndex]))
                    return text;

                // The table finds an existing field by the old name.
                ReadUniqueFieldNames();
            }

            var oldNames = GetNamesInFormulas();
            if (_fieldNames.TryGetValue(text, out var fieldWithName))
            {
                if (fieldWithName.Index != fieldIndex)
                    throw DuplicateFieldName(text);

                if (fieldWithName.LastReadName == text)
                    return text;
            }

            var field = _fieldNames.Values.First(f => f.Index == fieldIndex);
            RenameFieldsFromCells([(field, text)], changeCells: false);
            RenameFieldsInFormulas(oldNames);
            return field.LastReadName;
        }

        /// <summary>
        /// Renames the fields after a change of their header cells. The fields can swap their names.
        /// </summary>
        /// <param name="changedNames">The fields and the texts of their header cells.</param>
        /// <param name="changeCells">Write the names to the cells?</param>
        private void RenameFieldsFromCells(List<(XLTableField Field, string Name)> changedNames, bool changeCells = true)
        {
            foreach (var (field, _) in changedNames)
                _fieldNames.Remove(field.LastReadName);

            // A field must have a name, so a field without a text in its cell gets one. The other names are first.
            foreach (var (field, text) in changedNames.OrderBy(change => change.Name.Length == 0))
            {
                var name = text.Length > 0 ? text : GetUniqueName(_fieldNames.Keys, field.Index + 1);
                _fieldNames.Add(name, field);

                // The cell can have a value that is not a text, for example a number.
                if (changeCells)
                    ((XLCell)ShownHeadersRow(false).Cell(field.Index + 1)).SetContent(name, setTableHeader: false, checkMergedRanges: true);

                field.SetNameFromCell(name);
            }

            OnChanged();
        }

        #endregion Append and replace data
    }
}
