using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Dynamic;
using System.Globalization;
using System.Linq;
using System.Text;
using ClosedXML.Excel.Formatting;
using ClosedXML.Excel.InsertData;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    [DebuggerDisplay("{Name}")]
    internal class XLTable : XLRange, IXLTable
    {
        private string? _name;
        internal bool _showTotalsRow;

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

        private IXLRangeAddress? _lastRangeAddress;
        private Dictionary<String, XLTableField> _fieldNames = CreateFieldNames();

        internal Dictionary<String, XLTableField> FieldNames
        {
            get
            {
                if (_lastRangeAddress != null && _lastRangeAddress.Equals(RangeAddress))
                    return _fieldNames;

                RescanFieldNames();

                // If the scan throws, the next read scans the header row again.
                _lastRangeAddress = RangeAddress;

                return _fieldNames;
            }
        }

        /// <summary>
        /// Area of the range, including headings and totals, if table has them.
        /// </summary>
        internal Area Area => Area.FromRangeAddress(RangeAddress);

        private void RescanFieldNames()
        {
            if (ShowHeaderRow)
            {
                var oldFieldNames = _fieldNames;
                var newFieldNames = CreateFieldNames();
                var headerCells = ShownHeadersRow(false).Cells().Cast<XLCell>().ToList();
                var usedNames = CreateNameSet(headerCells.Select(c => c.CachedValue.ToString(CultureInfo.CurrentCulture)));
                Int32 cellPos = 0;
                foreach (var cell in headerCells)
                {
                    var cellValue = cell.CachedValue;
                    var name = cellValue.ToString(CultureInfo.CurrentCulture);

                    if (oldFieldNames.TryGetValue(name, out var tableField))// && tableField.Column.ColumnNumber() == cell.Address.ColumnNumber)
                    {
                        if (!newFieldNames.TryAdd(name, tableField))
                            throw DuplicateFieldName(name);

                        tableField.Index = cellPos;
                        cellPos++;
                        continue;
                    }

                    // Be careful here. Fields names may actually be whitespace, but not empty
                    if (String.IsNullOrEmpty(name))
                    {
                        name = GetUniqueName(usedNames, cellPos + 1);
                        usedNames.Add(name);
                    }
                    if (!newFieldNames.TryAdd(name, new XLTableField(this, name) { Index = cellPos++ }))
                        throw DuplicateFieldName(name);

                    // Field names are the source of the truth that is projected
                    // to the cells and field names can be only text. Fix the cell,
                    // so cell fulfills its job of being dependent on the field name.
                    if (!cellValue.Equals(name))
                    {
                        cell.SetValue(name, false, false);
                    }
                }

                _fieldNames = newFieldNames;
            }
            else
            {
                Int32 colCount = ColumnCount();

                // The delete of a column does not remove its field. A field outside the table must not block its name.
                foreach (var (name, field) in _fieldNames)
                {
                    if (field.Index >= colCount)
                        _fieldNames.Remove(name);
                }

                for (Int32 i = 1; i <= colCount; i++)
                {
                    if (_fieldNames.Values.All(f => f.Index != i - 1))
                    {
                        var name = GetUniqueName(_fieldNames.Keys, i);

                        _fieldNames.Add(name, new XLTableField(this, name) { Index = i - 1 });
                    }
                }
            }
        }

        /// <summary>
        /// Moves the fields of a table without a header row to their new columns. The sheet has no cells with the names, so
        /// the change of the columns is the only source for the new index. Call the method before the table gets its new area.
        /// </summary>
        internal void ShiftFieldsWithoutHeaderRow(XLCellShift shift)
        {
            if (ShowHeaderRow || shift.IsRowShift || shift.Sheet != Worksheet || !RangeAddress.IsValid)
                return;

            var area = Area;
            var isPartial = shift.Area.TopRow > area.TopRow || shift.Area.BottomRow < area.BottomRow;
            if (isPartial || shift.Apply(area) is not { } newArea)
                return;

            foreach (var (name, field) in FieldNames.ToList())
            {
                var column = area.LeftColumn + field.Index;
                if (shift.Apply(new Area(area.TopRow, column, area.BottomRow, column)) is { } newColumn)
                    field.Index = newColumn.LeftColumn - newArea.LeftColumn;
                else
                    _fieldNames.Remove(name);
            }
        }

        /// <summary>
        /// Keeps the fields of a table without a header row at their columns when the table gets new columns at its left
        /// side. Call the method before the table gets its new address.
        /// </summary>
        internal void ExpandFieldsWithoutHeaderRow(XLRangeAddress newAddress)
        {
            if (ShowHeaderRow || !RangeAddress.IsValid)
                return;

            var newColumns = RangeAddress.FirstAddress.ColumnNumber - newAddress.FirstAddress.ColumnNumber;
            foreach (var field in FieldNames.Values)
                field.Index += newColumns;
        }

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

        internal XLTableField AddField(string fieldName)
        {
            var field = new XLTableField(this, fieldName) { Index = _fieldNames.Count };
            _fieldNames.Add(fieldName, field);
            return field;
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
        }

        /// <summary>
        /// Throws when new values of the header cells give two fields the same name. The caller calls the method before
        /// it changes the cells.
        /// </summary>
        /// <param name="firstPoint">The cell that gets the first value.</param>
        /// <param name="values">The values for the cells from the <paramref name="firstPoint"/> to the right.</param>
        internal void ThrowIfHeaderValuesRepeatName(Point firstPoint, IReadOnlyList<XLCellValue> values)
        {
            var area = Area;
            if (!ShowHeaderRow || firstPoint.Row != area.TopRow || !HasUniqueHeaderNames())
                return;

            // Read the header row before the change of the cells. The table finds an existing field by the old name.
            var fieldNames = FieldNames;
            var firstIndex = firstPoint.Column - area.LeftColumn;
            var newNames = CreateNameSet(Array.Empty<string>());
            for (var i = Math.Max(0, -firstIndex); i < values.Count && firstIndex + i < area.Width; ++i)
            {
                // The table gives a unique name to a header without a text.
                var name = values[i].ToString(CultureInfo.CurrentCulture);

                // The cell does not keep the quote prefix.
                if (values[i].IsText && name.StartsWith('\''))
                    name = name.Substring(1);

                if (name.Length == 0)
                    continue;

                var isNameOfOtherField = fieldNames.TryGetValue(name, out var field) &&
                                         (field.Index < firstIndex || field.Index >= firstIndex + values.Count);
                if (isNameOfOtherField || !newNames.Add(name))
                    throw DuplicateFieldName(name);
            }
        }

        /// <summary>
        /// A new table can have two header cells with the same text. The table has no fields until a change of a cell
        /// corrects the header row.
        /// </summary>
        private bool HasUniqueHeaderNames()
        {
            if (_lastRangeAddress != null && _lastRangeAddress.Equals(RangeAddress))
                return true;

            var names = ShownHeadersRow(false).Cells()
                .Select(c => c.CachedValue.ToString(CultureInfo.CurrentCulture))
                .Where(name => name.Length > 0)
                .ToList();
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
        internal Boolean IsLoadedWithoutData { get; set; }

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

                // A delete of the totals row doesn't change ShowTotalsRow, so the table can have only one row.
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

        public override IXLAutoFilter SetAutoFilter()
        {
            return AutoFilter;
        }

        protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            if (IsLoadedWithoutData && newAddress.IsValid)
                IsLoadedWithoutData = DataRange is null;

            // Two changes can give the first address again. The fields are different then.
            _lastRangeAddress = null;

            Worksheet.RelocateTable(this, oldAddress, newAddress);
            OnFilteredRowsChanged();

            // The table can block a spill in the new area and allow one in the old area.
            foreach (var address in new[] { oldAddress, newAddress })
            {
                if (address.IsValid)
                    Worksheet.InvalidateSpills(Excel.Area.FromRangeAddress(address));
            }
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
            set { SetName(value, checkExcelRules: true); }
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

            if (checkExcelRules && !CheckExcelNameRules(value, out message))
                throw new ArgumentException(message, nameof(value));

            // A table from IXLRange.AsTable is not in the list. A rename must not add it.
            var isInTables = oldname.Length > 0 &&
                             Worksheet.Tables.TryGetTable(oldname, out var listedTable) &&
                             ReferenceEquals(listedTable, this);

            // Two sheets can have tables with the same name. A pivot table uses only the table that the lookup finds.
            var isPivotSource = isInTables &&
                                Worksheet.Workbook.TryGetTable(oldname, out var sourceTable) &&
                                ReferenceEquals(sourceTable, this);

            _name = value;

            // Some totals row formula depend on the table name. Update them.
            if (_fieldNames.Any())
                this.Fields.ForEach(f => (f as XLTableField).UpdateTableFieldTotalsRowFormula());

            if (isInTables)
                Worksheet.Tables.Rename(oldname, this);

            if (isPivotSource)
                Worksheet.Workbook.PivotCachesInternal.OnTableRenamed(oldname, value);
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

        private Boolean CheckExcelNameRules(String name, out String message)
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

            if (Worksheet.Workbook.HasDefinedName(name))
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
                if (value && isChanged)
                {
                    AddMissingDataRow(1);
                    InsertRowsBelow(1);
                }
                else if (isChanged)
                {
                    this.Fields.ForEach(f => f.KeepTotalsRowFormula());
                    ShownTotalsRow().Delete();
                }

                _showTotalsRow = value;

                // The totals row was the last row, so its delete removed the table.
                if (!RangeAddress.IsValid)
                    return;

                // Invalidate fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

                if (_showTotalsRow)
                {
                    if (isChanged)
                        this.Fields.ForEach(f => f.RestoreTotalsCell());

                    AutoFilter.Range = Worksheet.Range(
                        RangeAddress.FirstAddress.RowNumber, RangeAddress.FirstAddress.ColumnNumber,
                        RangeAddress.LastAddress.RowNumber - 1, RangeAddress.LastAddress.ColumnNumber);
                }
                else
                    AutoFilter.Range = Worksheet.Range(RangeAddress);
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
                Int32 columnCount = ColumnCount();
                for (int co = 0; co < columnCount; co++)
                    yield return Field(co);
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

            ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(Worksheet, Area.FromRangeAddress(range.RangeAddress));

            var totalsRowChanged = this.ShowTotalsRow ? range.LastRow().RowNumber() - ShownTotalsRow().RowNumber() : 0;
            var oldTotalsRowNumber = this.ShowTotalsRow ? ShownTotalsRow().RowNumber() : -1;

            // Check the insert and the delete of the totals row before the first change to the sheet.
            using var resumer = CheckResize(range, totalsRowChanged).Begin();

            var existingHeaders = this.FieldNames.Keys;
            var newHeaders = new HashSet<string>();

            // Force evaluation of f.Column field
            var tempArray = this.Fields.Select(f => f.Column).ToArray();

            if (totalsRowChanged != 0)
                Fields.ForEach(f => f.KeepTotalsRowFormula());

            var firstRow = range.Row(1);
            var headersRow = ShownHeadersRow(true);
            if (!firstRow.FirstCell().Address.Equals(headersRow.FirstCell().Address)
                || !firstRow.LastCell().Address.Equals(headersRow.LastCell().Address))
            {
                var headerCells = firstRow.Cells().Cast<XLCell>().ToList();
                var usedNames = CreateNameSet(headerCells.Select(c => c.GetString()));
                var co = 1;
                foreach (var c in headerCells)
                {
                    if (c.IsEmpty(XLCellsUsedOptions.Contents))
                        c.SetValue(GetUniqueName(usedNames, co), false, false);

                    var header = c.GetString();
                    usedNames.Add(header);

                    if (!existingHeaders.Contains(header))
                        newHeaders.Add(header);

                    co++;
                }
            }

            if (totalsRowChanged < 0)
            {
                var totalsRowNumber = ShownTotalsRow().RowNumber();
                range.Rows(r => r.RowNumber().Equals(totalsRowNumber + totalsRowChanged)).Single().InsertRowsAbove(1);
                range = Worksheet.Range(range.FirstCell(), range.LastCell().CellAbove());
                oldTotalsRowNumber++;
            }
            else if (totalsRowChanged > 0)
            {
                // The delete moves the range object up. Keep the address that the caller gave. The delete is before the insert,
                // so the insert does not move a cell out of the sheet.
                var newAddress = range.RangeAddress;
                var oldTotalsRow = ShownTotalsRow().AsRange().RangeAddress;
                var newTotalsRowNumber = oldTotalsRow.FirstAddress.RowNumber + totalsRowChanged;
                ShownTotalsRow().AsRange().Delete(XLShiftDeletedCells.ShiftCellsUp);
                Worksheet.Range(newTotalsRowNumber, oldTotalsRow.FirstAddress.ColumnNumber, newTotalsRowNumber, oldTotalsRow.LastAddress.ColumnNumber)
                    .InsertRowsAbove(1);
                range = Worksheet.Range(
                    newAddress.FirstAddress.RowNumber,
                    newAddress.FirstAddress.ColumnNumber,
                    newAddress.LastAddress.RowNumber,
                    newAddress.LastAddress.ColumnNumber);
            }

            this.RangeAddress = (XLRangeAddress)range.RangeAddress;
            RescanFieldNames();
            this.Fields.ForEach(f => f.InvalidateColumn());

            if (this.ShowTotalsRow)
            {
                foreach (var f in this._fieldNames.Values)
                {
                    var fieldColumn = f.Index + 1;
                    var c = ShownTotalsRow().Cell(fieldColumn);
                    if (!c.IsEmpty() && newHeaders.Contains(f.Name))
                    {
                        f.TotalsRowLabel = c.GetFormattedString();
                    }
                }

                if (totalsRowChanged != 0)
                {
                    foreach (var f in this._fieldNames.Values.Cast<XLTableField>())
                    {
                        f.RestoreTotalsRowFormula();
                        var fieldColumn = f.Index + 1;
                        var c = ShownTotalsRow().Cell(fieldColumn);
                        if (totalsRowChanged < 0 && f.TotalsRowLabelText is { } labelText)
                        {
                            // Remove the label of the old totals row. With more rows, the table already deleted that row.
                            var oldTotalsCell = Worksheet.Cell(oldTotalsRowNumber, f.Column.ColumnNumber());
                            if (oldTotalsCell.Value.Equals(labelText))
                                oldTotalsCell.Value = Blank.Value;
                        }

                        if (!string.IsNullOrEmpty(f.TotalsRowLabel))
                            c.SetValue(f.TotalsRowLabel);
                    }
                }
            }

            return this;
        }

        private ArrayFormulaShiftCheck.OperationCheck CheckResize(IXLRange range, int totalsRowChanged)
        {
            // A check without steps does not read the formulas of the sheet.
            var check = ArrayFormulaShiftCheck.CheckOperation(Worksheet);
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
            var toSortBy = new StringBuilder();
            foreach (string coPairTrimmed in columnsToSortBy.Split(',').Select(coPair => coPair.Trim()))
            {
                var coString = coPairTrimmed;
                var order = sortOrder == XLSortOrder.Ascending ? "ASC" : "DESC";

                // A field name can have spaces and can end with the text of an order.
                if (!FieldNames.ContainsKey(coString))
                {
                    var lastSpace = coString.LastIndexOf(' ');
                    var lastWord = coString.Substring(lastSpace + 1).ToUpperInvariant();
                    if (lastSpace >= 0 && lastWord is "ASC" or "DESC")
                    {
                        coString = coString.Substring(0, lastSpace).TrimEnd();
                        order = lastWord;
                    }
                }

                if (!Int32.TryParse(coString, out Int32 co))
                    co = Field(coString).Index + 1;

                if (toSortBy.Length > 0)
                    toSortBy.Append(',');

                toSortBy.Append(co);
                toSortBy.Append(' ');
                toSortBy.Append(order);
            }

            // The table of the file has no data rows to sort.
            if (IsLoadedWithoutData)
                return this;

            return DataRangeOrThrow().Sort(toSortBy.ToString(), sortOrder, matchCase, ignoreBlanks);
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
            _lastRangeAddress = null;
            if (hasHeaderRow && _showHeaderRow)
                return;

            _showHeaderRow = hasHeaderRow;
            _fieldNames = CreateFieldNames();
        }

        internal void OnAddedToTables()
        {
            if (!_showHeaderRow)
                return;

            var headerCells = Row(1).Cells().OfType<XLCell>().ToList();
            var usedNames = CreateNameSet(headerCells.Select(c => c.GetString()));
            Int32 co = 1;
            foreach (var c in headerCells)
            {
                // Be careful here. Fields names may actually be whitespace, but not empty
                if (c.IsEmpty(XLCellsUsedOptions.Contents))
                {
                    var name = GetUniqueName(usedNames, co);
                    c.SetValue(name, false, false);
                    usedNames.Add(name);
                }

                co++;
            }
        }

        private static Dictionary<string, XLTableField> CreateFieldNames()
        {
            return new Dictionary<string, XLTableField>(StringComparer.CurrentCultureIgnoreCase);
        }

        /// <summary>
        /// Gets a name for a field that has no text in its header cell.
        /// </summary>
        /// <param name="usedNames">The names of the other fields. The collection ignores the case of a name.</param>
        /// <param name="position">The position of the field in the table, from 1. It is the first number for the name.</param>
        private static String GetUniqueName(ICollection<string> usedNames, Int32 position)
        {
            var name = "Column" + position.ToInvariantString();
            while (usedNames.Contains(name))
            {
                position++;
                name = "Column" + position.ToInvariantString();
            }

            return name;
        }

        public Int32 GetFieldIndex(String name)
        {
            if (FieldNames.TryGetValue(name, out var tableField))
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
                if (_showHeaderRow)
                {
                    AddMissingDataRow(0);
                    if (RowCount() == 1)
                        throw new InvalidOperationException("The table has only a header row, so the header row can't be hidden.");

                    var headersRow = ShownHeadersRow(true);
                    var headerCells = headersRow.Cells().ToList();
                    var usedNames = CreateNameSet(headerCells.Select(c => c.GetString()));
                    Int32 co = 1;
                    foreach (var c in headerCells)
                    {
                        if (String.IsNullOrWhiteSpace(c.GetString()))
                        {
                            var name = GetUniqueName(usedNames, co);
                            c.Value = name;
                            usedNames.Add(name);
                        }

                        co++;
                    }

                    headersRow.Clear();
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
                    if (!isInFirstRow && firstRow.IsEmpty(XLCellsUsedOptions.All))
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
                        rangeRow.Cell(f.Index + 1).SetValue(f.Name);
                }

                _showHeaderRow = value;
                IsLoadedWithoutData = isLoadedWithoutData && DataRange is null;
                OnFilteredRowsChanged();

                // Invalidate fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());
            }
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
                new XLAddress(Worksheet, RangeAddress.LastAddress.RowNumber + rows,
                                         RangeAddress.LastAddress.ColumnNumber,
                                         RangeAddress.LastAddress.FixedRow,
                                         RangeAddress.LastAddress.FixedColumn));
        }

        public override XLRangeColumn Column(int columnNumber)
        {
            var column = base.Column(columnNumber);
            column.Table = this;
            return column;
        }

        public override XLRangeColumn Column(string columnName)
        {
            var column = base.Column(columnName);
            column.Table = this;
            return column;
        }

        public override IXLRangeColumns Columns(int firstColumn, int lastColumn)
        {
            var columns = base.Columns(firstColumn, lastColumn);
            columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return columns;
        }

        public override IXLRangeColumns Columns(Func<IXLRangeColumn, bool>? predicate = null)
        {
            var columns = base.Columns(predicate);
            columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return columns;
        }

        public override IXLRangeColumns Columns(string columns)
        {
            var cols = base.Columns(columns);
            cols.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return cols;
        }

        public override IXLRangeColumns Columns(string firstColumn, string lastColumn)
        {
            var columns = base.Columns(firstColumn, lastColumn);
            columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return columns;
        }

        internal override XLRangeColumns ColumnsUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, bool>? predicate = null)
        {
            var columns = base.ColumnsUsed(options, predicate);
            columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return columns;
        }

        internal override XLRangeColumns ColumnsUsed(Func<IXLRangeColumn, bool>? predicate = null)
        {
            var columns = base.ColumnsUsed(predicate);
            columns.Cast<XLRangeColumn>().ForEach(column => column.Table = this);
            return columns;
        }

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

            foreach (var row in dataRange.Rows())
            {
                var expando = new ExpandoObject();
                foreach (var f in this.Fields)
                {
                    var value = row.Cell(f.Index + 1).Value;
                    // ExpandoObject supports IDictionary so we can extend it like this
                    IDictionary<string, object?> expandoDict = expando;
                    expandoDict[f.Name] = value;
                }

                yield return expando;
            }
        }

        public DataTable AsNativeDataTable()
        {
            var table = new DataTable(this.Name);

            foreach (var f in Fields.Cast<XLTableField>())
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

                table.Columns.Add(f.Name, type);
            }

            // A table without data rows gives a data table without rows.
            if (DataRange is not { } dataRange)
                return table;

            foreach (var row in dataRange.Rows())
            {
                var dr = table.NewRow();

                foreach (var f in this.Fields)
                {
                    dr[f.Name] = row.Cell(f.Index + 1).Value.ToObject();
                }

                table.Rows.Add(dr);
            }

            return table;
        }

        public IXLTable CopyTo(IXLWorksheet targetSheet)
        {
            // The copy of a worksheet does not do this check, because its target is a new sheet.
            var sheet = (XLWorksheet)targetSheet;
            if (sheet != Worksheet)
                ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(sheet, Area);

            return CopyTo(sheet, copyData: true);
        }

        /// <summary>
        /// The custom formulas of a hidden totals row. The sheet does not have these formulas.
        /// </summary>
        internal IEnumerable<XLHiddenTotalsRowFormula> HiddenTotalsRowFormulas => _fieldNames.Values.Select(f => f.HiddenTotalsRowFormula).OfType<XLHiddenTotalsRowFormula>();

        /// <summary>
        /// Copy the table to the same cells of a different sheet.
        /// </summary>
        /// <param name="targetSheet">The sheet of the copy.</param>
        /// <param name="copyData">
        /// If false, the sheet already has the cells of the table and the visibility of its rows. Then the method also
        /// copies the conditions of the filter.
        /// </param>
        /// <param name="name">The name of the copy. The copy keeps the name of the table when it is <c>null</c>.</param>
        internal XLTable CopyTo(XLWorksheet targetSheet, bool copyData, string? name = null)
        {
            if (targetSheet == Worksheet)
                throw new InvalidOperationException("Cannot copy table to the worksheet it already belongs to.");

            var targetRange = targetSheet.Range(RangeAddress.WithoutWorksheet());

            // Copy all cells of the table, because its first row and its first column can be blank. The copy of a
            // sheet copies the cells before the tables, so it does not copy the data.
            if (copyData)
                CopyTo((IXLRangeBase)targetRange);

            // The name belongs to an existing table. A name from a file can break a rule of Excel.
            var newTable = (XLTable)targetSheet.Table(targetRange, name ?? Name, addToTables: true, setAutofilter: true, checkExcelNameRules: false, hasHeaderRow: ShowHeaderRow, keepArea: true);

            newTable.RelId = null;
            newTable.EmphasizeFirstColumn = EmphasizeFirstColumn;
            newTable.EmphasizeLastColumn = EmphasizeLastColumn;
            newTable.ShowRowStripes = ShowRowStripes;
            newTable.ShowColumnStripes = ShowColumnStripes;
            newTable._showAutoFilter = _showAutoFilter;
            newTable.Theme = Theme;
            newTable._showTotalsRow = ShowTotalsRow;
            newTable.IsLoadedWithoutData = IsLoadedWithoutData;

            // The cells do not have the names of a table without a header row.
            if (!ShowHeaderRow)
            {
                foreach (var field in Fields.ToList())
                    newTable.AddField(field.Name);
            }

            Int32 fieldCount = ColumnCount();
            for (Int32 f = 0; f < fieldCount; f++)
            {
                var tableField = newTable.Field(f) as XLTableField;
                var tField = Field(f) as XLTableField;
                tableField.Index = tField.Index;

                // A field of a file can have an empty name. The property does not accept it.
                if (tField.Name.Length > 0)
                    tableField.Name = tField.Name;

                tableField.CopyTotalsRowFrom(tField);
                tableField.HeaderFormatValue = GetTargetFormat(tField.HeaderFormatValue);
                tableField.DataFormatValue = GetTargetFormat(tField.DataFormatValue);
                tableField.TotalFormatValue = GetTargetFormat(tField.TotalFormatValue);
            }

            if (!copyData)
                newTable.AutoFilter.CopyConditionsFrom(AutoFilter);

            return newTable;

            // The target can be in a different workbook, and each workbook must register its formats.
            XLDxfValue? GetTargetFormat(XLDxfValue? format)
            {
                return format is null ? null : targetSheet.Workbook.Styles.RegisterDxFormat(format);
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

            var (rows, propCount, numberOfNewRows) = GetInsertedRows(castedData, transpose);
            if (numberOfNewRows == 0)
                return null;

            AddMissingDataRow(numberOfNewRows);
            var lastRowOfOldRange = DataRangeOrThrow().LastRow();
            lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
            this.Fields.ForEach(f => f.InvalidateColumn());

            var insertedRange = Worksheet.InsertData(((XLCell)lastRowOfOldRange.RowBelow().FirstCell()).Point, rows, propCount);

            PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());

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

            var numberOfNewRows = materializedData.Length;

            if (numberOfNewRows == 0)
                return null;

            AddMissingDataRow(numberOfNewRows);
            var lastRowOfOldRange = DataRangeOrThrow().LastRow();
            lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
            this.Fields.ForEach(f => f.InvalidateColumn());

            var insertedRange = ((XLCell)lastRowOfOldRange.RowBelow().FirstCell()).InsertDataInternal(materializedData, transpose: false);

            PropagateExtraColumns(insertedRange.ColumnCount(), lastRowOfOldRange.RowNumber());

            return insertedRange;
        }

        public IXLRange ReplaceData(IEnumerable data, Boolean propagateExtraColumns = false)
        {
            return ReplaceData(data, transpose: false, propagateExtraColumns: propagateExtraColumns);
        }

        public IXLRange ReplaceData(IEnumerable data, bool transpose, Boolean propagateExtraColumns = false)
        {
            var castedData = data is null or String ? Array.Empty<object>() : data.Cast<object>().ToArray();
            var (rows, propCount, numberOfNewRows) = GetInsertedRows(castedData, transpose);
            if (numberOfNewRows == 0)
                throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

            AddMissingDataRow(numberOfNewRows - (DataRange?.RowCount() ?? 1));
            var firstDataRowNumber = DataRangeOrThrow().FirstRow().RowNumber();
            var lastDataRowNumber = DataRangeOrThrow().LastRow().RowNumber();

            // Resize table
            var sizeDifference = numberOfNewRows - DataRangeOrThrow().RowCount();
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

            if (sizeDifference != 0)
                // Invalidate table fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

            var replacedRange = Worksheet.InsertData(((XLCell)DataRangeOrThrow().FirstCell()).Point, rows, propCount);

            if (propagateExtraColumns)
                PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);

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

            AddMissingDataRow(materializedData.Length - (DataRange?.RowCount() ?? 1));
            var firstDataRowNumber = DataRangeOrThrow().FirstRow().RowNumber();
            var lastDataRowNumber = DataRangeOrThrow().LastRow().RowNumber();

            // Resize table
            var sizeDifference = materializedData.Length - DataRangeOrThrow().RowCount();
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

            if (sizeDifference != 0)
                // Invalidate table fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

            var replacedRange = ((XLCell)DataRangeOrThrow().FirstCell()).InsertDataInternal(materializedData, transpose: false);

            if (propagateExtraColumns)
                PropagateExtraColumns(replacedRange.ColumnCount(), lastDataRowNumber);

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
            var isMissing = IsLoadedWithoutData && ShowHeaderRow;
            ThrowIfNoSpaceBelow(isMissing ? otherNewRows + 1 : otherNewRows);
            if (!isMissing)
                return;

            // The insert above a totals row expands the table.
            Worksheet.Range(Area.SliceFromTop(1)).InsertRowsBelow(1);
            if (!ShowTotalsRow)
                ExpandTableRows(1);

            Fields.ForEach(f => f.InvalidateColumn());
        }

        /// <summary>
        /// Check that new rows do not move a row of the table or a value below the table out of the sheet.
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
        }

        /// <summary>
        /// Gets the rows that the insert of the data writes, and their count. A transposed record is a column. A
        /// record can allow only one read, so the insert uses the rows that gave the count.
        /// </summary>
        private static (IEnumerable<IEnumerable<XLCellValue>> Rows, int PropCount, int RowCount) GetInsertedRows(object[] data, bool transpose)
        {
            var reader = InsertDataReaderFactory.Instance.CreateReader(data);
            var (rows, propCount) = XLWorksheet.GetInsertedRows(reader, addHeadings: false, transpose);
            return (rows, propCount, transpose ? rows.Count() : data.Length);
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
                        if (cell.HasDynamicFormula)
                            ((XLCell)c).CopyFormulaFrom((XLCell)cell);
                        else if (cell.HasFormula)
                            c.FormulaR1C1 = cell.FormulaR1C1;
                        else
                            c.Value = cell.Value;
                    });
            }
        }

        /// <summary>
        /// Update headers fields and totals fields by data from the cells. Do not add a new fields or names.
        /// </summary>
        /// <param name="refreshArea">Area that contains cells with changed values that might affect header and totals fields.</param>
        internal void RefreshFieldsFromCells(Area refreshArea)
        {
            var tableArea = Area;
            if (ShowTotalsRow)
            {
                var totalsRow = tableArea.SliceFromBottom(1);
                var intersection = totalsRow.Intersect(refreshArea);
                if (intersection is not null)
                {
                    var totalsRowNumber = totalsRow.BottomRow;
                    var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
                    for (var column = intersection.Value.LeftColumn; column <= intersection.Value.RightColumn; ++column)
                    {
                        var fieldIndex = column - totalsRow.LeftColumn;
                        var field = Field(fieldIndex);
                        var value = valueSlice.GetCellValue(new Point(totalsRowNumber, column));

                        // Convert value to text, because Excel always converts values to text when replacing totals row.
                        field.TotalsRowLabel = value.ToString(CultureInfo.CurrentCulture);
                    }
                }
            }

            if (ShowHeaderRow)
            {
                var headersRow = Area.SliceFromTop(1);
                var intersection = headersRow.Intersect(refreshArea);

                // Without unique names, the table has no fields to update. The next write can correct the header row.
                if (intersection is not null && HasUniqueHeaderNames())
                {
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
                        if (field.Name != name || !value.IsText)
                            changedNames.Add((field, name));
                    }

                    RenameFieldsFromCells(changedNames);
                }
            }
        }

        /// <summary>
        /// Renames the fields after a change of their header cells. The fields can swap their names.
        /// </summary>
        private void RenameFieldsFromCells(List<(XLTableField Field, string Name)> changedNames)
        {
            foreach (var (field, _) in changedNames)
                _fieldNames.Remove(field.Name);

            // A field must have a name, so a field without a text in its cell gets one. The other names are first.
            foreach (var (field, text) in changedNames.OrderBy(change => change.Name.Length == 0))
            {
                var name = text.Length > 0 ? text : GetUniqueName(_fieldNames.Keys, field.Index + 1);
                _fieldNames.Add(name, field);

                // The cell can have a value that is not a text, for example a number.
                ((XLCell)ShownHeadersRow(false).Cell(field.Index + 1)).SetValue(name, setTableHeader: false, checkMergedRanges: true);
                field.SetNameFromCell(name);
            }
        }

        #endregion Append and replace data
    }
}
