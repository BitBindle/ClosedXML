using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Dynamic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ClosedXML.Excel
{
    [DebuggerDisplay("{Name}")]
    internal class XLTable : XLRange, IXLTable
    {
        private string? _name;
        internal bool _showTotalsRow;
        internal HashSet<String>? _uniqueNames;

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
                if (HasCurrentFieldNames)
                    return _fieldNames;

                _lastRangeAddress = RangeAddress;

                RescanFieldNames();

                return _fieldNames;
            }
        }

        private Boolean HasCurrentFieldNames => _lastRangeAddress is { } lastRangeAddress && lastRangeAddress.Equals(RangeAddress);

        /// <summary>
        /// Area of the range, including headings and totals, if table has them.
        /// </summary>
        internal Area Area => Area.FromRangeAddress(RangeAddress);

        /// <summary>
        /// Is the position of a field in the header row different from <see cref="XLTableField.Index"/>?
        /// </summary>
        private bool _hasMovedFields;

        /// <summary>
        /// Read the header row before a write to its cells. Then the write changes the name of a field. After the write,
        /// a read cannot always find the field of a new name.
        /// </summary>
        internal void ReadFieldNamesBeforeWrite(Area writtenArea)
        {
            // Each write to a cell calls this method, so check the area first.
            if (!IsHeaderRowIn(writtenArea) || HasCurrentFieldNames)
                return;

            // The write can correct a header row with equal names. A read of such a header row throws.
            if (HasUniqueHeaderNames())
                _ = FieldNames;
        }

        /// <summary>
        /// Read the header row after a copy to its cells. After a change of the columns, a read cannot find the field of
        /// a new name.
        /// </summary>
        internal void ReadFieldNamesAfterCopy(Area writtenArea)
        {
            if (!IsHeaderRowIn(writtenArea))
                return;

            // A read puts a name in an empty cell and in a cell with a formula. Do not change the copied cells.
            if (ShownHeadersRow(false).Cells().Cast<XLCell>().Any(cell => cell.HasFormula || cell.CachedValue.IsBlank) || !HasUniqueHeaderNames())
                return;

            _lastRangeAddress = null;
            _ = FieldNames;
        }

        private Boolean IsHeaderRowIn(Area area)
        {
            return ShowHeaderRow && Area.SliceFromTop(1).Intersect(area) is not null;
        }

        private Boolean HasUniqueHeaderNames()
        {
            var names = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
            var position = 1;
            foreach (XLCell cell in ShownHeadersRow(false).Cells())
            {
                var name = cell.CachedValue.ToString(CultureInfo.CurrentCulture);
                if (!names.Add(name.Length > 0 ? name : GetUniqueName("Column", position, true)))
                    return false;

                position++;
            }

            return true;
        }

        /// <summary>
        /// Gets the fields that have a new text in their header cell. The key is the position of the field.
        /// </summary>
        private Dictionary<int, XLTableField> GetRenamedFields()
        {
            var renamedFields = new Dictionary<int, XLTableField>();
            if (_hasMovedFields)
                return renamedFields;

            var headerNames = ShownHeadersRow(false).Cells().Cast<XLCell>()
                .Select(cell => cell.CachedValue.ToString(CultureInfo.CurrentCulture))
                .ToHashSet(StringComparer.CurrentCultureIgnoreCase);
            foreach (var (name, field) in _fieldNames)
            {
                if (!headerNames.Contains(name))
                    renamedFields.TryAdd(field.Index, field);
            }

            return renamedFields;
        }

        private void RescanFieldNames()
        {
            if (ShowHeaderRow)
            {
                var renamedFields = GetRenamedFields();
                var oldFieldNames = _fieldNames;
                _fieldNames = CreateFieldNames();
                var headersRow = ShownHeadersRow(false);
                Int32 cellPos = 0;
                foreach (XLCell cell in headersRow.Cells())
                {
                    var cellValue = cell.CachedValue;
                    var name = cellValue.ToString(CultureInfo.CurrentCulture);

                    if (oldFieldNames.TryGetValue(name, out var tableField))// && tableField.Column.ColumnNumber() == cell.Address.ColumnNumber)
                    {
                        // The name can have a different case.
                        tableField.SetNameOfHeaderCell(name);
                        tableField.Index = cellPos;
                        _fieldNames.Add(name, tableField);
                        cellPos++;
                        continue;
                    }

                    // Be careful here. Fields names may actually be whitespace, but not empty
                    if (String.IsNullOrEmpty(name))
                    {
                        name = GetUniqueName("Column", cellPos + 1, true);
                    }
                    if (_fieldNames.ContainsKey(name))
                        throw new ArgumentException("The header row contains more than one field name '" + name + "'.");

                    // Some methods write a header cell and do not change the field.
                    if (renamedFields.TryGetValue(cellPos, out var renamedField))
                        renamedField.SetNameOfHeaderCell(name);
                    else
                        renamedField = new XLTableField(this, name) { Index = cellPos };

                    _fieldNames.Add(name, renamedField);
                    cellPos++;

                    // Field names are the source of the truth that is projected
                    // to the cells and field names can be only text. Fix the cell,
                    // so cell fulfills its job of being dependent on the field name.
                    if (!cellValue.Equals(name))
                    {
                        cell.SetValue(name, false, false);
                    }
                }

                _hasMovedFields = false;
            }
            else
            {
                Int32 colCount = ColumnCount();
                for (Int32 i = 1; i <= colCount; i++)
                {
                    if (_fieldNames.Values.All(f => f.Index != i - 1))
                    {
                        var name = "Column" + i;

                        _fieldNames.Add(name, new XLTableField(this, name) { Index = i - 1 });
                    }
                }
            }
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

            _fieldNames.Remove(oldName);
            _fieldNames.Add(newName, field);
        }

        internal String? RelId { get; set; }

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

        public override IXLAutoFilter SetAutoFilter()
        {
            return AutoFilter;
        }

        protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            Worksheet.RelocateTable(this, oldAddress, newAddress);

            // The table can block a spill in the new area and allow one in the old area.
            foreach (var address in new[] { oldAddress, newAddress })
            {
                if (address.IsValid)
                    Worksheet.InvalidateSpills(Excel.Area.FromRangeAddress(address));
            }

            // A delete and an insert can give the table its old address again, but not its old fields.
            _lastRangeAddress = null;

            // An insert or a delete of a column changes the positions of the fields.
            if (!oldAddress.IsValid || !newAddress.IsValid || oldAddress.ColumnSpan != newAddress.ColumnSpan)
                _hasMovedFields = true;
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
            set { _showAutoFilter = value; }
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

            _name = value;

            // Some totals row formula depend on the table name. Update them.
            if (_fieldNames.Any())
                this.Fields.ForEach(f => (f as XLTableField).UpdateTableFieldTotalsRowFormula());

            if (isInTables)
                Worksheet.Tables.Rename(oldname, this);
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
                if (value && !_showTotalsRow)
                    InsertRowsBelow(1);
                else if (!value && _showTotalsRow)
                    ShownTotalsRow().Delete();

                _showTotalsRow = value;

                // The totals row was the last row, so its delete removed the table.
                if (!RangeAddress.IsValid)
                    return;

                // Invalidate fields' columns
                this.Fields.ForEach(f => f.InvalidateColumn());

                if (_showTotalsRow)
                {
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

            var firstRow = range.Row(1);
            var headersRow = ShownHeadersRow(true);
            if (!firstRow.FirstCell().Address.Equals(headersRow.FirstCell().Address)
                || !firstRow.LastCell().Address.Equals(headersRow.LastCell().Address))
            {
                var uniqueNames = _uniqueNames ??= new HashSet<string>();
                uniqueNames.Clear();
                var co = 1;
                foreach (var c in firstRow.Cells())
                {
                    if (c.IsEmpty(XLCellsUsedOptions.Contents))
                        c.Value = GetUniqueName("Column", co, true);

                    var header = c.GetString();
                    uniqueNames.Add(header);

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
                // The delete moves the range object up. Keep the address that the caller gave.
                var newAddress = range.RangeAddress;
                ShownTotalsRow().RowBelow(totalsRowChanged + 1).InsertRowsAbove(1);
                ShownTotalsRow().AsRange().Delete(XLShiftDeletedCells.ShiftCellsUp);
                range = Worksheet.Range(
                    newAddress.FirstAddress.RowNumber,
                    newAddress.FirstAddress.ColumnNumber,
                    newAddress.LastAddress.RowNumber,
                    newAddress.LastAddress.ColumnNumber);
            }

            this.RangeAddress = (XLRangeAddress)range.RangeAddress;

            // The new range can have other columns, so a header without a field is a new field.
            _hasMovedFields = true;
            RescanFieldNames();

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
                        f.UpdateTableFieldTotalsRowFormula();
                        var fieldColumn = f.Index + 1;
                        var c = ShownTotalsRow().Cell(fieldColumn);
                        if (!String.IsNullOrWhiteSpace(f.TotalsRowLabel))
                        {
                            //Remove previous row's label
                            var oldTotalsCell = Worksheet.Cell(oldTotalsRowNumber, f.Column.ColumnNumber());
                            if (oldTotalsCell.Value.Equals(f.TotalsRowLabel))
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
                // An insert of one row below the new totals row. Then a delete of the old totals row.
                var left = RangeAddress.FirstAddress.ColumnNumber;
                var right = RangeAddress.LastAddress.ColumnNumber;
                check.Insert(true, totalsRowNumber + totalsRowChanged + 1, 1, left, right);
                check.Delete(true, new Area(totalsRowNumber, left, totalsRowNumber, right));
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
                String coString;
                String order;
                if (coPairTrimmed.Contains(' '))
                {
                    var pair = coPairTrimmed.Split(' ');
                    coString = pair[0];
                    order = pair[1];
                }
                else
                {
                    coString = coPairTrimmed;
                    order = sortOrder == XLSortOrder.Ascending ? "ASC" : "DESC";
                }

                if (!Int32.TryParse(coString, out Int32 co))
                    co = Field(coString).Index + 1;

                if (toSortBy.Length > 0)
                    toSortBy.Append(',');

                toSortBy.Append(co);
                toSortBy.Append(' ');
                toSortBy.Append(order);
            }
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

            if (RowCount() == 1)
                InsertRowsBelow(1);
        }

        public void InitializeAutoFilter()
        {
            ShowAutoFilter = true;
        }

        internal void OnAddedToTables()
        {
            var uniqueNames = new HashSet<string>();
            _uniqueNames = uniqueNames;
            Int32 co = 1;
            foreach (var c in Row(1).Cells().OfType<XLCell>())
            {
                // Be careful here. Fields names may actually be whitespace, but not empty
                if (c.IsEmpty(XLCellsUsedOptions.Contents))
                    c.SetValue(GetUniqueName("Column", co, true), false, false);
                uniqueNames.Add(c.GetString());
                co++;
            }
        }

        private static Dictionary<string, XLTableField> CreateFieldNames()
        {
            return new Dictionary<string, XLTableField>(StringComparer.CurrentCultureIgnoreCase);
        }

        private String GetUniqueName(String originalName, Int32 initialOffset, Boolean enforceOffset)
        {
            String name = String.Concat(originalName, enforceOffset ? initialOffset.ToInvariantString() : string.Empty);
            if (_uniqueNames is { } uniqueNames && uniqueNames.Contains(name))
            {
                Int32 i = initialOffset;
                name = originalName + i.ToInvariantString();
                while (uniqueNames.Contains(name))
                {
                    i++;
                    name = originalName + i.ToInvariantString();
                }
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

                if (_showHeaderRow)
                {
                    var headersRow = ShownHeadersRow(true);
                    var uniqueNames = new HashSet<string>();
                    _uniqueNames = uniqueNames;
                    Int32 co = 1;
                    foreach (IXLCell c in headersRow.Cells())
                    {
                        if (String.IsNullOrWhiteSpace(c.GetString()))
                            c.Value = GetUniqueName("Column", co, true);
                        uniqueNames.Add(c.GetString());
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
                    var asRange = Worksheet.Range(
                        RangeAddress.FirstAddress.RowNumber - 1,
                        RangeAddress.FirstAddress.ColumnNumber,
                        RangeAddress.LastAddress.RowNumber,
                        RangeAddress.LastAddress.ColumnNumber);
                    var firstRow = asRange.FirstRow();
                    IXLRangeRow rangeRow;
                    if (firstRow.IsEmpty(XLCellsUsedOptions.All))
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
                        var fAddress = RangeAddress.FirstAddress;
                        //var lAddress = RangeAddress.LastAddress;

                        rangeRow = firstRow.InsertRowsBelow(1, false).First();

                        RangeAddress = new XLRangeAddress(
                            fAddress,
                            RangeAddress.LastAddress);
                    }

                    Int32 co = 1;
                    foreach (var name in FieldNames.Values.Select(f => f.Name))
                    {
                        rangeRow.Cell(co).SetValue(name);
                        co++;
                    }
                }

                _showHeaderRow = value;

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

            return CopyTo(sheet);
        }

        internal IXLTable CopyTo(XLWorksheet targetSheet, bool copyData = true)
        {
            if (targetSheet == Worksheet)
                throw new InvalidOperationException("Cannot copy table to the worksheet it already belongs to.");

            var targetRange = targetSheet.Range(RangeAddress.WithoutWorksheet());

            // A table without used cells has nothing to copy. The copy of a sheet copies the cells
            // before the tables, so it does not copy the data.
            if (copyData)
                RangeUsed()?.CopyTo(targetRange);

            // The name belongs to an existing table. A name from a file can break a rule of Excel.
            var newTable = (XLTable)targetSheet.Table(targetRange, Name, addToTables: true, setAutofilter: true, checkExcelNameRules: false);

            newTable.RelId = null;
            newTable.EmphasizeFirstColumn = EmphasizeFirstColumn;
            newTable.EmphasizeLastColumn = EmphasizeLastColumn;
            newTable.ShowRowStripes = ShowRowStripes;
            newTable.ShowColumnStripes = ShowColumnStripes;
            newTable.ShowAutoFilter = ShowAutoFilter;
            newTable.Theme = Theme;
            newTable._showTotalsRow = ShowTotalsRow;

            Int32 fieldCount = ColumnCount();
            for (Int32 f = 0; f < fieldCount; f++)
            {
                var tableField = newTable.Field(f) as XLTableField;
                var tField = Field(f) as XLTableField;
                tableField.Index = tField.Index;
                tableField.Name = tField.Name;
                tableField.totalsRowLabel = tField.totalsRowLabel;
                tableField.totalsRowFunction = tField.totalsRowFunction;
            }
            return newTable;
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

            var numberOfNewRows = castedData.Length;

            var lastRowOfOldRange = DataRangeOrThrow().LastRow();
            lastRowOfOldRange.InsertRowsBelow(numberOfNewRows);
            this.Fields.ForEach(f => f.InvalidateColumn());

            var insertedRange = ((XLCell)lastRowOfOldRange.RowBelow().FirstCell()).InsertDataInternal(castedData, transpose);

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
            var castedData = data?.Cast<object>().ToArray() ?? Array.Empty<object>();
            if (!castedData.Any() || data is String)
                throw new InvalidOperationException("Cannot replace table data with empty enumerable.");

            var firstDataRowNumber = DataRangeOrThrow().FirstRow().RowNumber();
            var lastDataRowNumber = DataRangeOrThrow().LastRow().RowNumber();

            // Resize table
            var sizeDifference = castedData.Length - DataRangeOrThrow().RowCount();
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

            var replacedRange = ((XLCell)DataRangeOrThrow().FirstCell()).InsertDataInternal(castedData, transpose);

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

        private void PropagateExtraColumns(int numberOfNonExtraColumns, int previousLastDataRow)
        {
            for (var i = numberOfNonExtraColumns; i < this.Fields.Count(); i++)
            {
                var field = this.Field(i);

                var cell = this.Worksheet.Cell(previousLastDataRow, field.Column.ColumnNumber());
                field.Column.Cells(c => c.Address.RowNumber > previousLastDataRow)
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
                if (intersection is not null)
                {
                    var headersRowNumber = headersRow.TopRow;
                    var valueSlice = Worksheet.Internals.CellsCollection.ValueSlice;
                    var newNames = new Dictionary<XLTableField, String>();
                    for (var column = intersection.Value.LeftColumn; column <= intersection.Value.RightColumn; ++column)
                    {
                        var fieldIndex = column - headersRow.LeftColumn;
                        var field = Field(fieldIndex);
                        var value = valueSlice.GetCellValue(new Point(headersRowNumber, column));

                        // Convert to text, because headers row of a table can be only
                        // string in OOXML and Excel converts it to string as well.
                        var name = value.ToString(CultureInfo.CurrentCulture);
                        if (name.Length == 0)
                            name = GetUniqueName("Column", fieldIndex + 1, true);

                        if (field.Name != name)
                            newNames.Add(field, name);
                    }

                    if (newNames.Count > 0)
                        RenameFields(newNames);
                }
            }
        }

        /// <summary>
        /// Rename the fields in one step, because a new name of a field can be the old name of a different field.
        /// </summary>
        private void RenameFields(Dictionary<XLTableField, String> newNames)
        {
            var fieldNames = CreateFieldNames();
            foreach (var (oldName, field) in _fieldNames)
            {
                var name = newNames.GetValueOrDefault(field, oldName);
                if (!fieldNames.TryAdd(name, field))
                    throw new ArgumentException("The header row contains more than one field name '" + name + "'.");
            }

            _fieldNames = fieldNames;
            var headersRow = ShownHeadersRow(false);
            foreach (var (field, name) in newNames)
            {
                ((XLCell)headersRow.Cell(field.Index + 1)).SetValue(name, setTableHeader: false, checkMergedRanges: true);
                field.SetNameOfHeaderCell(name);
            }
        }

        #endregion Append and replace data
    }
}
