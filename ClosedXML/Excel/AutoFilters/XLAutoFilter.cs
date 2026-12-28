// Keep this file CodeMaid organised and cleaned
using System;
using System.Linq;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    using System.Collections.Generic;

    internal class XLAutoFilter : IXLAutoFilter
    {
        /// <summary>
        /// Key is column number.
        /// </summary>
        private readonly Dictionary<Int32, XLFilterColumn> _columns = new();

        private Boolean _isEnabled;

        internal IReadOnlyDictionary<Int32, XLFilterColumn> Columns => _columns;

        /// <summary>
        /// Does a column have a condition that can hide a row?
        /// </summary>
        internal bool HasCondition => _columns.Values.Any(static column => column.FilterType != XLFilterType.None);

        #region IXLAutoFilter Members

        public IEnumerable<IXLRangeRow> HiddenRows
        {
            get
            {
                var range = RequiredRange;
                var area = Area.FromRangeAddress(range.RangeAddress);
                return GetHiddenRows(area.TopRow, area.BottomRow)
                    .Select(static row => row.RowNumber())
                    .Order()
                    .Select(rowNumber => range.Row(rowNumber - area.TopRow + 1))
                    .ToList();
            }
        }

        public Boolean IsEnabled
        {
            get => _isEnabled;
            set
            {
                if (_isEnabled == value)
                    return;

                // The sheet can have a new table at the range of its disabled filter.
                if (value && Range is { RangeAddress.IsValid: true, Worksheet: XLWorksheet sheet } && sheet.AutoFilter == this)
                    sheet.CheckRangeNotOverlappingTables(Range);

                _isEnabled = value;
                OnFilterChanged();
            }
        }

        public IXLRange? Range { get; set; }

        public Int32 SortColumn { get; set; }

        public Boolean Sorted { get; set; }

        public XLSortOrder SortOrder { get; set; }

        /// <summary>
        /// The sort state of the file. A sort of the cells removes it.
        /// </summary>
        internal XLSortState? SortState { get; private set; }

        /// <summary>
        /// The extension list of the file. ClosedXML does not know its content, so a change of a condition removes it.
        /// </summary>
        internal XLLoadedElement? Extensions { get; set; }

        /// <summary>
        /// The formats of the elements from the file that the save writes again.
        /// </summary>
        internal IEnumerable<XLDxfValue> Formats
        {
            get
            {
                return _columns.Values
                    .SelectMany(static column => new[] { column.OtherFilter, column.Extensions })
                    .Append(Extensions)
                    .SelectMany(static element => element?.Formats ?? [])
                    .Concat(SortState?.Formats ?? []);
            }
        }

        public IEnumerable<IXLRangeRow> VisibleRows
        {
            get
            {
                var range = RequiredRange;
                var area = Area.FromRangeAddress(range.RangeAddress);
                var rowCount = GetLastFilteredRow(area) - area.TopRow + 1;
                return Enumerable.Range(1, rowCount)
                    .Where(row => !IsHidden(row + area.TopRow - 1))
                    .Select(row => range.Row(row))
                    .ToList();
            }
        }

        /// <summary>
        /// The <see cref="Range"/> of the autofilter. The autofilter must have a range.
        /// </summary>
        internal IXLRange RequiredRange => Range ?? throw new InvalidOperationException("The autofilter has no range.");

        IXLAutoFilter IXLAutoFilter.Clear() => Clear();

        IXLFilterColumn IXLAutoFilter.Column(String columnLetter) => Column(columnLetter);

        IXLFilterColumn IXLAutoFilter.Column(Int32 columnNumber) => Column(columnNumber);

        IXLAutoFilter IXLAutoFilter.Sort(Int32 columnToSortBy, XLSortOrder sortOrder, Boolean matchCase, Boolean ignoreBlanks)
        {
            return Sort(columnToSortBy, sortOrder, matchCase, ignoreBlanks);
        }

        public IXLAutoFilter Reapply()
        {
            // A disabled autofilter has no range to filter.
            if (!IsEnabled)
                return this;

            CalculateFormulasOfConditions();
            foreach (var filterColumn in _columns.Values)
                filterColumn.Refresh();

            // The calculation or a condition can throw. So check all rows before the first change of a row.
            var area = Area.FromRangeAddress(RequiredRange.RangeAddress);
            var lastRow = GetLastFilteredRow(area);
            var rowsToHide = new List<Int32>();
            for (var row = area.TopRow + 1; row <= lastRow; ++row)
            {
                if (!MatchesConditions(_columns, area, row))
                    rowsToHide.Add(row);
            }

            // The filter can't know who hid a row, so this also shows a row below the filtered rows. Only a row that the filter
            // hides needs a row object.
            foreach (var row in GetHiddenRows(area.TopRow + 1, area.BottomRow))
                row.Unhide();

            foreach (var row in rowsToHide)
                Sheet.Row(row).Hide();

            OnHiddenRowsChanged();
            return this;
        }

        #endregion IXLAutoFilter Members

        private XLWorksheet Sheet => (XLWorksheet)RequiredRange.Worksheet;

        private bool MatchesConditions(IEnumerable<KeyValuePair<Int32, XLFilterColumn>> columns, Area area, int row)
        {
            foreach (var (columnIndex, column) in columns)
            {
                if (!column.Check(Sheet.Cell(row, area.LeftColumn + columnIndex - 1)))
                    return false;
            }

            return true;
        }

        /// <summary>
        /// Get the last row that the filter checks. A range that ends at the last row of the sheet, for example a full column, has
        /// no end of its own. So its data ends at the last row of the sheet with a value or a formula. The filter doesn't hide the
        /// blank rows below. A range with a different end can have blank data rows at its end.
        /// </summary>
        /// <param name="area">The area of the filter.</param>
        /// <returns>The row number, at least the number of the header row.</returns>
        private int GetLastFilteredRow(Area area)
        {
            return area.BottomRow < XLHelper.MaxRowNumber
                ? area.BottomRow
                : Math.Max(Sheet.Internals.CellsCollection.GetLastRowWithContent(), area.TopRow);
        }

        private bool IsHidden(int rowNumber)
        {
            return Sheet.Internals.RowsCollection.TryGetValue(rowNumber, out var row) && row.IsHidden;
        }

        /// <summary>
        /// Get the hidden rows without an order. A row without a row object is not hidden.
        /// </summary>
        private IEnumerable<XLRow> GetHiddenRows(int firstRow, int lastRow)
        {
            return Sheet.Internals.RowsCollection.Values
                .Where(row => row.IsHidden && row.RowNumber() >= firstRow && row.RowNumber() <= lastRow);
        }

        private void CalculateFormulasOfConditions()
        {
            CalculateFormulas(_columns.Values.Where(static column => column.HasFilters));
        }

        /// <summary>
        /// Calculate the changed formulas, if a cell of the columns needs it. The filters read the stored values. A formula with
        /// <c>SUBTOTAL</c> gets the result for the rows that are visible before the filter changes them. A changed dynamic array
        /// formula of the sheet also starts the calculation.
        /// </summary>
        internal void CalculateFormulas(IEnumerable<XLFilterColumn> columns)
        {
            var range = (XLRangeBase)RequiredRange;
            var area = Area.FromRangeAddress(range.RangeAddress);
            if (area.Height < 2)
                return;

            var columnAreas = columns.Select(column => column.GetDataArea(area)).ToList();
            if (columnAreas.Count == 0)
                return;

            // The spill range of a dynamic array formula in a different column can fill a cell without a formula. Only the first
            // cell of a data table has a formula.
            CalculateSpills(range.Worksheet);
            range.CalculateFormulasIn(columnAreas);
        }

        private static void CalculateSpills(XLWorksheet sheet)
        {
            var formulas = sheet.Internals.CellsCollection.FormulaSlice;
            if (formulas.Spills.Count > 0 || formulas.GetDataTables().Count > 0)
                sheet.Workbook.CalcEngine.CalculateSpills(sheet.Workbook);
        }

        /// <summary>
        /// Tell the calculation engine about a change of the range or of the state. A filter without a condition hides no row.
        /// </summary>
        private void OnFilterChanged()
        {
            if (HasCondition)
                OnHiddenRowsChanged();
        }

        /// <summary>
        /// Tell the calculation engine about a change of the rows that the filter hides. A filter without a range hides no row.
        /// </summary>
        internal void OnHiddenRowsChanged()
        {
            if (Range is { } range)
                ((XLWorkbook)range.Worksheet.Workbook).CalcEngine.OnFilterChanged();
        }

        internal XLFilterColumn Column(String columnLetter)
        {
            var columnNumber = XLHelper.GetColumnNumberFromLetter(columnLetter);
            if (columnNumber < 1 || columnNumber > XLHelper.MaxColumnNumber)
                throw new ArgumentOutOfRangeException(nameof(columnLetter), "Column '" + columnLetter + "' is outside the allowed column range.");

            return Column(columnNumber);
        }

        internal XLFilterColumn Column(Int32 columnNumber)
        {
            if (columnNumber < 1 || columnNumber > XLHelper.MaxColumnNumber)
                throw new ArgumentOutOfRangeException(nameof(columnNumber), "Column " + columnNumber + " is outside the allowed column range.");

            if (!_columns.TryGetValue(columnNumber, out var filterColumn))
            {
                filterColumn = new XLFilterColumn(this, columnNumber);
                _columns.Add(columnNumber, filterColumn);
            }

            return filterColumn;
        }

        /// <summary>
        /// Copy the conditions and the sort of a different autofilter. The method does not change the range and the
        /// visibility of rows.
        /// </summary>
        internal void CopyConditionsFrom(XLAutoFilter other)
        {
            var styles = ((XLWorksheet)RequiredRange.Worksheet).Workbook.Styles;
            foreach (var (columnNumber, column) in other._columns)
                Column(columnNumber).CopyFrom(column, styles);

            IsEnabled = other.IsEnabled;
            Sorted = other.Sorted;
            SortColumn = other.SortColumn;
            SortOrder = other.SortOrder;
            SortState = other.SortState?.Copy(styles);
            Extensions = other.Extensions?.Copy(styles);
        }

        /// <summary>
        /// Set the sort state of the file and the sort properties for its first condition. If the filter does not have the
        /// column of that condition, the filter has no sort.
        /// </summary>
        /// <param name="sortState">The sort state.</param>
        /// <param name="filterArea">The area of the filter.</param>
        internal void SetSortState(XLSortState sortState, Area filterArea)
        {
            RemoveSort();
            if (sortState.FirstCondition is var (area, order))
            {
                if (area.LeftColumn < filterArea.LeftColumn || area.LeftColumn > filterArea.RightColumn)
                    return;

                Sorted = true;
                SortColumn = area.LeftColumn - filterArea.LeftColumn + 1;
                SortOrder = order;
            }

            SortState = sortState;
        }

        /// <summary>
        /// Remove the sort state of the file after a sort of the area. The cells no longer have that order.
        /// </summary>
        internal void OnSorted(Area sortedArea)
        {
            if (SortState?.Intersects(sortedArea) == true)
                RemoveSort();
        }

        internal void RemoveSort()
        {
            Sorted = false;
            SortState = null;
        }

        internal XLAutoFilter Clear()
        {
            if (!IsEnabled) return this;

            Remove();

            if (Range is not null)
            {
                var area = Area.FromRangeAddress(Range.RangeAddress);
                foreach (var row in GetHiddenRows(Math.Max(area.TopRow, 2), area.BottomRow))
                    row.Unhide();

                // The user can have hidden the rows, so this also applies to a filter without a condition.
                OnHiddenRowsChanged();
            }
            return this;
        }

        /// <summary>
        /// Move the conditions with their columns, after an insert of cells that shifts cells to the right. Remove
        /// the conditions of the columns that the insert moves out of the sheet.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter before the insert.</param>
        /// <param name="insertedArea">The inserted area.</param>
        internal void InsertColumns(Area filterArea, Area insertedArea)
        {
            if (!HasAllRows(filterArea, insertedArea))
                return;

            // The number of a column is relative to the first column. An insert before the first column moves all columns.
            // A filter of all columns of the sheet does not move.
            var isMoved = insertedArea.LeftColumn <= filterArea.LeftColumn && !filterArea.HasFullRowWidth;
            var firstColumn = isMoved ? filterArea.LeftColumn + insertedArea.Width : filterArea.LeftColumn;
            var firstMovedColumn = insertedArea.LeftColumn - filterArea.LeftColumn + 1;
            var lastColumnInSheet = XLHelper.MaxColumnNumber - firstColumn + 1;
            MoveColumns(column =>
            {
                var newColumn = !isMoved && column >= firstMovedColumn ? column + insertedArea.Width : column;
                return newColumn <= lastColumnInSheet ? newColumn : null;
            });
        }

        /// <summary>
        /// Move the conditions with their columns, after a delete of cells that shifts cells to the left. Remove
        /// the conditions of the deleted columns.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter before the delete.</param>
        /// <param name="deletedArea">The deleted area.</param>
        internal void DeleteColumns(Area filterArea, Area deletedArea)
        {
            if (!HasAllRows(filterArea, deletedArea) || deletedArea.RightColumn < filterArea.LeftColumn)
                return;

            var firstDeletedColumn = Math.Max(deletedArea.LeftColumn - filterArea.LeftColumn + 1, 1);
            var lastDeletedColumn = deletedArea.RightColumn - filterArea.LeftColumn + 1;
            MoveColumns(column =>
            {
                if (column < firstDeletedColumn)
                    return column;

                return column <= lastDeletedColumn ? null : column - (lastDeletedColumn - firstDeletedColumn + 1);
            });
        }

        /// <summary>
        /// Get the hidden rows that a delete of columns shows. The delete of a column with a condition shows the rows that match
        /// the conditions of the other columns. Call the method before the delete, because it reads the cells at their old places.
        /// </summary>
        /// <param name="deletedArea">The deleted area. The delete shifts cells to the left.</param>
        /// <returns>
        /// The result is empty if no condition stays. The sheet shows the rows of such a filter. The result is also empty if a
        /// condition that stays is only stored, for example a color filter. ClosedXML can't know which rows such a condition hides.
        /// </returns>
        internal IReadOnlyList<XLRow> GetRowsShownByDelete(Area deletedArea)
        {
            // A condition can enable the filter before the filter has a range.
            if (!HasCondition || !IsEnabled || Range is not { RangeAddress.IsValid: true } range)
                return [];

            var area = Area.FromRangeAddress(range.RangeAddress);
            var conditions = _columns.Where(static column => column.Value.FilterType != XLFilterType.None).ToList();
            var otherColumns = conditions.Where(column => !IsDeleted(column.Key)).ToList();
            if (!HasAllRows(area, deletedArea) || otherColumns.Count == 0 || otherColumns.Count == conditions.Count)
                return [];

            if (otherColumns.Exists(static column => !column.Value.HasFilters))
                return [];

            // The delete is not a reapply, so the columns keep their saved values.
            var refreshedColumns = otherColumns.ConvertAll(static column => KeyValuePair.Create(column.Key, column.Value.GetRefreshed()));
            return GetHiddenRows(area.TopRow + 1, area.BottomRow)
                .Where(row => MatchesConditions(refreshedColumns, area, row.RowNumber()))
                .ToList();

            bool IsDeleted(int columnIndex)
            {
                var column = area.LeftColumn + columnIndex - 1;
                return column >= deletedArea.LeftColumn && column <= deletedArea.RightColumn;
            }
        }

        /// <summary>
        /// Move the references of the sort state with their cells. Call the method before the filter gets its new area.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter before the change.</param>
        /// <param name="shift">The insert or the delete of cells.</param>
        /// <param name="hasHeaderRow">Does the first row of the filter have the headers?</param>
        /// <param name="tableArea">The area of the table, if the autofilter is in a table. It can have a totals row.</param>
        internal void ShiftSortState(Area filterArea, XLCellShift shift, Boolean hasHeaderRow, Area? tableArea = null)
        {
            // The table has the same columns as its filter.
            if (SortState is not { } sortState || !shift.MovesFullWidthOf(tableArea ?? filterArea))
                return;

            // After a delete of the header row, a sorted row is the new header row.
            var isHeaderRowDeleted = hasHeaderRow && shift is { IsInsert: false, IsRowShift: true } &&
                                     shift.Area.TopRow <= filterArea.TopRow && shift.Area.BottomRow >= filterArea.TopRow;
            if (isHeaderRowDeleted || shift.Apply(filterArea) is not { } newFilterArea || !sortState.TryShift(shift, filterArea, hasHeaderRow))
            {
                RemoveSort();
                return;
            }

            // The change can remove the first condition.
            SetSortState(sortState, !shift.IsRowShift && filterArea.HasFullRowWidth ? filterArea : newFilterArea);
        }

        /// <summary>
        /// Move the conditions, the buttons and the sort with their columns, after the filter gets a different range. Remove
        /// the settings of the columns that the new range does not have.
        /// </summary>
        /// <param name="oldArea">The area of the filter before the change.</param>
        internal void OnRangeChanged(Area oldArea)
        {
            var newArea = Area.FromRangeAddress(RequiredRange.RangeAddress);
            var hadCondition = HasCondition;
            MoveColumns(column =>
            {
                var newColumn = column + oldArea.LeftColumn - newArea.LeftColumn;
                return newColumn >= 1 && newColumn <= newArea.Width ? newColumn : null;
            });

            if (SortState is { } sortState)
            {
                // The sorted cells can include the first row. If they do not, the first row has the headers.
                var hasValidHeaderRow = sortState.FirstRow <= oldArea.TopRow || sortState.FirstRow > newArea.TopRow;
                if (hasValidHeaderRow && sortState.IsKept(oldArea, newArea))
                    SetSortState(sortState, newArea);
                else
                    RemoveSort();
            }

            if (hadCondition)
                OnHiddenRowsChanged();
        }

        private static bool HasAllRows(Area filterArea, Area changedArea)
        {
            return changedArea.TopRow <= filterArea.TopRow && changedArea.BottomRow >= filterArea.BottomRow;
        }

        private void MoveColumns(Func<Int32, Int32?> getNewColumn)
        {
            var columns = _columns.ToList();
            _columns.Clear();
            foreach (var (oldColumn, filterColumn) in columns)
            {
                if (getNewColumn(oldColumn) is not { } newColumn)
                    continue;

                filterColumn.MoveTo(newColumn);
                _columns.Add(newColumn, filterColumn);
            }

            // The sort state of a file can have more than one sorted column.
            if (!Sorted || SortState is not null)
                return;

            if (getNewColumn(SortColumn) is { } newSortColumn)
            {
                SortColumn = newSortColumn;
            }
            else
            {
                Sorted = false;
                SortColumn = 0;
            }
        }

        /// <summary>
        /// Disable the filter and remove its conditions and its sort. The rows stay as they are.
        /// </summary>
        internal void Remove()
        {
            IsEnabled = false;
            RemoveSort();
            Extensions = null;
            foreach (var filterColumn in _columns.Values)
                filterColumn.Reset();
        }

        internal XLAutoFilter Set(IXLRangeBase range)
        {
            ((XLWorksheet)range.Worksheet).CheckRangeNotOverlappingTables(range);

            Area? oldArea = Range is { RangeAddress.IsValid: true } oldRange ? Area.FromRangeAddress(oldRange.RangeAddress) : null;
            Range = range.AsRange();
            IsEnabled = true;
            if (oldArea is { } area)
                OnRangeChanged(area);

            // An enabled filter with conditions can get another range.
            OnFilterChanged();
            return this;
        }

        internal XLAutoFilter Sort(Int32 columnToSortBy, XLSortOrder sortOrder, Boolean matchCase, Boolean ignoreBlanks)
        {
            if (!IsEnabled)
                throw new InvalidOperationException("Filter has not been enabled.");

            var range = RequiredRange;

            // A cancellation can stop the calculation, so calculate before the move of the cells. The move changes formulas of the
            // rows, so Reapply can calculate them again.
            CalculateFormulasOfConditions();

            // A range with only the header row has no rows to sort. The blank rows below the filtered rows stay at their place.
            if (range.RowCount() > 1)
            {
                var area = Area.FromRangeAddress(range.RangeAddress);

                // The last used row can be in a spill range.
                if (area.BottomRow == XLHelper.MaxRowNumber)
                    CalculateSpills(Sheet);

                var lastRow = Math.Max(GetLastFilteredRow(area), area.TopRow + 1);
                Sheet.Range(area.TopRow + 1, area.LeftColumn, lastRow, area.RightColumn)
                    .Sort(columnToSortBy, sortOrder, matchCase, ignoreBlanks);
            }

            Sorted = true;
            SortOrder = sortOrder;
            SortColumn = columnToSortBy;
            SortState = null;

            Reapply();

            return this;
        }
    }
}
