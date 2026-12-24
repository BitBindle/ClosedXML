// Keep this file CodeMaid organised and cleaned
using System;
using System.Linq;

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

        public IEnumerable<IXLRangeRow> HiddenRows => RequiredRange.Rows(r => r.WorksheetRow().IsHidden);

        public Boolean IsEnabled
        {
            get => _isEnabled;
            set
            {
                if (_isEnabled == value)
                    return;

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

        public IEnumerable<IXLRangeRow> VisibleRows => RequiredRange.Rows(r => !r.WorksheetRow().IsHidden);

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

            // Recalculate shown / hidden rows
            var range = RequiredRange;
            var rows = range.Rows(2, range.RowCount());
            rows.ForEach(row =>
                row.WorksheetRow().Unhide()
            );

            foreach (var filterColumn in _columns.Values)
                filterColumn.Refresh();

            foreach (IXLRangeRow row in rows)
            {
                var rowMatch = true;

                foreach (var (columnIndex, column) in _columns)
                {
                    var cell = row.Cell(columnIndex);
                    var columnFilterMatch = column.Check(cell);
                    rowMatch &= columnFilterMatch;

                    if (!rowMatch) break;
                }

                if (!rowMatch) row.WorksheetRow().Hide();
            }

            OnHiddenRowsChanged();
            return this;
        }

        #endregion IXLAutoFilter Members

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
            var sortState = other.GetValidSortState();
            foreach (var (columnNumber, column) in other._columns)
                Column(columnNumber).CopyFrom(column, styles);

            IsEnabled = other.IsEnabled;
            Sorted = other.Sorted;
            SortColumn = other.SortColumn;
            SortOrder = other.SortOrder;
            SortState = sortState?.Copy(styles);
        }

        /// <summary>
        /// Set the sort state of the file and the sort properties for its first condition.
        /// </summary>
        /// <param name="sortState">The sort state.</param>
        /// <param name="firstColumn">The number of the first column of the filter in the sheet.</param>
        internal void SetSortState(XLSortState sortState, Int32 firstColumn)
        {
            var condition = sortState.FirstCondition;
            Sorted = condition is not null;
            if (condition is var (area, order))
            {
                SortColumn = area.LeftColumn - firstColumn + 1;
                SortOrder = order;
            }

            SortState = sortState;
        }

        /// <summary>
        /// Get the sort state of the file. If the range of the filter no longer has all sorted cells, the method removes the
        /// sort state.
        /// </summary>
        internal XLSortState? GetValidSortState()
        {
            if (SortState is null)
                return null;

            if (Range is not { RangeAddress.IsValid: true } range || !SortState.IsIn(Area.FromRangeAddress(range.RangeAddress)))
                RemoveSort();

            return SortState;
        }

        /// <summary>
        /// Remove the sort state of the file after a sort of the area. The cells no longer have that order.
        /// </summary>
        internal void OnSorted(Area sortedArea)
        {
            if (SortState?.Intersects(sortedArea) == true)
                RemoveSort();
        }

        private void RemoveSort()
        {
            Sorted = false;
            SortState = null;
        }

        internal XLAutoFilter Clear()
        {
            if (!IsEnabled) return this;

            IsEnabled = false;
            RemoveSort();
            foreach (var filterColumn in _columns.Values)
                filterColumn.Reset();

            if (Range is not null)
            {
                foreach (IXLRangeRow row in Enumerable.Where(Range.Rows(), r => r.RowNumber() > 1))
                    row.WorksheetRow().Unhide();

                // The user can have hidden the rows, so this also applies to a filter without a condition.
                OnHiddenRowsChanged();
            }
            return this;
        }

        /// <summary>
        /// Move the conditions with their columns, after an insert of cells that shifts cells to the right.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter before the insert.</param>
        /// <param name="insertedArea">The inserted area.</param>
        internal void InsertColumns(Area filterArea, Area insertedArea)
        {
            // The number of a column is relative to the first column. An insert before the first column moves all columns.
            if (HasAllRows(filterArea, insertedArea) && insertedArea.LeftColumn > filterArea.LeftColumn)
            {
                var firstMovedColumn = insertedArea.LeftColumn - filterArea.LeftColumn + 1;
                MoveColumns(column => column >= firstMovedColumn ? column + insertedArea.Width : column);
            }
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
        /// Move the references of the sort state with their cells. Call the method before the filter gets its new area.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter before the change.</param>
        /// <param name="shift">The insert or the delete of cells.</param>
        internal void ShiftSortState(Area filterArea, XLCellShift shift)
        {
            var isMoved = shift.IsRowShift
                ? shift.Area.LeftColumn <= filterArea.LeftColumn && shift.Area.RightColumn >= filterArea.RightColumn
                : HasAllRows(filterArea, shift.Area);
            if (SortState is not { } sortState || !isMoved)
                return;

            // The change can remove the first condition.
            var canHaveFirstRow = sortState.FirstRow <= filterArea.TopRow;
            if (sortState.TryShift(shift) && shift.Apply(filterArea) is { } newFilterArea)
                UpdateSortState(sortState, !shift.IsRowShift && filterArea.HasFullRowWidth ? filterArea : newFilterArea, canHaveFirstRow);
            else
                RemoveSort();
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
                UpdateSortState(sortState, newArea, sortState.FirstRow <= oldArea.TopRow);

            if (hadCondition)
                OnHiddenRowsChanged();
        }

        /// <summary>
        /// Update the sort properties for the new area of the filter. Remove the sort state if it is no longer valid.
        /// </summary>
        /// <param name="sortState">The sort state with its new references.</param>
        /// <param name="newArea">The new area of the filter.</param>
        /// <param name="canHaveFirstRow">Can the sorted cells include the first row? If not, the first row has the headers.</param>
        private void UpdateSortState(XLSortState sortState, Area newArea, Boolean canHaveFirstRow)
        {
            if (sortState.IsIn(newArea) && (canHaveFirstRow || sortState.FirstRow > newArea.TopRow))
                SetSortState(sortState, newArea.LeftColumn);
            else
                RemoveSort();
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
            foreach (var filterColumn in _columns.Values)
                filterColumn.Reset();
        }

        internal XLAutoFilter Set(IXLRangeBase range)
        {
            var firstOverlappingTable = range.Worksheet.Tables.FirstOrDefault(t => t.RangeUsed() is { } tableRange && tableRange.Intersects(range));
            if (firstOverlappingTable != null)
                throw new InvalidOperationException($"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} is already part of table '{firstOverlappingTable.Name}'");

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

            // A range with only the header row has no rows to sort.
            if (range.RowCount() > 1)
            {
                range.Range(range.FirstCell().CellBelow(), range.LastCell()).Sort(columnToSortBy, sortOrder, matchCase,
                                                                                  ignoreBlanks);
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
