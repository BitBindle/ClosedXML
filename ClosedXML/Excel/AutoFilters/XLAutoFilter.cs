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

        internal IReadOnlyDictionary<Int32, XLFilterColumn> Columns => _columns;

        #region IXLAutoFilter Members

        public IEnumerable<IXLRangeRow> HiddenRows => RequiredRange.Rows(r => r.WorksheetRow().IsHidden);

        public Boolean IsEnabled { get; set; }

        public IXLRange? Range { get; set; }

        public Int32 SortColumn { get; set; }

        public Boolean Sorted { get; set; }

        public XLSortOrder SortOrder { get; set; }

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

            return this;
        }

        #endregion IXLAutoFilter Members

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
            foreach (var (columnNumber, column) in other._columns)
                Column(columnNumber).CopyFrom(column);

            IsEnabled = other.IsEnabled;
            Sorted = other.Sorted;
            SortColumn = other.SortColumn;
            SortOrder = other.SortOrder;
        }

        internal XLAutoFilter Clear()
        {
            if (!IsEnabled) return this;

            IsEnabled = false;
            Sorted = false;
            foreach (var filterColumn in _columns.Values)
                filterColumn.Clear(false);

            if (Range is not null)
            {
                foreach (IXLRangeRow row in Enumerable.Where(Range.Rows(), r => r.RowNumber() > 1))
                    row.WorksheetRow().Unhide();
            }
            return this;
        }

        /// <summary>
        /// Can the filter hide a row? It hides no row without a condition.
        /// </summary>
        internal Boolean HasCondition => _columns.Values.Any(column => column.FilterType != XLFilterType.None);

        /// <summary>
        /// Disable the filter and remove its conditions and its sort. The rows stay as they are.
        /// </summary>
        internal void Remove()
        {
            IsEnabled = false;
            Sorted = false;
            foreach (var filterColumn in _columns.Values)
                filterColumn.Clear(false);
        }

        internal XLAutoFilter Set(IXLRangeBase range)
        {
            var firstOverlappingTable = range.Worksheet.Tables.FirstOrDefault(t => t.RangeUsed() is { } tableRange && tableRange.Intersects(range));
            if (firstOverlappingTable != null)
                throw new InvalidOperationException($"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} is already part of table '{firstOverlappingTable.Name}'");

            Range = range.AsRange();
            IsEnabled = true;
            return this;
        }

        internal XLAutoFilter Sort(Int32 columnToSortBy, XLSortOrder sortOrder, Boolean matchCase, Boolean ignoreBlanks)
        {
            if (!IsEnabled)
                throw new InvalidOperationException("Filter has not been enabled.");

            var range = RequiredRange;
            range.Range(range.FirstCell().CellBelow(), range.LastCell()).Sort(columnToSortBy, sortOrder, matchCase,
                                                                              ignoreBlanks);

            Sorted = true;
            SortOrder = sortOrder;
            SortColumn = columnToSortBy;

            Reapply();

            return this;
        }
    }
}
