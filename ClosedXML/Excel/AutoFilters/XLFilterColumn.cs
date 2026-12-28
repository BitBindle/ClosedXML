using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel
{
    internal class XLFilterColumn : IXLFilterColumn, IXLFilteredColumn, IEnumerable<XLFilter>
    {
        private readonly XLAutoFilter _autoFilter;
        private Int32 _column;
        private readonly List<XLFilter> _filters = new();

        /// <summary>
        /// The values of the <see cref="_filters"/>, if the filter is a regular filter.
        /// </summary>
        private readonly XLRegularFilterValues _regularValues = new();

        private XLFilterType _filterType;

        public XLFilterColumn(XLAutoFilter autoFilter, Int32 column)
        {
            _autoFilter = autoFilter;
            _column = column;
        }

        /// <summary>
        /// Set the number of the column in the range of the autofilter.
        /// </summary>
        internal void MoveTo(Int32 column) => _column = column;

        #region IXLFilterColumn Members

        public void Clear(bool reapply)
        {
            Change(() =>
            {
                _filters.Clear();
                _regularValues.Clear();
                FilterType = XLFilterType.None;
                OtherFilter = null;
                CalendarType = null;
                OptionalValue = null;
                Extensions = null;
                _autoFilter.Extensions = null;
            }, reapply);
        }

        public IXLFilteredColumn AddFilter(XLCellValue value, bool reapply)
        {
            Change(() =>
            {
                SwitchFilter(XLFilterType.Regular);
                AddFilter(XLFilter.CreateRegularFilter(value.ToString()));
            }, reapply);
            return this;
        }

        public IXLFilteredColumn AddDateGroupFilter(DateTime date, XLDateTimeGrouping dateTimeGrouping, bool reapply)
        {
            Change(() =>
            {
                SwitchFilter(XLFilterType.Regular);
                AddFilter(XLFilter.CreateDateGroupFilter(date, dateTimeGrouping));
            }, reapply);
            return this;
        }

        public void Top(Int32 value, XLTopBottomType type, bool reapply)
        {
            SetTopBottom(value, type, takeTop: true, reapply);
        }

        public void Bottom(Int32 value, XLTopBottomType type, bool reapply)
        {
            SetTopBottom(value, type, takeTop: false, reapply);
        }

        public void AboveAverage(bool reapply)
        {
            SetAverage(aboveAverage: true, reapply);
        }

        public void BelowAverage(bool reapply)
        {
            SetAverage(aboveAverage: false, reapply);
        }

        public IXLFilterConnector EqualTo(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value.ToString(), true, reapply);
        }

        public IXLFilterConnector NotEqualTo(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value.ToString(), false, reapply);
        }

        public IXLFilterConnector GreaterThan(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value, XLFilterOperator.GreaterThan, reapply);
        }

        public IXLFilterConnector LessThan(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value, XLFilterOperator.LessThan, reapply);
        }

        public IXLFilterConnector EqualOrGreaterThan(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value, XLFilterOperator.EqualOrGreaterThan, reapply);
        }

        public IXLFilterConnector EqualOrLessThan(XLCellValue value, Boolean reapply)
        {
            return AddCustomFilter(value, XLFilterOperator.EqualOrLessThan, reapply);
        }

        public void Between(XLCellValue minValue, XLCellValue maxValue, Boolean reapply)
        {
            Change(() => EqualOrGreaterThan(minValue, false).And.EqualOrLessThan(maxValue, false), reapply);
        }

        public void NotBetween(XLCellValue minValue, XLCellValue maxValue, Boolean reapply)
        {
            Change(() => LessThan(minValue, false).Or.GreaterThan(maxValue, false), reapply);
        }

        public IXLFilterConnector BeginsWith(String value, Boolean reapply)
        {
            return AddCustomFilter(value + "*", true, reapply);
        }

        public IXLFilterConnector NotBeginsWith(String value, Boolean reapply)
        {
            return AddCustomFilter(value + "*", false, reapply);
        }

        public IXLFilterConnector EndsWith(String value, Boolean reapply)
        {
            return AddCustomFilter("*" + value, true, reapply);
        }

        public IXLFilterConnector NotEndsWith(String value, Boolean reapply)
        {
            return AddCustomFilter("*" + value, false, reapply);
        }

        public IXLFilterConnector Contains(String value, Boolean reapply)
        {
            return AddCustomFilter("*" + value + "*", true, reapply);
        }

        public IXLFilterConnector NotContains(String value, Boolean reapply)
        {
            return AddCustomFilter("*" + value + "*", false, reapply);
        }

        public XLFilterType FilterType
        {
            get => _filterType;
            set
            {
                if (_filterType == value)
                    return;

                // The first condition makes each hidden row of the range a row that the filter hides.
                _filterType = value;
                _autoFilter.OnHiddenRowsChanged();
            }
        }

        public Int32 TopBottomValue { get; set; }
        public XLTopBottomType TopBottomType { get; set; }
        public XLTopBottomPart TopBottomPart { get; set; }

        public XLFilterDynamicType DynamicType { get; set; }

        /// <summary>
        /// Basically average for dynamic filters. Value is refreshed during filter reapply.
        /// </summary>
        public Double DynamicValue { get; set; } = double.NaN;

        #endregion IXLFilterColumn Members

        /// <summary>
        /// Does the column have a condition that ClosedXML applies? It does not apply the <see cref="OtherFilter"/>.
        /// </summary>
        internal Boolean HasFilters => _filters.Count > 0;

        /// <summary>
        /// Is the button of the column hidden?
        /// </summary>
        internal Boolean HiddenButton { get; set; }

        /// <summary>
        /// Does the column show its button? The specification has this attribute and the <see cref="HiddenButton"/>.
        /// </summary>
        internal Boolean ShowButton { get; set; } = true;

        /// <summary>
        /// Remove the condition and show the button.
        /// </summary>
        internal void Reset()
        {
            Clear(false);
            HiddenButton = false;
            ShowButton = true;
        }

        /// <summary>
        /// The filter from the file, if the <see cref="FilterType"/> is <see cref="XLFilterType.Other"/> or the
        /// <see cref="DynamicType"/> is <see cref="XLFilterDynamicType.Other"/>.
        /// </summary>
        internal XLLoadedElement? OtherFilter { get; private set; }

        internal void LoadOtherFilter(XLLoadedElement filter)
        {
            FilterType = filter.Element is DynamicFilter ? XLFilterType.Dynamic : XLFilterType.Other;
            DynamicType = XLFilterDynamicType.Other;
            OtherFilter = filter;
        }

        /// <summary>
        /// The calendar of the dates of a regular filter in the file.
        /// </summary>
        internal CalendarValues? CalendarType { get; set; }

        /// <summary>
        /// The extension list of the file. Only a column without a condition can have it.
        /// </summary>
        internal XLLoadedElement? Extensions { get; set; }

        /// <summary>
        /// The optional value of the file: the <c>filterVal</c> of a top/bottom filter or the <c>maxVal</c> of an average
        /// filter. ClosedXML does not use it. It depends on the cells, so a <see cref="Refresh"/> removes it.
        /// </summary>
        internal double? OptionalValue { get; private set; }

        /// <summary>
        /// The result of <see cref="GetFilterValue"/> for the cells that the values of the filter are from.
        /// </summary>
        private double _filterValue = double.NaN;

        /// <summary>
        /// Set the optional value of the file. Call the method after all other properties of the filter have their values.
        /// </summary>
        internal void LoadOptionalValue(double? optionalValue)
        {
            OptionalValue = optionalValue;
            if (HasValues)
                _filterValue = GetFilterValue();
        }

        // Without a value, a read of the cells is not necessary.
        private bool HasValues => OptionalValue is not null || !double.IsNaN(DynamicValue);

        /// <summary>
        /// Does the filter have values that are still correct? The filter keeps them after a change of the cells, until the next
        /// <see cref="Refresh"/>. The method calculates the value again, because the filter does not see each change of a cell.
        /// The value of the file can be different from the calculated value, so the method does not compare it.
        /// </summary>
        internal bool HasCurrentValues()
        {
            return HasValues && GetFilterValue().Equals(_filterValue) && !GetColumnCells().Any(static cell => cell.NeedsRecalculation);
        }

        /// <summary>
        /// A filter value used by top/bottom filter to compare with cell value.
        /// </summary>
        internal double TopBottomFilterValue { get; private set; } = double.NaN;

        public IEnumerator<XLFilter> GetEnumerator() => _filters.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        private void SetTopBottom(Int32 percentOrItemCount, XLTopBottomType type, Boolean takeTop, Boolean reapply)
        {
            if (percentOrItemCount is < 1 or > 500)
                throw new ArgumentOutOfRangeException(nameof(percentOrItemCount), "Value must be between 1 and 500.");

            Change(() =>
            {
                ResetFilter(XLFilterType.TopBottom);
                TopBottomValue = percentOrItemCount;
                TopBottomType = type;
                TopBottomPart = takeTop ? XLTopBottomPart.Top : XLTopBottomPart.Bottom;

                AddFilter(XLFilter.CreateTopBottom(takeTop, percentOrItemCount));
            }, reapply);
        }

        /// <summary>
        /// Get the numbers of the column below the header cell.
        /// </summary>
        private IEnumerable<double> GetColumnNumbers()
        {
            foreach (var cell in GetColumnCells())
            {
                if (XLFilter.TryGetNumber(cell, out var number))
                    yield return number;
            }
        }

        /// <summary>
        /// Get the area of the column below the header cell.
        /// </summary>
        /// <param name="filterArea">The area of the autofilter. It has at least one row below the header row.</param>
        internal Area GetDataArea(Area filterArea)
        {
            var column = filterArea.LeftColumn + _column - 1;
            return new Area(filterArea.TopRow + 1, column, filterArea.BottomRow, column);
        }

        /// <summary>
        /// Get the used cells of the column below the header cell.
        /// </summary>
        private IEnumerable<IXLCell> GetColumnCells()
        {
            // The filter of a table without data rows has only the header row.
            var column = _autoFilter.RequiredRange.Column(_column);
            if (column.CellCount() < 2)
                return [];

            return column.Column(2, column.CellCount()).CellsUsed();
        }

        /// <summary>
        /// Calculate the value that an average filter or a top/bottom filter compares with the cells.
        /// </summary>
        private double GetFilterValue()
        {
            return FilterType == XLFilterType.TopBottom
                ? GetTopBottomFilterValue(TopBottomType, TopBottomValue, TopBottomPart == XLTopBottomPart.Top)
                : GetAverageFilterValue();
        }

        private double GetTopBottomFilterValue(XLTopBottomType type, int value, bool takeTop)
        {
            var columnNumbers = GetColumnNumbers();
            var comparer = takeTop
                ? Comparer<double>.Create((x, y) => -x.CompareTo(y))
                : Comparer<double>.Create((x, y) => x.CompareTo(y));

            switch (type)
            {
                case XLTopBottomType.Items:
                    var itemCount = value;
                    return columnNumbers.OrderBy(d => d, comparer).Take(itemCount).DefaultIfEmpty(double.NaN).LastOrDefault();
                case XLTopBottomType.Percent:
                    var percent = value;
                    var materializedNumbers = columnNumbers.ToArray();

                    // Ceiling, so there is always at least one item.
                    var itemCountByPercents = (int)Math.Ceiling(materializedNumbers.Length * (double)percent / 100);
                    return materializedNumbers.OrderBy(d => d, comparer).Take(itemCountByPercents).DefaultIfEmpty(Double.NaN).LastOrDefault();
                default:
                    throw new NotSupportedException();
            }
        }

        private void SetAverage(Boolean aboveAverage, Boolean reapply)
        {
            // `Average` is recalculated during reapply, so no need to calculate it twice.
            var average = double.NaN;
            if (!reapply)
            {
                // A cancellation can stop the calculation. The column then keeps its filter.
                _autoFilter.CalculateFormulas([this]);
                average = GetAverageFilterValue();
            }

            Change(() =>
            {
                ResetFilter(XLFilterType.Dynamic);
                DynamicType = aboveAverage
                    ? XLFilterDynamicType.AboveAverage
                    : XLFilterDynamicType.BelowAverage;
                DynamicValue = average;
                _filterValue = DynamicValue;
                AddFilter(XLFilter.CreateAverage(DynamicValue, aboveAverage));
            }, reapply);
        }

        private double GetAverageFilterValue()
        {
            return GetColumnNumbers().DefaultIfEmpty(Double.NaN).Average();
        }

        private IXLFilterConnector AddCustomFilter(XLCellValue value, XLFilterOperator op, Boolean reapply)
        {
            Change(() =>
            {
                ResetFilter(XLFilterType.Custom);
                AddFilter(XLFilter.CreateCustomFilter(value, op, XLConnector.Or));
            }, reapply);
            return new XLFilterConnector(this);
        }

        private IXLFilterConnector AddCustomFilter(string pattern, bool match, bool reapply)
        {
            Change(() =>
            {
                ResetFilter(XLFilterType.Custom);
                AddFilter(XLFilter.CreateCustomPatternFilter(pattern, match, XLConnector.Or));
            }, reapply);
            return new XLFilterConnector(this);
        }

        private void ResetFilter(XLFilterType type)
        {
            // The set can throw, so the column must still have its condition.
            _autoFilter.IsEnabled = true;
            Clear(false);
            FilterType = type;
        }

        private void SwitchFilter(XLFilterType type)
        {
            _autoFilter.IsEnabled = true;
            _autoFilter.Extensions = null;
            if (FilterType == type)
                return;

            Clear(false);
            FilterType = type;
        }

        /// <summary>
        /// Copy the conditions of a column of a different autofilter. The method does not change the visibility of rows.
        /// </summary>
        /// <param name="other">The column with the conditions.</param>
        /// <param name="styles">The styles of the workbook of this column. The other column can be in a different workbook.</param>
        internal void CopyFrom(XLFilterColumn other, XLWorkbookStyles styles)
        {
            HiddenButton = other.HiddenButton;
            ShowButton = other.ShowButton;
            _filters.Clear();
            _filters.AddRange(other._filters.Select(static filter => filter.GetCopy()));
            _regularValues.Clear();
            _filters.ForEach(_regularValues.Add);
            FilterType = other.FilterType;
            TopBottomValue = other.TopBottomValue;
            TopBottomType = other.TopBottomType;
            TopBottomPart = other.TopBottomPart;
            TopBottomFilterValue = other.TopBottomFilterValue;
            DynamicType = other.DynamicType;
            DynamicValue = other.DynamicValue;
            OtherFilter = other.OtherFilter?.Copy(styles);
            CalendarType = other.CalendarType;
            Extensions = other.Extensions?.Copy(styles);
            OptionalValue = other.OptionalValue;
            _filterValue = other._filterValue;
        }

        /// <summary>
        /// Change the condition and apply the filter. If the filter can't be applied, for example because of a cancellation of the
        /// calculation, the rows show the old condition. So the column gets the old condition back.
        /// </summary>
        private void Change(Action change, bool reapply)
        {
            if (!reapply)
            {
                change();
                return;
            }

            var restore = GetRestoreAction();
            try
            {
                change();
                _autoFilter.Reapply();
            }
            catch
            {
                restore();
                throw;
            }
        }

        private Action GetRestoreAction()
        {
            var filters = _filters.ToArray();
            var (filterType, dynamicType, dynamicValue) = (FilterType, DynamicType, DynamicValue);
            var (topBottomValue, topBottomType, topBottomPart, topBottomFilterValue) = (TopBottomValue, TopBottomType, TopBottomPart, TopBottomFilterValue);
            var (otherFilter, calendarType, extensions) = (OtherFilter, CalendarType, Extensions);
            var (optionalValue, filterValue) = (OptionalValue, _filterValue);
            var (isEnabled, filterExtensions) = (_autoFilter.IsEnabled, _autoFilter.Extensions);
            return () =>
            {
                _filters.Clear();
                _filters.AddRange(filters);
                _regularValues.Clear();
                _filters.ForEach(_regularValues.Add);
                (FilterType, DynamicType, DynamicValue) = (filterType, dynamicType, dynamicValue);
                (TopBottomValue, TopBottomType, TopBottomPart, TopBottomFilterValue) = (topBottomValue, topBottomType, topBottomPart, topBottomFilterValue);
                (OtherFilter, CalendarType, Extensions) = (otherFilter, calendarType, extensions);
                (OptionalValue, _filterValue) = (optionalValue, filterValue);
                (_autoFilter.IsEnabled, _autoFilter.Extensions) = (isEnabled, filterExtensions);
            };
        }

        internal void AddFilter(XLFilter filter, bool reapply)
        {
            Change(() => AddFilter(filter), reapply);
        }

        internal void AddFilter(XLFilter filter)
        {
            var maxFilters = FilterType switch
            {
                XLFilterType.None => 0,
                XLFilterType.Regular => int.MaxValue,
                XLFilterType.Custom => 2,
                XLFilterType.TopBottom => 1,
                XLFilterType.Dynamic => 1,
                XLFilterType.Other => 0,
                _ => throw new NotSupportedException()
            };
            if (_filters.Count >= maxFilters)
                throw new InvalidOperationException($"{FilterType} filter can have max {maxFilters} conditions.");

            _filters.Add(filter);
            _regularValues.Add(filter);
        }

        internal void Refresh()
        {
            OptionalValue = null;
            if (FilterType == XLFilterType.Dynamic && OtherFilter is null)
            {
                // Update average value of a filter, so it is saved correctly and filter uses
                // correct value, even is cell values changed and avg was stale.
                DynamicValue = GetAverageFilterValue();
                _filterValue = DynamicValue;
                _filters[0].Value = DynamicValue;
            }

            if (FilterType == XLFilterType.TopBottom)
            {
                var takeTop = TopBottomPart == XLTopBottomPart.Top;
                TopBottomFilterValue = GetTopBottomFilterValue(TopBottomType, TopBottomValue, takeTop);
            }
        }

        /// <summary>
        /// Get the column with the current average or the current top items. The method does not change this column.
        /// </summary>
        internal XLFilterColumn GetRefreshed()
        {
            // The condition of an average filter and of a top filter reads the value from the column.
            if (FilterType is not (XLFilterType.Dynamic or XLFilterType.TopBottom))
                return this;

            var column = new XLFilterColumn(_autoFilter, _column)
            {
                // The property reports a change of the hidden rows, but no row changes.
                _filterType = FilterType,
                DynamicType = DynamicType,
                TopBottomType = TopBottomType,
                TopBottomPart = TopBottomPart,
                TopBottomValue = TopBottomValue
            };
            column._filters.AddRange(_filters.Select(static filter => filter.GetCopy()));
            column.Refresh();
            return column;
        }

        internal bool Check(IXLCell cell)
        {
            if (_filters.Count == 0)
                return true;

            if (_filters.Count == 1)
                return _filters[0].Condition(cell, this);

            if (FilterType == XLFilterType.Regular)
                return _regularValues.Matches(cell);

            // All filter conditions are connected by a single type of logical condition. Custom has
            // up to two clauses connected by 'And'/'Or' and rest is single clause.
            var connector = _filters[1].Connector;
            return connector switch
            {
                XLConnector.And => _filters.All(filter => filter.Condition(cell, this)),
                XLConnector.Or => _filters.Any(filter => filter.Condition(cell, this)),
                _ => throw new NotSupportedException(),
            };
        }
    }
}
