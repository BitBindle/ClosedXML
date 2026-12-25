using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The values of a regular filter. A column can have thousands of values, and the filter compares them with each cell.
    /// Thus the sets of this class find a value without a comparison of all values.
    /// </summary>
    internal class XLRegularFilterValues
    {
        private readonly HashSet<string> _texts = new(XLFilter.ContentComparer);

        /// <summary>
        /// The key is the smallest component that the dates of the group have in common.
        /// </summary>
        private readonly Dictionary<XLDateTimeGrouping, HashSet<DateTime>> _dateGroups = new();

        /// <summary>
        /// Add the value of the filter. The filters of the other types do not have a text or a date as their value.
        /// </summary>
        internal void Add(XLFilter filter)
        {
            switch (filter.Value)
            {
                case string text:
                    _texts.Add(text);
                    break;

                case DateTime date:
                    if (!_dateGroups.TryGetValue(filter.DateTimeGrouping, out var dates))
                        _dateGroups.Add(filter.DateTimeGrouping, dates = new HashSet<DateTime>());

                    dates.Add(XLFilter.GetGroupStart(date, filter.DateTimeGrouping));
                    break;
            }
        }

        internal void Clear()
        {
            _texts.Clear();
            _dateGroups.Clear();
        }

        /// <summary>
        /// Does the cell have one of the texts, or a date in one of the date groups?
        /// </summary>
        internal bool Matches(IXLCell cell)
        {
            // The format of a cell value takes time, so a filter without texts does not get the text of the cell.
            if (_texts.Count > 0 && _texts.Contains(XLFilter.GetContent(cell)))
                return true;

            if (_dateGroups.Count == 0)
                return false;

            var value = cell.CachedValue;
            if (!value.IsDateTime)
                return false;

            var date = value.GetDateTime();
            foreach (var (grouping, dates) in _dateGroups)
            {
                if (dates.Contains(XLFilter.GetGroupStart(date, grouping)))
                    return true;
            }

            return false;
        }
    }
}
