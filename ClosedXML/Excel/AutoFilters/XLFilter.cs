// Keep this file CodeMaid organised and cleaned
using System;
using System.Globalization;
using ClosedXML.Excel.CalcEngine;

namespace ClosedXML.Excel
{
    internal enum XLConnector { And, Or }

    internal enum XLFilterOperator { Equal, NotEqual, GreaterThan, LessThan, EqualOrGreaterThan, EqualOrLessThan }

    /// <summary>
    /// A single filter condition for auto filter.
    /// </summary>
    internal class XLFilter
    {
        /// <summary>
        /// Compares the text of a cell with a filter value.
        /// </summary>
        internal static readonly StringComparer ContentComparer = StringComparer.OrdinalIgnoreCase;

        private XLFilter()
        {
        }

        public XLConnector Connector { get; set; }

        public XLDateTimeGrouping DateTimeGrouping { get; set; }

        /// <summary>
        /// Value for <see cref="XLFilterType.Custom"/> that is compared using <see cref="Operator"/>.
        /// </summary>
        public XLCellValue CustomValue { get; init; }

        public required Func<IXLCell, XLFilterColumn, bool> Condition { get; init; }

        public XLFilterOperator Operator { get; init; } = XLFilterOperator.Equal;

        /// <summary>
        /// Value for <see cref="XLFilterType.Regular"/> filter.
        /// </summary>
        public Object? Value { get; set; }

        /// <summary>
        /// Get a copy of the filter for a different column. The condition does not depend on the column of the filter.
        /// </summary>
        internal XLFilter GetCopy() => (XLFilter)MemberwiseClone();

        internal static XLFilter CreateCustomFilter(XLCellValue value, XLFilterOperator op, XLConnector connector)
        {
            // Keep in closure, so it doesn't have to be checked for every cell.
            var comparer = XLTextComparer.Get(CultureInfo.CurrentCulture);
            return new XLFilter
            {
                CustomValue = value,
                Operator = op,
                Connector = connector,
                Condition = (cell, _) => CustomFilterSatisfied(cell, op, value, comparer),
            };
        }

        internal static XLFilter CreateCustomPatternFilter(string filterValue, bool match, XLConnector connector)
        {
            // Excel really parses value in current culture to detect type (e.g. 1,00 is detected as a number in cs-CZ).
            var testValue = XLCellValue.FromText(filterValue, CultureInfo.CurrentCulture, use1904DateSystem: false);
            if (testValue.Type == XLDataType.Text)
            {
                // Custom filter Equal matches strings with a pattern. Custom uses it mostly for filters like begin-with (e.g. `ABC*`).
                var wildcard = filterValue;
                return new XLFilter
                {
                    CustomValue = wildcard,
                    Operator = match ? XLFilterOperator.Equal : XLFilterOperator.NotEqual,
                    Connector = connector,
                    Condition = match ? (c, _) => TextMatchesWildcard(wildcard, c) : (c, _) => !TextMatchesWildcard(wildcard, c),
                };
            }

            // The number of a text with a date depends on the date system of the workbook with the cell.
            var testValue1904 = XLCellValue.FromText(filterValue, CultureInfo.CurrentCulture, use1904DateSystem: true);

            // Keep in closure, so it doesn't have to be checked for every cell.
            var comparer = XLTextComparer.Get(CultureInfo.CurrentCulture);
            return new XLFilter
            {
                CustomValue = filterValue,
                Operator = match ? XLFilterOperator.Equal : XLFilterOperator.NotEqual,
                Connector = connector,
                Condition = match ? (c, _) => ContentMatches(c, filterValue)
                    : (c, _) => !CustomFilterSatisfied(c, XLFilterOperator.Equal, Uses1904DateSystem(c) ? testValue1904 : testValue, comparer),
            };

            static bool TextMatchesWildcard(string pattern, IXLCell cell)
            {
                var cachedValue = cell.CachedValue;
                if (!cachedValue.IsText)
                    return false;

                var wildcard = new Wildcard(pattern);
                return wildcard.Matches(cachedValue.GetText().AsSpan());
            }
        }

        internal static XLFilter CreateRegularFilter(string filterValue)
        {

            return new XLFilter
            {
                Value = filterValue,
                Operator = XLFilterOperator.Equal,
                Connector = XLConnector.Or,
                Condition = (cell, _) => ContentMatches(cell, filterValue)
            };
        }

        internal static XLFilter CreateDateGroupFilter(DateTime date, XLDateTimeGrouping dateTimeGrouping)
        {
            var groupStart = GetGroupStart(date, dateTimeGrouping);
            return new XLFilter
            {
                Value = date,
                Condition = HasSameGroup,
                Operator = XLFilterOperator.Equal,
                Connector = XLConnector.Or,
                DateTimeGrouping = dateTimeGrouping
            };

            bool HasSameGroup(IXLCell cell, XLFilterColumn _)
            {
                return TryGetDate(cell, out var cellDate) && GetGroupStart(cellDate, dateTimeGrouping) == groupStart;
            }
        }

        /// <summary>
        /// Gets the date of the cell that a filter compares with a date group. The calculation of a formula gives a number for a
        /// date, so a number with a date format is also a date. A date before 1904-01-01 has a negative number in the 1904 date
        /// system.
        /// </summary>
        internal static bool TryGetDate(IXLCell cell, out DateTime date)
        {
            date = default;
            var value = cell.CachedValue;
            var use1904DateSystem = Uses1904DateSystem(cell);
            var isDate = value.IsDateTime || (value.IsNumber && (use1904DateSystem || value.GetNumber() >= 0) &&
                                              ((XLCell)cell).GetFormat().NumberFormat.GetNumberDataType() == XLDataType.DateTime);
            if (!isDate)
                return false;

            // A DateTime can't have the day 1900-02-29 of Excel or a date after the year 9999.
            return value.TryConvert(out date, use1904DateSystem);
        }

        private static bool Uses1904DateSystem(IXLCell cell) => ((XLCell)cell).Worksheet.Workbook.Use1904DateSystem;

        /// <summary>
        /// Gets the number of the cell that a filter compares, in the date system of the workbook. The calculation of a formula
        /// gives a serial date of this date system.
        /// </summary>
        internal static bool TryGetNumber(IXLCell cell, out double number)
        {
            var value = cell.CachedValue;
            number = value.IsUnifiedNumber ? value.GetUnifiedNumber(Uses1904DateSystem(cell)) : default;
            return value.IsUnifiedNumber;
        }

        /// <summary>
        /// Gets the first date and time of the date group. Two dates in the same group have the same start.
        /// </summary>
        internal static DateTime GetGroupStart(DateTime date, XLDateTimeGrouping dateTimeGrouping)
        {
            return dateTimeGrouping switch
            {
                XLDateTimeGrouping.Year => new DateTime(date.Year, 1, 1),
                XLDateTimeGrouping.Month => new DateTime(date.Year, date.Month, 1),
                XLDateTimeGrouping.Day => date.Date,
                XLDateTimeGrouping.Hour => date.AddTicks(-(date.Ticks % TimeSpan.TicksPerHour)),
                XLDateTimeGrouping.Minute => date.AddTicks(-(date.Ticks % TimeSpan.TicksPerMinute)),
                _ => date.AddTicks(-(date.Ticks % TimeSpan.TicksPerSecond)),
            };
        }

        private static bool ContentMatches(IXLCell cell, string filterValue)
        {
            return ContentComparer.Equals(GetContent(cell), filterValue);
        }

        /// <summary>
        /// Gets the text of the cell that a filter compares with a filter value.
        /// </summary>
        internal static string GetContent(IXLCell cell)
        {
            // IXLCell.GetFormattedString() could trigger formula evaluation.
            return ((XLCell)cell).GetFormattedString(cell.CachedValue);
        }

        private static bool CustomFilterSatisfied(IXLCell cell, XLFilterOperator op, XLCellValue filterValue, StringComparer textComparer)
        {
            var cellValue = cell.CachedValue;

            // Blanks are rather strange case. Excel parsing logic for custom filter value into
            // XLCellValue is very inconsistent. E.g. 'does not equal' for empty string ignores
            // blanks and empty strings.
            // For custom compare filters, blank never matches.
            if (cellValue.IsBlank || filterValue.IsBlank)
                return false;

            if (cellValue.Type != filterValue.Type)
            {
                // Types are different, but could still be unified numbers and thus comparable.
                if (!(cellValue.IsUnifiedNumber && filterValue.IsUnifiedNumber))
                    return false;
            }

            // Note that custom filter even error values, basically everything as a number.
            var use1904DateSystem = Uses1904DateSystem(cell);
            var comparison = cellValue.Type switch
            {
                XLDataType.Text => textComparer.Compare(cellValue.GetText(), filterValue.GetText()),
                XLDataType.Boolean => cellValue.GetBoolean().CompareTo(filterValue.GetBoolean()),
                XLDataType.Error => cellValue.GetError().CompareTo(filterValue.GetError()),
                _ => cellValue.GetUnifiedNumber(use1904DateSystem).CompareTo(filterValue.GetUnifiedNumber(use1904DateSystem))
            };

            // !!! Deviation from Excel !!!
            // Excel interprets custom filter with `equal` operator (and *only* equal operator) as
            // comparison of formatted string of a cell value with wildcard represented by custom
            // value filter value.
            // We do the sane thing and compare them for equality, so $10 is equal to 10.
            return op switch
            {
                XLFilterOperator.LessThan => comparison < 0,
                XLFilterOperator.EqualOrLessThan => comparison <= 0,
                XLFilterOperator.Equal => comparison == 0,
                XLFilterOperator.NotEqual => comparison != 0,
                XLFilterOperator.EqualOrGreaterThan => comparison >= 0,
                XLFilterOperator.GreaterThan => comparison > 0,
                _ => throw new NotSupportedException(),
            };
        }

        internal static XLFilter CreateTopBottom(bool takeTop, int percentsOrItemCount)
        {
            bool TopFilter(IXLCell cell, XLFilterColumn filterColumn)
            {
                return TryGetNumber(cell, out var number) && number >= filterColumn.TopBottomFilterValue;
            }
            bool BottomFilter(IXLCell cell, XLFilterColumn filterColumn)
            {
                return TryGetNumber(cell, out var number) && number <= filterColumn.TopBottomFilterValue;
            }

            return new XLFilter
            {
                Value = percentsOrItemCount,
                Operator = XLFilterOperator.Equal,
                Connector = XLConnector.Or,
                Condition = takeTop ? TopFilter : BottomFilter,
            };
        }

        internal static XLFilter CreateAverage(double initialAverage, bool aboveAverage)
        {
            bool AboveAverage(IXLCell cell, XLFilterColumn filterColumn)
            {
                return TryGetNumber(cell, out var number) && number > filterColumn.DynamicValue;
            }
            bool BelowAverage(IXLCell cell, XLFilterColumn filterColumn)
            {
                return TryGetNumber(cell, out var number) && number < filterColumn.DynamicValue;
            }

            return new XLFilter
            {
                Value = initialAverage,
                Operator = XLFilterOperator.Equal,
                Connector = XLConnector.Or,
                Condition = aboveAverage ? AboveAverage : BelowAverage,
            };
        }
    }
}
