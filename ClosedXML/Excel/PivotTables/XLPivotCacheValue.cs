using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    /// <summary>
    /// Represents a single value in a pivot cache record.
    /// </summary>
    internal readonly struct XLPivotCacheValue
    {
        /// <summary>
        /// A memory used to hold value of a <see cref="Type"/>. Its
        /// interpretation depends on the type. It doesn't hold value
        /// for strings directly, because GC doesn't allow aliasing
        /// same 8 bytes for number or references. For strings, it contains
        /// an index to a string storage array that is stored separately.
        /// </summary>
        private readonly double _value;

        /// <summary>
        /// The date of the number 0 in a pivot cache.
        /// </summary>
        private static readonly DateTime BaseDate = new(1899, 12, 30);

        /// <summary>
        /// The first date that has the same number in a pivot cache and in a cell. A cell counts the day 1900-02-29, but a pivot cache
        /// does not.
        /// </summary>
        private static readonly DateTime FirstCommonDate = new(1900, 3, 1);

        /// <summary>
        /// The first date that a cell value accepts. A file can have an earlier date, for example 0001-01-01.
        /// </summary>
        private static readonly DateTime FirstCellDate = new(100, 1, 1);

        /// <summary>
        /// The numbers of the dates before <see cref="FirstCellDate"/> are lower. The numbers of all other dates are higher.
        /// </summary>
        private const double FirstCellNumber = -657436;

        private XLPivotCacheValue(XLPivotCacheValueType type, double value)
        {
            Type = type;
            _value = value;
        }

        internal XLPivotCacheValueType Type { get; }

        internal static XLPivotCacheValue ForMissing()
        {
            return new XLPivotCacheValue(XLPivotCacheValueType.Missing, 0);
        }

        internal static XLPivotCacheValue ForNumber(double number)
        {
            if (double.IsNaN(number) || double.IsInfinity(number))
                throw new ArgumentOutOfRangeException();

            return new XLPivotCacheValue(XLPivotCacheValueType.Number, number);
        }

        internal static XLPivotCacheValue ForBoolean(bool boolean)
        {
            return new XLPivotCacheValue(XLPivotCacheValueType.Boolean, boolean ? 1 : 0);
        }

        internal static XLPivotCacheValue ForError(XLError error)
        {
            return new XLPivotCacheValue(XLPivotCacheValueType.Error, (int)error);
        }

        internal static XLPivotCacheValue ForText(string text, List<string> storage)
        {
            var index = storage.Count;
            storage.Add(text);
            return new XLPivotCacheValue(XLPivotCacheValueType.String, BitConverter.Int64BitsToDouble(index));
        }

        internal static XLPivotCacheValue ForText(string text, Dictionary<string, int> stringMap, List<string> storage)
        {
            if (!stringMap.TryGetValue(text, out var index))
            {
                index = storage.Count;
                storage.Add(text);
                stringMap.Add(text, index);
                return new XLPivotCacheValue(XLPivotCacheValueType.String, BitConverter.Int64BitsToDouble(index));
            }

            return new XLPivotCacheValue(XLPivotCacheValueType.String, BitConverter.Int64BitsToDouble(index));
        }

        /// <summary>
        /// Get the item of a pivot cache for the value of a cell. A date and a time with the same number are one item.
        /// </summary>
        /// <param name="value">The value of a cell or the date of a file.</param>
        /// <param name="pivotDate">The date in the pivot cache, if the item is a date.</param>
        internal static XLCellValue ToItem(XLCellValue value, out DateTime pivotDate)
        {
            pivotDate = default;
            if (value.IsTimeSpan && !XLHelper.IsValidOADateNumber(value.GetUnifiedNumber()))
                return value.GetUnifiedNumber(); // The elapsed time is too long for a date.

            if (!value.IsDateTime && !value.IsTimeSpan)
                return value;

            pivotDate = ToPivotDate(value);
            return FromPivotDate(pivotDate);
        }

        /// <summary>
        /// Convert a date or a time of a cell to the date in a pivot cache. Excel adds the number of the cell to 1899-12-30. For example,
        /// the time 14:30 is 1899-12-30T14:30, and the date 1900-01-01 with the number 1 is 1899-12-31.
        /// </summary>
        internal static DateTime ToPivotDate(XLCellValue value)
        {
            // Excel has no dates with a negative number. Such a date is a date of the pivot cache.
            var number = value.GetUnifiedNumber();
            if (value.IsDateTime && number < 0)
            {
                if (number >= FirstCellNumber)
                    return value.GetDateTime();

                number += 2;
            }

            return BaseDate.AddMilliseconds(Math.Round(number * TimeSpan.MillisecondsPerDay));
        }

        /// <summary>
        /// Convert a date in a pivot cache to the date of a cell. The result is the opposite of <see cref="ToPivotDate"/>, but a pivot
        /// cache does not know if the cell has a date or a time. A date before 1899-12-30 does not change.
        /// </summary>
        internal static XLCellValue FromPivotDate(DateTime pivotDate)
        {
            // The number must be different from the numbers of the other dates. Their time of day makes a negative number lower.
            if (pivotDate < FirstCellDate)
                return XLCellValue.FromSerialDateTime((pivotDate - BaseDate).ToSerialDateTime() - 2);

            if (pivotDate < BaseDate || pivotDate >= FirstCommonDate)
                return pivotDate;

            // The value must be equal to the value of a cell with the same date. A DateTime can't have the day 1900-02-29.
            return pivotDate.AddDays(1) < FirstCommonDate
                ? pivotDate.AddDays(1)
                : XLCellValue.FromSerialDateTime((pivotDate - BaseDate).ToSerialDateTime());
        }

        /// <summary>
        /// Can an old ClosedXML version have written the value one day too late? It did this for the shared items before 1900-03-01. A
        /// file can also have the first date of <see cref="DateTime"/>, and this date has no earlier day.
        /// </summary>
        internal bool CanBeLate => Type == XLPivotCacheValueType.DateTime && GetDateTime() is var date && date < FirstCommonDate && date.Year > 1;

        /// <summary>
        /// Create a value for a date.
        /// </summary>
        /// <param name="dateTime">The date in the file. For the value of a cell, use <see cref="ToPivotDate"/>.</param>
        internal static XLPivotCacheValue ForDateTime(DateTime dateTime)
        {
            return new XLPivotCacheValue(XLPivotCacheValueType.DateTime, BitConverter.Int64BitsToDouble(dateTime.Ticks));
        }

        internal static XLPivotCacheValue ForIndex(uint index)
        {
            return new XLPivotCacheValue(XLPivotCacheValueType.Index, BitConverter.Int64BitsToDouble(index));
        }

        internal XLCellValue GetCellValue(List<string> stringStorage, XLPivotCacheSharedItems sharedItems)
        {
            switch (Type)
            {
                case XLPivotCacheValueType.Missing:
                    return Blank.Value;

                case XLPivotCacheValueType.Number:
                    return _value;

                case XLPivotCacheValueType.Boolean:
                    return _value != 0;

                case XLPivotCacheValueType.Error:
                    return (XLError)_value;

                case XLPivotCacheValueType.String:
                    return GetText(stringStorage);

                case XLPivotCacheValueType.DateTime:
                    return FromPivotDate(GetDateTime());

                case XLPivotCacheValueType.Index:
                    var intIndex = unchecked((uint)BitConverter.DoubleToInt64Bits(_value));
                    return sharedItems[intIndex];

                default:
                    throw new NotSupportedException();
            }
        }

        internal double GetNumber() => _value;

        internal Boolean GetBoolean()
        {
            return _value != 0;
        }

        internal XLError GetError()
        {
            return (XLError)_value;
        }

        internal string GetText(IReadOnlyList<string> stringStorage)
        {
            var stringIndex = unchecked((int)BitConverter.DoubleToInt64Bits(_value));
            return stringStorage[stringIndex];
        }

        /// <summary>
        /// Get the date in the file.
        /// </summary>
        internal DateTime GetDateTime()
        {
            var ticks = BitConverter.DoubleToInt64Bits(_value);
            return new DateTime(ticks);
        }

        internal uint GetIndex()
        {
            return unchecked((uint)BitConverter.DoubleToInt64Bits(_value));
        }
    }
}
