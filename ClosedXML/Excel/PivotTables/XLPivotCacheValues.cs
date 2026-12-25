using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.Cells;
using ClosedXML.Extensions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel
{
    /// <summary>
    /// All values of a cache field for a pivot table.
    /// </summary>
    internal class XLPivotCacheValues
    {
        private readonly XLPivotCacheSharedItems _sharedItems;

        private readonly List<XLPivotCacheValue> _values;

        private readonly List<string> _stringStorage;

        private bool _containsBlank;

        private bool _containsNumber;

        private double? _minValue;

        private double? _maxValue;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsInteger"/>
        private bool _containsInteger;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsString"/>
        private bool _containsString;

        /// <inheritdoc cref="XLPivotCacheValuesStats.LongText"/>
        private bool _longText;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsDate"/>
        private bool _containsDate;

        private long? _minDateTicks;

        private long? _maxDateTicks;

        /// <inheritdoc cref="XLPivotCacheValuesStats.ContainsNonDate"/>
        private bool _containsNonDate;

        /// <summary>
        /// The number of the first records that have a shared item for their value. The next records can also have one.
        /// </summary>
        private int _recordsWithSharedItem;

        /// <summary>
        /// Can an old ClosedXML version have written the field? It wrote a shared item for each value, and each shared item before
        /// 1900-03-01 was one day too late. Excel wrote the field if a record has the index of a shared item.
        /// </summary>
        private bool _canHaveLateDates;

        /// <param name="valueSlice">The values of the sheet.</param>
        /// <param name="column">The column of the field in the sheet.</param>
        /// <param name="firstRow">The row of the first record.</param>
        /// <param name="lastRow">The row of the last record.</param>
        internal XLPivotCacheValues(ValueSlice valueSlice, int column, int firstRow, int lastRow)
        {
            _sharedItems = new XLPivotCacheSharedItems();
            _values = new List<XLPivotCacheValue>();
            _stringStorage = new List<string>();

            Initialize(valueSlice, column, firstRow, lastRow);
        }

        internal XLPivotCacheValues(XLPivotCacheSharedItems sharedItems, XLPivotCacheValuesStats stats)
        {
            _sharedItems = sharedItems;
            _values = new List<XLPivotCacheValue>();
            _stringStorage = new List<string>();

            // Have a separate fields instead of one large struct. That way,
            // the flags are more easily set when record values are being added.
            _containsBlank = stats.ContainsBlank;
            _containsNumber = stats.ContainsNumber;
            _containsInteger = stats.ContainsInteger;
            _minValue = stats.MinValue;
            _maxValue = stats.MaxValue;
            _containsString = stats.ContainsString;
            _longText = stats.LongText;
            _containsDate = stats.ContainsDate;
            _minDateTicks = stats.MinDate?.Ticks;
            _maxDateTicks = stats.MaxDate?.Ticks;
            _containsNonDate = stats.ContainsNonDate;
            _canHaveLateDates = sharedItems is { Count: > 0, HasElements: false };
        }

        private XLPivotCacheValues(XLPivotCacheValues original, XLWorkbookStyles targetStyles)
            : this(original._sharedItems.Copy(), original.Stats)
        {
            _values.AddRange(original._values);
            _recordsWithSharedItem = original._recordsWithSharedItem;
            _canHaveLateDates = original._canHaveLateDates;
            _stringStorage.AddRange(original._stringStorage);
            Formula = original.Formula;
            IsDatabaseField = original.IsDatabaseField;
            FieldGroupXml = original.FieldGroupXml;
            OtherContent = original.OtherContent;
            if (original.NumberFormatValue is { } numberFormat)
                NumberFormatValue = targetStyles.RegisterNumberFormat(numberFormat);
        }

        internal XLPivotCacheValuesStats Stats
        {
            get
            {
                DateTime? minDate = _containsDate && _minDateTicks is not null ? new DateTime(_minDateTicks.Value) : null;
                DateTime? maxDate = _containsDate && _maxDateTicks is not null ? new DateTime(_maxDateTicks.Value) : null;

                return new XLPivotCacheValuesStats(
                    _containsBlank,
                    _containsNumber,
                    _containsInteger,
                    _minValue,
                    _maxValue,
                    _containsString,
                    _longText,
                    _containsDate,
                    minDate,
                    maxDate,
                    _containsNonDate);
            }
        }

        /// <summary>
        /// The formula of a calculated field. Null, if the field is not a calculated field.
        /// </summary>
        internal string? Formula { get; init; }

        /// <summary>
        /// True, if each record has a value for the field. A calculated field and a group field
        /// are not database fields. The records have no values for them.
        /// </summary>
        internal bool IsDatabaseField { get; init; } = true;

        /// <summary>
        /// The XML of the <c>fieldGroup</c> element of the field. ClosedXML does not use the groups,
        /// but it writes the element back on save. Null, if the field has no groups.
        /// </summary>
        internal string? FieldGroupXml { get; init; }

        /// <summary>
        /// The number format of the items of the field. Null, if the file has no <c>numFmtId</c> or the id has no format in the
        /// styles.
        /// </summary>
        internal XLNumberFormat? NumberFormatValue { get; init; }

        /// <summary>
        /// The attributes and the elements of the field that ClosedXML does not use, for example of a field from a database or
        /// from OLAP data. The save writes them back. Null, if the field has none. The copies of a cache share the element, so
        /// do not change it.
        /// </summary>
        internal CacheField? OtherContent { get; init; }

        /// <summary>
        /// Get the part of <see cref="OtherContent"/> that stays after a refresh from a range or a table. <c>caption</c>
        /// belongs to the field, and <c>numFmtId</c> is an id without a format. The other content describes the old source or
        /// the old items:
        /// <list type="bullet">
        ///   <item><c>sqlType</c>, <c>serverField</c> and <c>uniqueList</c> describe a column of a database.</item>
        ///   <item><c>hierarchy</c>, <c>level</c>, <c>propertyName</c>, <c>memberPropertyField</c>, <c>mappingCount</c> and
        ///     <c>mpMap</c> describe OLAP data.</item>
        ///   <item>The extension list can have names of the old items.</item>
        /// </list>
        /// </summary>
        internal CacheField? GetOtherContentAfterRefresh()
        {
            if (OtherContent is not { } content || (content.Caption is null && content.NumberFormatId is null))
                return null;

            // The conversion of a null text gives an empty attribute.
            return new CacheField
            {
                Caption = content.Caption?.Value is { } caption ? new StringValue(caption) : null,
                NumberFormatId = content.NumberFormatId?.Value
            };
        }

        /// <summary>
        /// True, if ClosedXML can read and add pivot field items of the field. An item of a field
        /// with groups can be an index into the group items, and ClosedXML doesn't read the
        /// group items. A new shared item of a field with groups makes the groups incorrect.
        /// </summary>
        internal bool SupportsItems => IsDatabaseField && FieldGroupXml is null;

        /// <summary>
        /// Throw <see cref="NotSupportedException"/>, if ClosedXML can't use pivot field items of the field.
        /// </summary>
        internal void ThrowIfItemsNotSupported()
        {
            if (!SupportsItems)
                throw new NotSupportedException("ClosedXML doesn't support items of a calculated field or a field with groups.");
        }

        internal int Count => _values.Count;

        internal int SharedCount => _sharedItems.Count;

        internal XLPivotCacheSharedItems SharedItems => _sharedItems;

        /// <summary>
        /// Create a copy for a workbook with the <paramref name="targetStyles"/>.
        /// </summary>
        internal XLPivotCacheValues Copy(XLWorkbookStyles targetStyles) => new(this, targetStyles);

        internal void AddMissing()
        {
            _values.Add(XLPivotCacheValue.ForMissing());
            _containsBlank = true;
        }

        internal void AddNumber(double number)
        {
            _values.Add(XLPivotCacheValue.ForNumber(number));
            AdjustStats(number);
        }

        internal void AddBoolean(bool boolean)
        {
            _values.Add(XLPivotCacheValue.ForBoolean(boolean));

            // [MS-OI29500]: In Office, boolean and error are considered strings in the context of the containsString attribute.
            _containsString = true;
            _containsNonDate = true;
        }

        internal void AddError(XLError error)
        {
            _values.Add(XLPivotCacheValue.ForError(error));

            // [MS-OI29500]: In Office, boolean and error are considered strings in the context of the containsString attribute.
            _containsString = true;
            _containsNonDate = true;
        }

        internal void AddString(string text)
        {
            _values.Add(XLPivotCacheValue.ForText(text, _stringStorage));
            AdjustStats(text);
        }

        internal void AddDateTime(DateTime dateTime)
        {
            _values.Add(XLPivotCacheValue.ForDateTime(dateTime));
            AdjustStats(dateTime);
        }

        internal void AddIndex(uint index)
        {
            if (index >= _sharedItems.Count)
                throw new ArgumentException("Index is referencing non-existent shared item.");

            _values.Add(XLPivotCacheValue.ForIndex(index));
            _canHaveLateDates = false;

            // Get value referenced by added index value, so stats can be updated.
            var cacheValue = _sharedItems.GetValue(index);
            switch (cacheValue.Type)
            {
                case XLPivotCacheValueType.Missing:
                    _containsBlank = true;
                    break;
                case XLPivotCacheValueType.Number:
                    AdjustStats(cacheValue.GetNumber());
                    break;
                case XLPivotCacheValueType.Boolean:
                case XLPivotCacheValueType.Error:
                    _containsString = true;
                    _containsNonDate = true;
                    break;
                case XLPivotCacheValueType.String:
                    AdjustStats(_sharedItems.GetStringValue(index));
                    break;
                case XLPivotCacheValueType.DateTime:
                    AdjustStats(cacheValue.GetDateTime());
                    break;
                default:
                    throw new NotSupportedException();
            }
        }

        internal XLPivotCacheValue GetValue(int recordIdx)
        {
            return _values[recordIdx];
        }

        internal string GetText(XLPivotCacheValue value)
        {
            Debug.Assert(value.Type == XLPivotCacheValueType.String);
            return value.GetText(_stringStorage);
        }

        internal void AllocateCapacity(int recordCount)
        {
            _values.Capacity = recordCount;
        }

        internal IEnumerable<XLCellValue> GetCellValues()
        {
            foreach (var value in _values)
            {
                yield return value.GetCellValue(_stringStorage, _sharedItems);
            }
        }

        /// <summary>
        /// Get or add a value to the shared items. Throw, if value is not in items.
        /// </summary>
        /// <returns>Index in shared items.</returns>
        internal int GetOrAddSharedItem(XLCellValue value)
        {
            var candidates = GetCandidates(value);
            foreach (var candidate in candidates)
            {
                var sharedItemsIndex = _sharedItems.IndexOf(candidate);
                if (sharedItemsIndex >= 0)
                    return sharedItemsIndex;
            }

            // Not in shared items, make sure it actually is present.
            foreach (var candidate in candidates)
            {
                if (!ContainsRecord(candidate))
                    continue;

                _sharedItems.Add(candidate);
                return _sharedItems.Count - 1;
            }

            throw new ArgumentException($"Value '{value}' not among cache field values.");
        }

        /// <summary>
        /// Get the values of the field that can mean the <paramref name="value"/>. The best one is first.
        /// </summary>
        private List<XLCellValue> GetCandidates(XLCellValue value)
        {
            if (!value.IsDateTime && !value.IsTimeSpan)
                return [value];

            // The pivot cache has a time as a date.
            var pivotDate = XLPivotCacheValue.ToPivotDate(value);
            var candidates = new List<XLCellValue> { XLPivotCacheValue.FromPivotDate(pivotDate) };

            // A user can use the date 1899-12-30T14:30 of the file for the time 14:30.
            var isFileDate = value.IsDateTime && value.GetUnifiedNumber() < 0;
            if (isFileDate || (_canHaveLateDates && XLPivotCacheValue.ForDateTime(pivotDate).CanBeLate))
                candidates.Add(XLPivotCacheValue.FromPivotDate(pivotDate.AddDays(1)));

            return candidates;
        }

        /// <summary>
        /// Correct the dates of an old ClosedXML version after the load of the records. The old version wrote the time 14:30 as
        /// 1899-12-30T14:30 to the records, but as 1899-12-31T14:30 to the shared items. Without a time, both dates are equal. Then
        /// <see cref="GetSharedValues"/> finds the difference.
        /// </summary>
        internal void CorrectLateDates()
        {
            if (!_canHaveLateDates)
                return;

            var sharedDates = _sharedItems.GetEarlyDates().ToHashSet();
            if (sharedDates.Count == 0)
                return;

            var recordDates = _values
                .Where(static value => value.CanBeLate)
                .Select(static value => value.GetDateTime())
                .ToHashSet();
            if (recordDates.IsSubsetOf(sharedDates) || !recordDates.All(date => sharedDates.Contains(date) || sharedDates.Contains(date.AddDays(1))))
                return;

            _sharedItems.MoveEarlyDates();
            _canHaveLateDates = false;

            // The records with a date and not a time have the same error as the shared items.
            sharedDates = _sharedItems.GetEarlyDates().ToHashSet();
            _minDateTicks = null;
            _maxDateTicks = null;
            for (var i = 0; i < _values.Count; ++i)
            {
                if (_values[i].CanBeLate && _values[i].GetDateTime() is var date && !sharedDates.Contains(date))
                    _values[i] = XLPivotCacheValue.ForDateTime(date.AddDays(-1));

                if (_values[i].Type == XLPivotCacheValueType.DateTime)
                    AdjustStats(_values[i].GetDateTime());
            }
        }

        /// <summary>
        /// Get the values of the shared items for a comparison with the <paramref name="newValues"/> of the same field. The values from
        /// an old ClosedXML version can be one day too late. They are, if more of them are equal to a new value one day earlier.
        /// </summary>
        internal IEnumerable<XLCellValue> GetSharedValues(XLPivotCacheValues newValues)
        {
            if (_canHaveLateDates && this != newValues)
            {
                var newDates = newValues._sharedItems.GetEarlyDates().ToHashSet();
                var dates = _sharedItems.GetEarlyDates().ToList();
                if (dates.Count(date => newDates.Contains(date.AddDays(-1))) > dates.Count(newDates.Contains))
                    return _sharedItems.CopyWithEarlierDates().GetCellValues();
            }

            return _sharedItems.GetCellValues();
        }

        /// <summary>
        /// Add a shared item for each value of the records that has none. A loaded field can have such values. An example is a field with
        /// numbers that no pivot table has on an axis.
        /// </summary>
        /// <returns>Does the field have new shared items?</returns>
        internal bool AddSharedItemsOfRecords()
        {
            if (_recordsWithSharedItem == _values.Count)
                return false;

            var oldCount = _sharedItems.Count;
            var uniqueItems = new HashSet<XLCellValue>(_sharedItems.GetCellValues(), XLCellValueComparer.OrdinalIgnoreCase);
            for (; _recordsWithSharedItem < _values.Count; ++_recordsWithSharedItem)
            {
                var record = _values[_recordsWithSharedItem];
                if (record.Type == XLPivotCacheValueType.Index)
                    continue;

                var value = record.GetCellValue(_stringStorage, _sharedItems);
                if (uniqueItems.Add(value))
                    _sharedItems.Add(value);
            }

            return _sharedItems.Count > oldCount;
        }

        /// <summary>
        /// Is among the <c>value</c> among values of the record.
        /// </summary>
        private bool ContainsRecord(XLCellValue value)
        {
            for (var index = 0; index < _values.Count; ++index)
            {
                var recordValue = GetValue(index);
                var cacheValue = recordValue.GetCellValue(_stringStorage, _sharedItems);
                if (XLCellValueComparer.OrdinalIgnoreCase.Equals(cacheValue, value))
                    return true;
            }

            return false;
        }

        private void Initialize(ValueSlice valueSlice, int column, int firstRow, int lastRow)
        {
            var uniqueItems = new HashSet<XLCellValue>(XLCellValueComparer.OrdinalIgnoreCase);
            for (var row = firstRow; row <= lastRow; ++row)
            {
                var value = valueSlice.GetCellValue(new Point(row, column));

                // A file has one text for some errors. The shared items must be different.
                if (value.IsError)
                    value = value.GetError().ToFileError();

                // A date and a time with the same number are one value of the pivot cache.
                var pivotDate = default(DateTime);
                if (value.IsDateTime || value.IsTimeSpan)
                {
                    pivotDate = XLPivotCacheValue.ToPivotDate(value);
                    value = XLPivotCacheValue.FromPivotDate(pivotDate);
                }

                // Add to shared items first, because value can be an index to shared items.
                if (uniqueItems.Add(value))
                    _sharedItems.Add(value);

                switch (value.Type)
                {
                    case XLDataType.Blank:
                        AddMissing();
                        break;
                    case XLDataType.Boolean:
                        AddBoolean(value.GetBoolean());
                        break;
                    case XLDataType.Number:
                        AddNumber(value.GetNumber());
                        break;
                    case XLDataType.Text:
                        AddString(value.GetText());
                        break;
                    case XLDataType.Error:
                        AddError(value.GetError());
                        break;
                    case XLDataType.DateTime:
                        AddDateTime(pivotDate);
                        break;
                    default:
                        throw new UnreachableException();
                }
            }

            _recordsWithSharedItem = _values.Count;
        }

        [SuppressMessage("ReSharper", "CompareOfFloatsByEqualityOperator", Justification = "double.IsInteger() in NET7 uses same method.")]
        private void AdjustStats(double number)
        {
            // containsInt is true only if all numbers are integers.
            _containsInteger =
                // First ever number is an integer.
                (!_containsNumber && number == Math.Truncate(number))
                ||
                // Subsequent number is an integer.
                (_containsInteger && number == Math.Truncate(number));
            _containsNumber = true;
            _containsNonDate = true;
            _minValue = _minValue is null ? number : Math.Min(_minValue.Value, number);
            _maxValue = _maxValue is null ? number : Math.Max(_maxValue.Value, number);
        }

        private void AdjustStats(string text)
        {
            _containsString = true;
            _containsNonDate = true;
            _longText = _longText || text.Length > 255;
        }

        private void AdjustStats(DateTime dateTime)
        {
            _containsDate = true;
            var dateTicks = dateTime.Ticks;
            _minDateTicks = _minDateTicks is null ? dateTicks : Math.Min(_minDateTicks.Value, dateTicks);
            _maxDateTicks = _maxDateTicks is null ? dateTicks : Math.Max(_maxDateTicks.Value, dateTicks);
        }
    }
}
