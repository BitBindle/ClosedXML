using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ClosedXML.Excel.Cells;
using DocumentFormat.OpenXml;

namespace ClosedXML.Excel
{
    /// <summary>
    /// <para>
    /// A list of <see cref="XLPivotCacheValue"/> in the pivot table cache
    /// definition. Generally, it contains all strings of the field records
    /// (record just indexes them through <see cref="XLPivotCacheValueType.Index"/>)
    /// and also values used directly in pivot table (e.g. filter field reference
    /// the table definition, not record).
    /// </para>
    /// <para>
    /// Shared items can't contain <see cref="XLPivotCacheValueType.Index"/>.
    /// </para>
    /// </summary>
    internal class XLPivotCacheSharedItems
    {
        private readonly List<XLPivotCacheValue> _values = new();

        /// <summary>
        /// Storage of strings to save 8 bytes per <c>XLPivotCacheValue</c>
        /// (reference can't be aliased with a number).
        /// </summary>
        private readonly List<string> _stringStorage = new();

        /// <summary>
        /// The elements of the items that have more than a value. The key is the index of the item.
        /// </summary>
        private Dictionary<int, OpenXmlElement>? _elements;

        internal XLCellValue this[uint index] => GetValue(index).GetCellValue(_stringStorage, this);

        internal int Count => _values.Count;

        internal XLPivotCacheSharedItems Copy()
        {
            var copy = new XLPivotCacheSharedItems();
            copy._values.AddRange(_values);
            copy._stringStorage.AddRange(_stringStorage);

            // The copies never change the elements, so they can share them.
            if (_elements is not null)
                copy._elements = new Dictionary<int, OpenXmlElement>(_elements);

            return copy;
        }

        /// <summary>
        /// Keep the element of the last item from the file, because the item has content that ClosedXML does not use, for example
        /// <c>u</c> for an item that no record uses. The save writes the element back.
        /// </summary>
        internal void SetLastElement(OpenXmlElement element)
        {
            _elements ??= new Dictionary<int, OpenXmlElement>();
            _elements[_values.Count - 1] = element;
        }

        /// <summary>
        /// Get the element of an item from the file. Do not change it.
        /// </summary>
        /// <returns>The element, or null if the item has only a value.</returns>
        internal OpenXmlElement? GetElement(int index) => _elements?.GetValueOrDefault(index);

        internal void Add(XLCellValue value)
        {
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
                case XLDataType.TimeSpan:
                    AddDateTime(XLPivotCacheValue.ToPivotDate(value));
                    break;
                default:
                    throw new UnreachableException();
            }
        }

        internal void AddMissing()
        {
            _values.Add(XLPivotCacheValue.ForMissing());
        }

        internal void AddNumber(double number)
        {
            _values.Add(XLPivotCacheValue.ForNumber(number));
        }

        internal void AddBoolean(bool boolean)
        {
            _values.Add(XLPivotCacheValue.ForBoolean(boolean));
        }

        internal void AddError(XLError error)
        {
            _values.Add(XLPivotCacheValue.ForError(error));
        }

        internal void AddString(string text)
        {
            // A file can have a text two times, or two texts that differ only in case. The records have the indexes of the items, so the
            // load must keep each item. ClosedXML adds only new texts.
            _values.Add(XLPivotCacheValue.ForText(text, _stringStorage));
        }

        internal void AddDateTime(DateTime dateTime)
        {
            _values.Add(XLPivotCacheValue.ForDateTime(dateTime));
        }

        internal IEnumerable<XLCellValue> GetCellValues()
        {
            foreach (var value in _values)
            {
                yield return value.GetCellValue(_stringStorage, this);
            }
        }

        /// <summary>
        /// Get the dates of the items that can be one day too late.
        /// </summary>
        /// <seealso cref="XLPivotCacheValue.CanBeLate"/>
        internal IEnumerable<DateTime> GetEarlyDates()
        {
            return _values.Where(static value => value.CanBeLate).Select(static value => value.GetDateTime());
        }

        /// <summary>
        /// Create a copy with the correct dates for the items of an old ClosedXML version. The dates are one day too late.
        /// </summary>
        internal XLPivotCacheSharedItems CopyWithEarlierDates()
        {
            var copy = Copy();
            copy.MoveEarlyDates();
            return copy;
        }

        /// <inheritdoc cref="CopyWithEarlierDates"/>
        internal void MoveEarlyDates()
        {
            for (var i = 0; i < _values.Count; ++i)
            {
                if (_values[i].CanBeLate)
                    _values[i] = XLPivotCacheValue.ForDateTime(_values[i].GetDateTime().AddDays(-1));
            }
        }

        /// <summary>
        /// Has an item an element from the file? ClosedXML writes only values, so a different program wrote the items.
        /// </summary>
        internal bool HasElements => _elements is not null;

        internal XLPivotCacheValue GetValue(uint index)
        {
            return _values[checked((int)index)];
        }

        internal string GetStringValue(uint index)
        {
            var value = GetValue(index);
            return value.GetText(_stringStorage);
        }

        /// <summary>
        /// Get index of value or -1 if not among shared items.
        /// </summary>
        internal int IndexOf(XLCellValue value)
        {
            for (var index = 0; index < _values.Count; ++index)
            {
                var sharedValue = _values[index];
                var cacheValue = sharedValue.GetCellValue(_stringStorage, this);
                if (XLCellValueComparer.OrdinalIgnoreCase.Equals(cacheValue, value))
                    return index;
            }

            return -1;
        }
    }
}
