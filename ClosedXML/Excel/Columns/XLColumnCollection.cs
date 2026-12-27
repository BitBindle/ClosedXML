using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    internal class XLColumnsCollection : IDictionary<Int32, XLColumn>
    {
        private readonly Dictionary<Int32, XLColumn> _dictionary = new();

        /// <summary>
        /// The properties of the last columns of the sheet that have no <see cref="XLColumn"/>. The value
        /// is null if the sheet has no such columns. An item of this collection has priority.
        /// </summary>
        public XLColumnTail? Tail { get; set; }

        /// <summary>
        /// Get the format of a column. The value is null if the column has no format.
        /// </summary>
        public XLCellFormatValue? GetFormat(Int32 column)
        {
            if (_dictionary.TryGetValue(column, out var xlColumn))
                return xlColumn.FormatValue;

            return Tail is not null && Tail.Contains(column) ? Tail.FormatValue : null;
        }

        public void ShiftColumnsRight(Int32 startingColumn, Int32 columnsToShift)
        {
            foreach (var co in _dictionary.Keys.Where(k => k >= startingColumn).OrderByDescending(k => k))
            {
                var columnToMove = _dictionary[co];
                _dictionary.Remove(co);
                Int32 newColumnNum = co + columnsToShift;
                if (newColumnNum <= XLHelper.MaxColumnNumber)
                {
                    columnToMove.SetColumnNumber(newColumnNum);
                    _dictionary.Add(newColumnNum, columnToMove);
                }
                else
                {
                    // The sheet counts the outline levels of its columns.
                    columnToMove.OutlineLevel = 0;
                }
            }

            if (Tail is not null && Tail.FirstColumn >= startingColumn)
                MoveTail(Tail, Tail.FirstColumn + columnsToShift);
        }

        /// <summary>
        /// Remove columns and move the columns after them to the left.
        /// </summary>
        public void DeleteColumns(Int32 firstColumn, Int32 numberOfColumns)
        {
            foreach (var column in _dictionary.Keys.Where(k => k >= firstColumn).Order().ToList())
            {
                var newColumn = column - numberOfColumns;
                if (newColumn < firstColumn)
                {
                    Remove(column);
                    continue;
                }

                var columnToMove = _dictionary[column];
                _dictionary.Remove(column);
                _dictionary.Add(newColumn, columnToMove);
                columnToMove.SetColumnNumber(newColumn);
            }

            if (Tail is null)
                return;

            // The last columns of the sheet keep their common properties if the delete removes only a part of them.
            var lastColumn = firstColumn + numberOfColumns - 1;
            if (Tail.FirstColumn > lastColumn)
                Tail.FirstColumn -= numberOfColumns;
            else if (Tail.FirstColumn >= firstColumn && lastColumn == XLHelper.MaxColumnNumber)
                RemoveTail(Tail);
            else if (Tail.FirstColumn > firstColumn)
                Tail.FirstColumn = firstColumn;
        }

        /// <summary>
        /// Remove the <see cref="Tail"/> if a delete covers all its columns. The delete of only a part does not change it.
        /// </summary>
        public void RemoveTailBeforeDelete(IEnumerable<Int32> deletedColumns)
        {
            if (Tail is { } tail && deletedColumns.Where(tail.Contains).Distinct().Count() == XLHelper.MaxColumnNumber - tail.FirstColumn + 1)
                RemoveTail(tail);
        }

        private void MoveTail(XLColumnTail tail, Int32 firstColumn)
        {
            if (firstColumn <= XLHelper.MaxColumnNumber)
                tail.FirstColumn = firstColumn;
            else
                RemoveTail(tail);
        }

        private void RemoveTail(XLColumnTail tail)
        {
            // The sheet counts the outline levels of its columns.
            tail.OutlineLevel = 0;
            Tail = null;
        }

        public void Add(int key, XLColumn value)
        {
            _dictionary.Add(key, value);
        }

        public bool ContainsKey(int key) => _dictionary.ContainsKey(key);

        public ICollection<int> Keys => _dictionary.Keys;

        public bool Remove(int key)
        {
            if (!_dictionary.Remove(key, out var column))
                return false;

            // The sheet counts the outline levels of its columns.
            column.OutlineLevel = 0;
            return true;
        }
        
        public bool TryGetValue(int key, [MaybeNullWhen(false)] out XLColumn value)
        {
            return _dictionary.TryGetValue(key, out value);
        }

        public ICollection<XLColumn> Values => _dictionary.Values;

        public XLColumn this[int key]
        {
            get => _dictionary[key];
            set => _dictionary[key] = value;
        }

        public void Add(KeyValuePair<int, XLColumn> item)
        {
            _dictionary.Add(item.Key, item.Value);
        }

        public void Clear()
        {
            // The sheet counts the outline levels of its columns.
            foreach (var column in _dictionary.Values)
                column.OutlineLevel = 0;

            _dictionary.Clear();
            if (Tail is not null)
                RemoveTail(Tail);
        }

        public bool Contains(KeyValuePair<int, XLColumn> item)
        {
            return _dictionary.Contains(item);
        }

        public void CopyTo(KeyValuePair<int, XLColumn>[] array, int arrayIndex)
        {
            throw new NotImplementedException();
        }

        public int Count => _dictionary.Count;

        public bool IsReadOnly => false;

        public bool Remove(KeyValuePair<int, XLColumn> item)
        {
            return _dictionary.Remove(item.Key);
        }

        public IEnumerator<KeyValuePair<int, XLColumn>> GetEnumerator() => _dictionary.GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => _dictionary.GetEnumerator();

        public void RemoveAll(Func<XLColumn, Boolean> predicate)
        {
            _dictionary.RemoveAll(predicate);
        }
    }
}
