using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Ranges.Index;

namespace ClosedXML.Excel
{
    internal class XLRanges : IXLRanges, IEnumerable<XLRange>
    {
        private readonly XLWorkbook _workbook;

        /// <summary>
        /// The collection calls it with the area of each added and removed range.
        /// </summary>
        private readonly Action<Area>? _onChanged;

        /// <summary>
        /// Normally, XLRanges collection includes ranges from a single worksheet, but not necessarily.
        /// </summary>
        private readonly Dictionary<IXLWorksheet, IXLRangeIndex<XLRange>> _indexes;
        private IEnumerable<XLRange> Ranges => _indexes.Values.SelectMany(index => index.GetAll());

        private IXLRangeIndex<XLRange> GetRangeIndex(IXLWorksheet worksheet)
        {
            if (!_indexes.TryGetValue(worksheet, out var rangeIndex))
            {
                rangeIndex = new XLRangeIndex<XLRange>(worksheet);
                _indexes.Add(worksheet, rangeIndex);
            }

            return rangeIndex;
        }

        public XLRanges(XLWorksheet worksheet, Action<Area>? onChanged = null)
            : this(worksheet.Workbook)
        {
            _onChanged = onChanged;
        }

        public XLRanges(XLWorkbook workbook)
        {
            _workbook = workbook;
            _indexes = new Dictionary<IXLWorksheet, IXLRangeIndex<XLRange>>();
        }

        internal XLCellFormat Format
        {
            get
            {
                var sheet = Ranges.FirstOrDefault()?.Worksheet;
                var areas = Ranges.Select(x => SheetArea.From(x.RangeAddress)).ToArray();
                return XLCellFormat.ForAreas(_workbook, areas, sheet);
            }
        }

        #region IXLRanges Members

        public IXLStyle Style
        {
            get => Format;
            set => Format.SetStyle(value);
        }

        IXLCells IXLRanges.Cells() => Cells();

        public IXLRanges Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            using (ArrayFormulaShiftCheck.BeginClear(Ranges, clearOptions))
                Ranges.ForEach(c => c.Clear(clearOptions));
            return this;
        }

        public void Add(XLRange range)
        {
            // Only a range from the repository of the sheet moves with its cells. The data range of a table is not in it.
            if (range.RangeAddress.IsValid)
                range = range.Worksheet.GetOrCreateRange(range.RangeAddress);

            if (GetRangeIndex(range.Worksheet).Add(range))
            {
                Count++;
                OnChanged(range.RangeAddress);
            }
        }

        public void Add(IXLRangeBase range)
        {
            Add((XLRange)range.AsRange());
        }

        public void Add(IXLCell cell)
        {
            Add(cell.AsRange());
        }

        public bool Remove(IXLRange range)
        {
            if (GetRangeIndex(range.Worksheet).Remove(range.RangeAddress))
            {
                Count--;
                OnChanged(range.RangeAddress);
                return true;
            }

            return false;
        }

        private void OnChanged(IXLRangeAddress address)
        {
            // A delete of all cells of a range makes its address invalid.
            if (address.IsValid)
                _onChanged?.Invoke(Area.FromRangeAddress(address));
        }

        /// <summary>
        /// Removes ranges matching the criteria from the collection, optionally releasing their event handlers.
        /// </summary>
        /// <param name="match">Criteria to filter ranges. Only those ranges that satisfy the criteria will be removed.
        /// Null means the entire collection should be cleared.</param>
        /// <param name="releaseEventHandlers">Specify whether or not should removed ranges be unsubscribed from
        /// row/column shifting events. Until ranges are unsubscribed they cannot be collected by GC.</param>
        public void RemoveAll(Predicate<IXLRange>? match = null, bool releaseEventHandlers = true)
        {
            foreach (var index in _indexes.Values)
            {
                Count -= index.RemoveAll(match ?? (_ => true));
            }

            // The caller can remove many ranges, so don't collect the area of each one.
            _onChanged?.Invoke(Area.Full);
        }

        public int Count { get; private set; }

        public IEnumerator<XLRange> GetEnumerator()
        {
            return Ranges
                .OrderBy(r => r.Worksheet.Position)
                .ThenBy(r => r.RangeAddress.FirstAddress.RowNumber)
                .ThenBy(r => r.RangeAddress.FirstAddress.ColumnNumber)
                .GetEnumerator();
        }

        IEnumerator<IXLRange> IEnumerable<IXLRange>.GetEnumerator()
        {
            return GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        public Boolean Contains(IXLCell cell)
        {
            // A cell write checks the merged ranges. Don't allocate for a sheet without them.
            if (Count == 0)
                return false;

            return GetIntersectedRanges((XLAddress)cell.Address).Any();
        }

        public Boolean Contains(IXLRange range)
        {
            return GetIntersectedRanges((XLRangeAddress)range.RangeAddress)
                .Any(r => r.Contains(range));
        }

        /// <summary>
        /// Filter ranges from a collection that intersect the specified address. Is much more efficient
        /// that using Linq expression .Where().
        /// </summary>
        public IEnumerable<IXLRange> GetIntersectedRanges(IXLRangeAddress rangeAddress)
        {
            var xlRangeAddress = (XLRangeAddress)rangeAddress;
            return GetIntersectedRanges(in xlRangeAddress);
        }

        internal IEnumerable<IXLRange> GetIntersectedRanges(in XLRangeAddress rangeAddress)
        {
            return GetRangeIndex(rangeAddress.Worksheet!)
                .GetIntersectedRanges(rangeAddress);
        }

        /// <summary>
        /// Filter ranges from a collection that intersect the specified address. Is much more efficient
        /// that using Linq expression .Where().
        /// </summary>
        public IEnumerable<IXLRange> GetIntersectedRanges(IXLAddress address)
        {
            var xlAddress = (XLAddress)address;
            return GetIntersectedRanges(in xlAddress);
        }

        internal IEnumerable<IXLRange> GetIntersectedRanges(in XLAddress address)
        {
            var worksheet = address.Worksheet ?? throw new ArgumentException("The address has no worksheet.", nameof(address));
            return GetRangeIndex(worksheet)
                .GetIntersectedRanges(address);
        }

        public IEnumerable<IXLRange> GetIntersectedRanges(IXLCell cell)
        {
            return GetIntersectedRanges(cell.Address);
        }

        public IEnumerable<IXLDataValidation> DataValidation
        {
            get { return Ranges.Select(range => range.GetDataValidation()).OfType<IXLDataValidation>(); }
        }

        public IXLRanges AddToNamed(String rangeName)
        {
            return AddToNamed(rangeName, XLScope.Workbook);
        }

        public IXLRanges AddToNamed(String rangeName, XLScope scope)
        {
            return AddToNamed(rangeName, scope, null);
        }

        public IXLRanges AddToNamed(String rangeName, XLScope scope, String? comment)
        {
            Ranges.ForEach(r => r.AddToNamed(rangeName, scope, comment));
            return this;
        }

        public XLCellValue Value
        {
            set => SetValue(value);
        }

        public IXLRanges SetValue(XLCellValue value)
        {
            // The ranges together must contain all cells of each array formula.
            using (ArrayFormulaShiftCheck.BeginWrite(Ranges))
                Ranges.ForEach(r => r.SetValue(value));

            return this;
        }

        public XLCells Cells()
        {
            var cells = new XLCells(_workbook, false, XLCellsUsedOptions.AllContents);
            foreach (XLRange container in Ranges)
                cells.Add(container.RangeAddress);
            return cells;
        }

        public IXLCells CellsUsed()
        {
            var cells = new XLCells(_workbook, true, XLCellsUsedOptions.AllContents);
            foreach (XLRange container in Ranges)
                cells.Add(container.RangeAddress);
            return cells;
        }

        public IXLCells CellsUsed(XLCellsUsedOptions options)
        {
            var cells = new XLCells(_workbook, true, options);
            foreach (XLRange container in Ranges)
                cells.Add(container.RangeAddress);
            return cells;
        }

        #endregion IXLRanges Members

        public override string ToString()
        {
            String retVal = Ranges.Aggregate(String.Empty, (agg, r) => agg + (r.ToString() + ","));
            if (retVal.Length > 0) retVal = retVal.Substring(0, retVal.Length - 1);
            return retVal;
        }

        public override bool Equals(object? obj)
        {
            return Equals(obj as XLRanges);
        }

        public bool Equals(XLRanges? other)
        {
            if (other == null)
                return false;

            return Ranges.Count() == other.Ranges.Count() &&
                   Ranges.Select(thisRange => Enumerable.Contains(other.Ranges, thisRange)).All(foundOne => foundOne);
        }

        public override int GetHashCode()
        {
            return Ranges.Aggregate(0, (current, r) => current ^ r.GetHashCode());
        }

        public IXLDataValidation CreateDataValidation()
        {
            var firstRange = Ranges.First();
             var dataValidation = firstRange.Worksheet.DataValidations.Create(firstRange.SheetRange);
            foreach (var range in Ranges.Skip(1))
            {
                dataValidation.AddRange(range);
            }

            return dataValidation;
        }

        [Obsolete("Use CreateDataValidation() instead.")]
        public IXLDataValidation SetDataValidation()
        {
            return CreateDataValidation();
        }

        public void Select()
        {
            foreach (var range in this)
                range.Select();
        }

        public IXLRanges Consolidate()
        {
            var engine = new XLRangeConsolidationEngine(_workbook, this);
            return engine.Consolidate();
        }
    }
}
