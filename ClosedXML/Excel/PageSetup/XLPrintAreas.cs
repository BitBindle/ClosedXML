using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    internal class XLPrintAreas : IXLPrintAreas
    {
        List<IXLRange> ranges = new List<IXLRange>();
        private readonly XLWorksheet? worksheet;
        public XLPrintAreas(XLWorksheet? worksheet)
        {
            this.worksheet = worksheet;
        }

        public XLPrintAreas(XLPrintAreas defaultPrintAreas, XLWorksheet? worksheet)
        {
            this.worksheet = worksheet;

            // A shift of cells in one sheet must not change the areas of the other sheet.
            foreach (var address in defaultPrintAreas.ranges.Select(range => range.RangeAddress).Where(address => address.IsValid))
                Add(address.FirstAddress.RowNumber, address.FirstAddress.ColumnNumber, address.LastAddress.RowNumber, address.LastAddress.ColumnNumber);
        }

        /// <summary>
        /// The worksheet of the print areas. The default page setup of a workbook has no worksheet.
        /// </summary>
        private XLWorksheet RequiredWorksheet => worksheet ?? throw new InvalidOperationException("The print areas have no worksheet.");

        public void Clear()
        {
            ranges.Clear();
        }

        internal void RemoveAll(Predicate<IXLRange> predicate)
        {
            ranges.RemoveAll(predicate);
        }

        public void Add(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
        {
            ranges.Add(RequiredWorksheet.Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn));
        }

        public void Add(string rangeAddress)
        {
            ranges.Add(RequiredWorksheet.Range(rangeAddress) ?? throw new ArgumentException($"The range '{rangeAddress}' is not valid.", nameof(rangeAddress)));
        }

        public void Add(string firstCellAddress, string lastCellAddress)
        {
            ranges.Add(RequiredWorksheet.Range(firstCellAddress, lastCellAddress));
        }

        public void Add(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
        {
            ranges.Add(RequiredWorksheet.Range(firstCellAddress, lastCellAddress));
        }

        internal void Replace(XLRange oldRange, XLRange newRange)
        {
            for (var i = 0; i < ranges.Count; ++i)
            {
                if (ReferenceEquals(ranges[i], oldRange))
                    ranges[i] = newRange;
            }
        }

        public IEnumerator<IXLRange> GetEnumerator()
        {
            return ranges.GetEnumerator();
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }
    }
}
