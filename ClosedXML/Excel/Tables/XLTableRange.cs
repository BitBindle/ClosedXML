using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    using System.Linq;

    internal class XLTableRange : XLRange, IXLTableRange
    {
        private readonly XLTable _table;
        private readonly XLRange _range;

        /// <summary>
        /// The fields with a name from a header formula at the first search of a name, or <c>null</c> if the table had none.
        /// </summary>
        private IReadOnlyDictionary<String, XLTableField>? _fieldsFromFormulas;

        public XLTableRange(XLRange range, XLTable table)
            : base(range.RangeAddress, range.Style)
        {
            _table = table;
            _range = range;
        }

        /// <summary>
        /// Gets the position of the field with the name. A read of a row can calculate the workbook, and then a header formula
        /// can give its field a new name. A loop over the rows needs the same column for each row. So the old name also finds
        /// the field, while a formula gives the name.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The table does not have the field.</exception>
        internal Int32 GetFieldIndex(String name)
        {
            _fieldsFromFormulas ??= _table.GetFieldsFromFormulas();
            if (_fieldsFromFormulas?.GetValueOrDefault(name) is { } field && _table.HasNameFromFormula(field))
                return field.Index;

            return _table.GetFieldIndex(name);
        }

        IXLTableRow IXLTableRange.FirstRow()
        {
            return FirstRow();
        }

        IXLTableRow? IXLTableRange.FirstRow(Func<IXLTableRow, Boolean> predicate)
        {
            return FirstRow(predicate);
        }

        public new XLTableRow FirstRow()
        {
            return new XLTableRow(this, _range.FirstRow());
        }

        public XLTableRow? FirstRow(Func<IXLTableRow, Boolean> predicate)
        {
            Int32 rowCount = _range.RowCount();

            for (Int32 ro = 1; ro <= rowCount; ro++)
            {
                var row = new XLTableRow(this, (_range.Row(ro)));
                if (predicate(row)) return row;
            }

            return null;
        }

        IXLTableRow? IXLTableRange.FirstRowUsed(Func<IXLTableRow, Boolean>? predicate)
        {
            return FirstRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        public XLTableRow? FirstRowUsed(Func<IXLTableRow, Boolean>? predicate = null)
        {
            return FirstRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLTableRow? IXLTableRange.FirstRowUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate)
        {
            return FirstRowUsed(options, predicate);
        }

        internal XLTableRow? FirstRowUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate = null)
        {
            if (predicate == null)
                return _range.FirstRowUsed(options) is { } rowUsed ? new XLTableRow(this, rowUsed) : null;

            Int32 rowCount = _range.RowCount();

            for (Int32 ro = 1; ro <= rowCount; ro++)
            {
                var row = new XLTableRow(this, (_range.Row(ro)));

                if (!row.IsEmpty(options) && predicate(row))
                    return row;
            }

            return null;
        }

        IXLTableRow IXLTableRange.LastRow()
        {
            return LastRow();
        }

        IXLTableRow? IXLTableRange.LastRow(Func<IXLTableRow, Boolean> predicate)
        {
            return LastRow(predicate);
        }

        public new XLTableRow LastRow()
        {
            return new XLTableRow(this, _range.LastRow());
        }

        public XLTableRow? LastRow(Func<IXLTableRow, Boolean> predicate)
        {
            Int32 rowCount = _range.RowCount();

            for (Int32 ro = rowCount; ro >= 1; ro--)
            {
                var row = new XLTableRow(this, (_range.Row(ro)));
                if (predicate(row)) return row;
            }
            return null;
        }

        IXLTableRow? IXLTableRange.LastRowUsed(Func<IXLTableRow, Boolean>? predicate)
        {
            return LastRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        public XLTableRow? LastRowUsed(Func<IXLTableRow, Boolean>? predicate = null)
        {
            return LastRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLTableRow? IXLTableRange.LastRowUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate)
        {
            return LastRowUsed(options, predicate);
        }

        internal XLTableRow? LastRowUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate = null)
        {
            if (predicate == null)
                return _range.LastRowUsed(options) is { } rowUsed ? new XLTableRow(this, rowUsed) : null;

            Int32 rowCount = _range.RowCount();

            for (Int32 ro = rowCount; ro >= 1; ro--)
            {
                var row = new XLTableRow(this, (_range.Row(ro)));

                if (!row.IsEmpty(options) && predicate(row))
                    return row;
            }

            return null;
        }

        IXLTableRow IXLTableRange.Row(int row)
        {
            return Row(row);
        }

        public new XLTableRow Row(int row)
        {
            if (row <= 0 || row > XLHelper.MaxRowNumber + RangeAddress.FirstAddress.RowNumber - 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(row),
                    String.Format("Row number must be between 1 and {0}", XLHelper.MaxRowNumber + RangeAddress.FirstAddress.RowNumber - 1)
                );
            }

            return new XLTableRow(this, base.Row(row));
        }

        public IXLTableRows Rows(Func<IXLTableRow, Boolean>? predicate = null)
        {
            var retVal = new XLTableRows(Worksheet);
            Int32 rowCount = _range.RowCount();

            for (int r = 1; r <= rowCount; r++)
            {
                var row = Row(r);
                if (predicate == null || predicate(row))
                    retVal.Add(row);
            }
            return retVal;
        }

        public new IXLTableRows Rows(int firstRow, int lastRow)
        {
            var retVal = new XLTableRows(Worksheet);

            for (int rowNumber = firstRow; rowNumber <= lastRow; rowNumber++)
                retVal.Add(Row(rowNumber));

            return retVal;
        }

        public new IXLTableRows Rows(string rows)
        {
            var retVal = new XLTableRows(Worksheet);
            var rowPairs = rows.Split(',');
            foreach (string tPair in rowPairs.Select(pair => pair.Trim()))
            {
                String firstRow;
                String lastRow;
                if (tPair.Contains(':') || tPair.Contains('-'))
                {
                    var rowRange = XLHelper.SplitRange(tPair);

                    firstRow = rowRange[0];
                    lastRow = rowRange[1];
                }
                else
                {
                    firstRow = tPair;
                    lastRow = tPair;
                }
                foreach (IXLTableRow row in Rows(Int32.Parse(firstRow), Int32.Parse(lastRow)))
                    retVal.Add(row);
            }
            return retVal;
        }

        IXLTableRows IXLTableRange.RowsUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate)
        {
            return RowsUsed(options, predicate);
        }

        internal XLTableRows RowsUsed(XLCellsUsedOptions options, Func<IXLTableRow, Boolean>? predicate = null)
        {
            var rows = new XLTableRows(Worksheet);
            Int32 rowCount = RowCount();

            for (Int32 ro = 1; ro <= rowCount; ro++)
            {
                var row = Row(ro);

                if (!row.IsEmpty(options) && (predicate == null || predicate(row)))
                    rows.Add(row);
            }
            return rows;
        }

        IXLTableRows IXLTableRange.RowsUsed(Func<IXLTableRow, Boolean>? predicate)
        {
            return RowsUsed(predicate);
        }

        public IXLTableRows RowsUsed(Func<IXLTableRow, Boolean>? predicate = null)
        {
            return RowsUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLTable IXLTableRange.Table { get { return _table; } }

        public XLTable Table { get { return _table; } }

        public new IXLTableRows InsertRowsAbove(int numberOfRows)
        {
            return XLHelper.InsertRowsWithoutEvents(base.InsertRowsAbove, this, numberOfRows, !Table.ShowTotalsRow);
        }

        public new IXLTableRows InsertRowsBelow(int numberOfRows)
        {
            return XLHelper.InsertRowsWithoutEvents(base.InsertRowsBelow, this, numberOfRows, !Table.ShowTotalsRow);
        }

        public new IXLRangeColumn Column(String column)
        {
            if (XLHelper.IsValidColumn(column))
            {
                Int32 coNum = XLHelper.GetColumnNumberFromLetter(column);
                return coNum > ColumnCount() ? Column(GetFieldIndex(column) + 1) : Column(coNum);
            }

            return Column(GetFieldIndex(column) + 1);
        }
    }
}
