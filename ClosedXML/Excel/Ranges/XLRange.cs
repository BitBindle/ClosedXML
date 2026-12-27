using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    internal class XLRange : XLRangeBase, IXLRange
    {
        public XLRange(XLRangeAddress rangeAddress, IXLStyle defaultStyle)
            : base(rangeAddress)
        {
        }

        internal override XLCellFormat Format => XLCellFormat.ForRange(Worksheet, RangeAddress);

        public override XLRangeType RangeType
        {
            get { return XLRangeType.Range; }
        }

        #region IXLRange Members

        IXLRangeRow IXLRange.Row(Int32 row)
        {
            return Row(row);
        }

        IXLRangeColumn IXLRange.Column(Int32 columnNumber)
        {
            return Column(columnNumber);
        }

        IXLRangeColumn IXLRange.Column(String columnLetter)
        {
            return Column(columnLetter);
        }

        public IXLRangeColumns Columns(Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            var retVal = new XLRangeColumns(Worksheet);
            Int32 columnCount = ColumnCount();
            for (Int32 c = 1; c <= columnCount; c++)
            {
                var column = Column(c);
                if (predicate == null || predicate(column))
                    retVal.Add(column);
            }
            return retVal;
        }

        public IXLRangeColumns Columns(Int32 firstColumn, Int32 lastColumn)
        {
            var retVal = new XLRangeColumns(Worksheet);

            for (int co = firstColumn; co <= lastColumn; co++)
                retVal.Add(Column(co));
            return retVal;
        }

        public IXLRangeColumns Columns(String firstColumn, String lastColumn)
        {
            return Columns(XLHelper.GetColumnNumberFromLetter(firstColumn),
                           XLHelper.GetColumnNumberFromLetter(lastColumn));
        }

        public IXLRangeColumns Columns(String columns)
        {
            var retVal = new XLRangeColumns(Worksheet);
            var columnPairs = columns.Split(',');
            foreach (string tPair in columnPairs.Select(pair => pair.Trim()))
            {
                String firstColumn;
                String lastColumn;
                if (tPair.Contains(':') || tPair.Contains('-'))
                {
                    string[] columnRange = XLHelper.SplitRange(tPair);

                    firstColumn = columnRange[0];
                    lastColumn = columnRange[1];
                }
                else
                {
                    firstColumn = tPair;
                    lastColumn = tPair;
                }

                if (Int32.TryParse(firstColumn, out Int32 tmp))
                {
                    foreach (IXLRangeColumn col in Columns(Int32.Parse(firstColumn), Int32.Parse(lastColumn)))
                        retVal.Add(col);
                }
                else
                {
                    foreach (IXLRangeColumn col in Columns(firstColumn, lastColumn))
                        retVal.Add(col);
                }
            }
            return retVal;
        }

        IXLCell IXLRange.Cell(int row, int column)
        {
            return Cell(row, column);
        }

        IXLCell IXLRange.Cell(string cellAddressInRange)
        {
            return Cell(cellAddressInRange) ?? throw new ArgumentException($"'{cellAddressInRange}' is not A1 address or named range.", nameof(cellAddressInRange));
        }

        IXLCell IXLRange.Cell(int row, string column)
        {
            return Cell(row, column);
        }

        IXLCell IXLRange.Cell(IXLAddress cellAddressInRange)
        {
            return Cell(cellAddressInRange);
        }

        IXLRange IXLRange.Range(IXLRangeAddress rangeAddress)
        {
            return Range(rangeAddress);
        }

        IXLRange IXLRange.Range(string rangeAddress)
        {
            return Range(rangeAddress) ?? throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.", nameof(rangeAddress));
        }

        IXLRange IXLRange.Range(IXLCell firstCell, IXLCell lastCell)
        {
            return Range(firstCell, lastCell);
        }

        IXLRange IXLRange.Range(string firstCellAddress, string lastCellAddress)
        {
            return Range(firstCellAddress, lastCellAddress);
        }

        IXLRange IXLRange.Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
        {
            return Range(firstCellAddress, lastCellAddress);
        }

        IXLRange IXLRange.Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
        {
            return Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn);
        }

        IXLRanges IXLRange.Ranges(string ranges) => Ranges(ranges);

        public IXLRangeRows Rows(Func<IXLRangeRow, Boolean>? predicate = null)
        {
            var retVal = new XLRangeRows(Worksheet);
            Int32 rowCount = RowCount();
            for (Int32 r = 1; r <= rowCount; r++)
            {
                var row = Row(r);
                if (predicate == null || predicate(row))
                    retVal.Add(Row(r));
            }
            return retVal;
        }

        public IXLRangeRows Rows(Int32 firstRow, Int32 lastRow)
        {
            var retVal = new XLRangeRows(Worksheet);

            for (int ro = firstRow; ro <= lastRow; ro++)
                retVal.Add(Row(ro));
            return retVal;
        }

        public IXLRangeRows Rows(String rows)
        {
            var retVal = new XLRangeRows(Worksheet);
            var rowPairs = rows.Split(',');
            foreach (string tPair in rowPairs.Select(pair => pair.Trim()))
            {
                String firstRow;
                String lastRow;
                if (tPair.Contains(':') || tPair.Contains('-'))
                {
                    string[] rowRange = XLHelper.SplitRange(tPair);

                    firstRow = rowRange[0];
                    lastRow = rowRange[1];
                }
                else
                {
                    firstRow = tPair;
                    lastRow = tPair;
                }
                foreach (IXLRangeRow row in Rows(Int32.Parse(firstRow), Int32.Parse(lastRow)))
                    retVal.Add(row);
            }
            return retVal;
        }

        public void Transpose(XLTransposeOptions transposeOption)
        {
            int rowCount = RowCount();
            int columnCount = ColumnCount();
            int squareSide = rowCount > columnCount ? rowCount : columnCount;

            var firstCell = FirstCell();

            // Check all steps before the first step changes the sheet.
            var check = CheckTranspose(transposeOption, rowCount, columnCount, squareSide);
            var transposition = new Transposition(Worksheet, SheetRange, transposeOption);
            var tableCheck = new TableTransposeCheck(this, transposition);
            tableCheck.ThrowIfShiftBreaksTables();
            using var resumer = check.Tables(tableCheck).Begin();
            ThrowIfTransposeRepeatsFieldName(transposition);

            // The shifts can also move cells outside the square to a header row.
            var square = new Area(firstCell.Address.RowNumber, firstCell.Address.ColumnNumber, firstCell.Address.RowNumber + squareSide - 1, firstCell.Address.ColumnNumber + squareSide - 1);
            var changedArea = rowCount == columnCount ? square : new Area(square.FirstPoint, new Point(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber));
            using (Worksheet.HoldTableFields(changedArea))
            {
                MoveOrClearForTranspose(transposeOption, rowCount, columnCount);
                TransposeMerged();
                TransposeRange(squareSide);
            }

            // The rows of the filter are now its columns, so no column has the sorted cells.
            var sheetFilter = ReferenceEquals(Worksheet.AutoFilter.Range, this) ? Worksheet.AutoFilter : null;
            var filter = this is XLTable table ? table.ExistingAutoFilter : sheetFilter;
            filter?.RemoveSort();
            Worksheet.OnSorted(Area.FromRangeAddress(RangeAddress));

            RangeAddress = new XLRangeAddress(
                RangeAddress.FirstAddress,
                new XLAddress(Worksheet,
                              firstCell.Address.RowNumber + columnCount - 1,
                              firstCell.Address.ColumnNumber + rowCount - 1,
                              RangeAddress.LastAddress.FixedRow,
                              RangeAddress.LastAddress.FixedColumn));
            Worksheet.OnSorted(Area.FromRangeAddress(RangeAddress));

            if (rowCount > columnCount)
            {
                var rng = Worksheet.Range(
                    RangeAddress.LastAddress.RowNumber + 1,
                    RangeAddress.FirstAddress.ColumnNumber,
                    RangeAddress.LastAddress.RowNumber + (rowCount - columnCount),
                    RangeAddress.LastAddress.ColumnNumber);
                rng.Delete(XLShiftDeletedCells.ShiftCellsUp);
            }
            else if (columnCount > rowCount)
            {
                var rng = Worksheet.Range(
                    RangeAddress.FirstAddress.RowNumber,
                    RangeAddress.LastAddress.ColumnNumber + 1,
                    RangeAddress.LastAddress.RowNumber,
                    RangeAddress.LastAddress.ColumnNumber + (columnCount - rowCount));
                rng.Delete(XLShiftDeletedCells.ShiftCellsLeft);
            }

            Worksheet.ReadTableFields(changedArea);

            foreach (IXLCell c in Range(1, 1, columnCount, rowCount).Cells())
            {
                var border = ((XLCell)c).GetFormat().Border;
                c.Style.Border.TopBorder = border.Left.Style;
                c.Style.Border.TopBorderColor = border.Left.Color;
                c.Style.Border.LeftBorder = border.Top.Style;
                c.Style.Border.LeftBorderColor = border.Top.Color;
                c.Style.Border.RightBorder = border.Bottom.Style;
                c.Style.Border.RightBorderColor = border.Bottom.Color;
                c.Style.Border.BottomBorder = border.Right.Style;
                c.Style.Border.BottomBorderColor = border.Right.Color;
            }
        }

        public IXLTable AsTable()
        {
            return Worksheet.Table(this, false);
        }

        public IXLTable AsTable(String name)
        {
            return Worksheet.Table(this, name, false);
        }

        IXLTable IXLRange.CreateTable()
        {
            return CreateTable();
        }

        public XLTable CreateTable()
        {
            return (XLTable)Worksheet.Table(this, true, true);
        }

        IXLTable IXLRange.CreateTable(String name)
        {
            return CreateTable(name);
        }

        public XLTable CreateTable(String name)
        {
            return (XLTable)Worksheet.Table(this, name, true, true);
        }

        public IXLTable CreateTable(String name, Boolean setAutofilter)
        {
            return Worksheet.Table(this, name, true, setAutofilter);
        }

        public IXLRange CopyTo(IXLCell target)
        {
            base.CopyTo((XLCell)target);

            Int32 lastRowNumber = target.Address.RowNumber + RowCount() - 1;
            if (lastRowNumber > XLHelper.MaxRowNumber)
                lastRowNumber = XLHelper.MaxRowNumber;
            Int32 lastColumnNumber = target.Address.ColumnNumber + ColumnCount() - 1;
            if (lastColumnNumber > XLHelper.MaxColumnNumber)
                lastColumnNumber = XLHelper.MaxColumnNumber;

            return target.Worksheet.Range(target.Address.RowNumber,
                                          target.Address.ColumnNumber,
                                          lastRowNumber,
                                          lastColumnNumber);
        }

        public new IXLRange CopyTo(IXLRangeBase target)
        {
            base.CopyTo(target);

            Int32 lastRowNumber = target.RangeAddress.FirstAddress.RowNumber + RowCount() - 1;
            if (lastRowNumber > XLHelper.MaxRowNumber)
                lastRowNumber = XLHelper.MaxRowNumber;
            Int32 lastColumnNumber = target.RangeAddress.FirstAddress.ColumnNumber + ColumnCount() - 1;
            if (lastColumnNumber > XLHelper.MaxColumnNumber)
                lastColumnNumber = XLHelper.MaxColumnNumber;

            return target.Worksheet.Range(target.RangeAddress.FirstAddress.RowNumber,
                                          target.RangeAddress.FirstAddress.ColumnNumber,
                                          lastRowNumber,
                                          lastColumnNumber);
        }

        public new IXLRange Sort()
        {
            return base.Sort().AsRange();
        }

        public new IXLRange Sort(String columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return base.Sort(columnsToSortBy, sortOrder, matchCase, ignoreBlanks).AsRange();
        }

        public new IXLRange Sort(Int32 columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return base.Sort(columnToSortBy, sortOrder, matchCase, ignoreBlanks).AsRange();
        }

        public new IXLRange SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return base.SortLeftToRight(sortOrder, matchCase, ignoreBlanks).AsRange();
        }

        #endregion IXLRange Members

        internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
        {
            RangeAddress = (XLRangeAddress)ShiftColumns(RangeAddress, range, columnsShifted);
        }

        internal override void WorksheetRangeShiftedRows(XLRange range, int rowsShifted)
        {
            RangeAddress = (XLRangeAddress)ShiftRows(RangeAddress, range, rowsShifted);
        }

        IXLRangeColumn IXLRange.FirstColumn()
        {
            return FirstColumn();
        }

        IXLRangeColumn? IXLRange.FirstColumn(Func<IXLRangeColumn, Boolean> predicate)
        {
            return FirstColumn(predicate);
        }

        internal XLRangeColumn FirstColumn()
        {
            return Column(1);
        }

        internal XLRangeColumn? FirstColumn(Func<IXLRangeColumn, Boolean> predicate)
        {
            Int32 columnCount = ColumnCount();
            for (Int32 c = 1; c <= columnCount; c++)
            {
                var column = Column(c);
                if (predicate(column)) return column;
            }

            return null;
        }

        IXLRangeColumn IXLRange.LastColumn()
        {
            return LastColumn();
        }

        IXLRangeColumn? IXLRange.LastColumn(Func<IXLRangeColumn, Boolean> predicate)
        {
            return LastColumn(predicate);
        }

        internal XLRangeColumn LastColumn()
        {
            return Column(ColumnCount());
        }

        internal XLRangeColumn? LastColumn(Func<IXLRangeColumn, Boolean> predicate)
        {
            Int32 columnCount = ColumnCount();
            for (Int32 c = columnCount; c >= 1; c--)
            {
                var column = Column(c);
                if (predicate(column)) return column;
            }

            return null;
        }

        IXLRangeColumn? IXLRange.FirstColumnUsed(Func<IXLRangeColumn, Boolean>? predicate)
        {
            return FirstColumnUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLRangeColumn? FirstColumnUsed(Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            return FirstColumnUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLRangeColumn? IXLRange.FirstColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate)
        {
            return FirstColumnUsed(options, predicate);
        }

        internal XLRangeColumn? FirstColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            if (predicate == null)
            {
                Int32 firstColumnUsed = Worksheet.Internals.CellsCollection.FirstColumnUsed(
                    Area.FromRangeAddress(RangeAddress),
                    options);

                return firstColumnUsed == 0 ? null : Column(firstColumnUsed - RangeAddress.FirstAddress.ColumnNumber + 1);
            }

            Int32 columnCount = ColumnCount();
            for (Int32 co = 1; co <= columnCount; co++)
            {
                var column = Column(co);

                if (!column.IsEmpty(options) && predicate(column))
                    return column;
            }
            return null;
        }

        IXLRangeColumn? IXLRange.LastColumnUsed(Func<IXLRangeColumn, Boolean>? predicate)
        {
            return LastColumnUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLRangeColumn? LastColumnUsed(Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            return LastColumnUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLRangeColumn? IXLRange.LastColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate)
        {
            return LastColumnUsed(options, predicate);
        }

        internal XLRangeColumn? LastColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            if (predicate == null)
            {
                Int32 lastColumnUsed = Worksheet.Internals.CellsCollection.LastColumnUsed(
                    Area.FromRangeAddress(RangeAddress),
                    options);

                return lastColumnUsed == 0 ? null : Column(lastColumnUsed - RangeAddress.FirstAddress.ColumnNumber + 1);
            }

            Int32 columnCount = ColumnCount();
            for (Int32 co = columnCount; co >= 1; co--)
            {
                var column = Column(co);

                if (!column.IsEmpty(options) && predicate(column))
                    return column;
            }
            return null;
        }

        IXLRangeRow IXLRange.FirstRow()
        {
            return FirstRow();
        }

        IXLRangeRow? IXLRange.FirstRow(Func<IXLRangeRow, Boolean> predicate)
        {
            return FirstRow(predicate);
        }

        public XLRangeRow FirstRow()
        {
            return Row(1);
        }

        public XLRangeRow? FirstRow(Func<IXLRangeRow, Boolean> predicate)
        {
            Int32 rowCount = RowCount();
            for (Int32 ro = 1; ro <= rowCount; ro++)
            {
                var row = Row(ro);
                if (predicate(row)) return row;
            }

            return null;
        }

        IXLRangeRow IXLRange.LastRow()
        {
            return LastRow();
        }

        IXLRangeRow? IXLRange.LastRow(Func<IXLRangeRow, Boolean> predicate)
        {
            return LastRow(predicate);
        }

        public XLRangeRow LastRow()
        {
            return Row(RowCount());
        }

        public XLRangeRow? LastRow(Func<IXLRangeRow, Boolean> predicate)
        {
            Int32 rowCount = RowCount();
            for (Int32 ro = rowCount; ro >= 1; ro--)
            {
                var row = Row(ro);
                if (predicate(row)) return row;
            }

            return null;
        }

        IXLRangeRow? IXLRange.FirstRowUsed(Func<IXLRangeRow, Boolean>? predicate)
        {
            return FirstRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLRangeRow? FirstRowUsed(Func<IXLRangeRow, Boolean>? predicate = null)
        {
            return FirstRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLRangeRow? IXLRange.FirstRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate)
        {
            return FirstRowUsed(options, predicate);
        }

        internal XLRangeRow? FirstRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null)
        {
            if (predicate == null)
            {
                Int32 rowFromCells = Worksheet.Internals.CellsCollection.FirstRowUsed(
                    Area.FromRangeAddress(RangeAddress), options);

                return rowFromCells == 0 ? null : Row(rowFromCells - RangeAddress.FirstAddress.RowNumber + 1);
            }

            Int32 rowCount = RowCount();
            for (Int32 ro = 1; ro <= rowCount; ro++)
            {
                var row = Row(ro);

                if (!row.IsEmpty(options) && predicate(row))
                    return row;
            }
            return null;
        }

        IXLRangeRow? IXLRange.LastRowUsed(Func<IXLRangeRow, Boolean>? predicate)
        {
            return LastRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLRangeRow? LastRowUsed(Func<IXLRangeRow, Boolean>? predicate = null)
        {
            return LastRowUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLRangeRow? IXLRange.LastRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate)
        {
            return LastRowUsed(options, predicate);
        }

        internal XLRangeRow? LastRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null)
        {
            if (predicate == null)
            {
                Int32 lastRowUsed = Worksheet.Internals.CellsCollection.LastRowUsed(
                    Area.FromRangeAddress(RangeAddress), options);

                return lastRowUsed == 0 ? null : Row(lastRowUsed - RangeAddress.FirstAddress.RowNumber + 1);
            }

            Int32 rowCount = RowCount();
            for (Int32 ro = rowCount; ro >= 1; ro--)
            {
                var row = Row(ro);

                if (!row.IsEmpty(options) && predicate(row))
                    return row;
            }
            return null;
        }

        IXLRangeRows IXLRange.RowsUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate)
        {
            return RowsUsed(options, predicate);
        }

        internal XLRangeRows RowsUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null)
        {
            XLRangeRows rows = new XLRangeRows(Worksheet);
            if (FirstCellUsed(options) is not { } firstCell || LastCellUsed(options) is not { } lastCell)
                return rows;

            var firstRow = firstCell.Address.RowNumber - RangeAddress.FirstAddress.RowNumber + 1;
            var lastRow = lastCell.Address.RowNumber - RangeAddress.FirstAddress.RowNumber + 1;
            for (Int32 ro = firstRow; ro <= lastRow; ro++)
            {
                var row = Row(ro);

                if (!row.IsEmpty(options) && (predicate == null || predicate(row)))
                    rows.Add(row);
            }
            return rows;
        }

        IXLRangeRows IXLRange.RowsUsed(Func<IXLRangeRow, Boolean>? predicate)
        {
            return RowsUsed(predicate);
        }

        internal XLRangeRows RowsUsed(Func<IXLRangeRow, Boolean>? predicate = null)
        {
            return RowsUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        IXLRangeColumns IXLRange.ColumnsUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate)
        {
            return ColumnsUsed(options, predicate);
        }

        internal XLRangeColumns ColumnsUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            XLRangeColumns columns = new XLRangeColumns(Worksheet);
            if (FirstCellUsed(options) is not { } firstCell || LastCellUsed(options) is not { } lastCell)
                return columns;

            var firstColumn = firstCell.Address.ColumnNumber - RangeAddress.FirstAddress.ColumnNumber + 1;
            var lastColumn = lastCell.Address.ColumnNumber - RangeAddress.FirstAddress.ColumnNumber + 1;
            for (Int32 co = firstColumn; co <= lastColumn; co++)
            {
                var column = Column(co);

                if (!column.IsEmpty(options) && (predicate == null || predicate(column)))
                    columns.Add(column);
            }
            return columns;
        }

        IXLRangeColumns IXLRange.ColumnsUsed(Func<IXLRangeColumn, Boolean>? predicate)
        {
            return ColumnsUsed(predicate);
        }

        internal XLRangeColumns ColumnsUsed(Func<IXLRangeColumn, Boolean>? predicate = null)
        {
            return ColumnsUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        public XLRangeRow Row(Int32 row)
        {
            if (row <= 0 || row > XLHelper.MaxRowNumber + RangeAddress.FirstAddress.RowNumber - 1)
                throw new ArgumentOutOfRangeException(nameof(row), String.Format("Row number must be between 1 and {0}", XLHelper.MaxRowNumber + RangeAddress.FirstAddress.RowNumber - 1));

            var firstCellAddress = new XLAddress(Worksheet,
                                                 RangeAddress.FirstAddress.RowNumber + row - 1,
                                                 RangeAddress.FirstAddress.ColumnNumber,
                                                 false,
                                                 false);

            var lastCellAddress = new XLAddress(Worksheet,
                                                RangeAddress.FirstAddress.RowNumber + row - 1,
                                                RangeAddress.LastAddress.ColumnNumber,
                                                false,
                                                false);
            return Worksheet.RangeRow(new XLRangeAddress(firstCellAddress, lastCellAddress));
        }

        public XLRangeColumn Column(Int32 columnNumber)
        {
            if (columnNumber <= 0 || columnNumber > XLHelper.MaxColumnNumber + RangeAddress.FirstAddress.ColumnNumber - 1)
                throw new ArgumentOutOfRangeException(nameof(columnNumber), String.Format("Column number must be between 1 and {0}", XLHelper.MaxColumnNumber + RangeAddress.FirstAddress.ColumnNumber - 1));

            var firstCellAddress = new XLAddress(Worksheet,
                                                 RangeAddress.FirstAddress.RowNumber,
                                                 RangeAddress.FirstAddress.ColumnNumber + columnNumber - 1,
                                                 false,
                                                 false);
            var lastCellAddress = new XLAddress(Worksheet,
                                                RangeAddress.LastAddress.RowNumber,
                                                RangeAddress.FirstAddress.ColumnNumber + columnNumber - 1,
                                                false,
                                                false);
            return GetColumn(new XLRangeAddress(firstCellAddress, lastCellAddress));
        }

        private protected virtual XLRangeColumn GetColumn(XLRangeAddress address) => Worksheet.RangeColumn(address);

        public XLRangeColumn Column(String columnLetter)
        {
            return Column(XLHelper.GetColumnNumberFromLetter(columnLetter));
        }

        internal IEnumerable<XLRange> Split(IXLRangeAddress anotherRange, bool includeIntersection)
        {
            if (!RangeAddress.Intersects(anotherRange))
            {
                yield return this;
                yield break;
            }

            var thisRow1 = RangeAddress.FirstAddress.RowNumber;
            var thisRow2 = RangeAddress.LastAddress.RowNumber;
            var thisColumn1 = RangeAddress.FirstAddress.ColumnNumber;
            var thisColumn2 = RangeAddress.LastAddress.ColumnNumber;

            var otherRow1 = Math.Min(Math.Max(thisRow1, anotherRange.FirstAddress.RowNumber), thisRow2 + 1);
            var otherRow2 = Math.Max(Math.Min(thisRow2, anotherRange.LastAddress.RowNumber), thisRow1 - 1);
            var otherColumn1 = Math.Min(Math.Max(thisColumn1, anotherRange.FirstAddress.ColumnNumber), thisColumn2 + 1);
            var otherColumn2 = Math.Max(Math.Min(thisColumn2, anotherRange.LastAddress.ColumnNumber), thisColumn1 - 1);

            var candidates = new[]
            {
                // to the top of the intersection
                new XLRangeAddress(
                    new XLAddress(thisRow1,thisColumn1, false, false),
                    new XLAddress(otherRow1 - 1, thisColumn2, false, false)),

                // to the left of the intersection
                new XLRangeAddress(
                    new XLAddress(otherRow1,thisColumn1, false, false),
                    new XLAddress(otherRow2, otherColumn1 - 1, false, false)),

                includeIntersection
                    ? new XLRangeAddress(
                        new XLAddress(otherRow1, otherColumn1, false, false),
                        new XLAddress(otherRow2, otherColumn2, false, false))
                    : XLRangeAddress.Invalid,

                // to the right of the intersection
                new XLRangeAddress(
                    new XLAddress(otherRow1,otherColumn2 + 1, false, false),
                    new XLAddress(otherRow2, thisColumn2, false, false)),

                // to the bottom of the intersection
                new XLRangeAddress(
                    new XLAddress(otherRow2 + 1,thisColumn1, false, false),
                    new XLAddress(thisRow2, thisColumn2, false, false)),
            };

            foreach (var rangeAddress in candidates.Where(c => c.IsValid && c.IsNormalized))
            {
                yield return Worksheet.Range(rangeAddress);
            }
        }

        private ArrayFormulaShiftCheck.OperationCheck CheckTranspose(XLTransposeOptions transposeOption, int rowCount, int columnCount, int squareSide)
        {
            var top = RangeAddress.FirstAddress.RowNumber;
            var left = RangeAddress.FirstAddress.ColumnNumber;
            var bottom = top + rowCount - 1;
            var right = left + columnCount - 1;
            var check = ArrayFormulaShiftCheck.CheckOperation(Worksheet);

            // The first step empties the cells of the square outside the range. It moves them away, or it clears them.
            if (rowCount > columnCount)
            {
                var count = rowCount - columnCount;
                if (transposeOption == XLTransposeOptions.MoveCells)
                {
                    XLWorksheet.ThrowIfInsertDoesNotFit(right + 1, count, rows: false);
                    check.Insert(false, right + 1, count, top, bottom);
                }
                else
                    check.Clear(new Area(top, right + 1, bottom, right + count));
            }
            else if (columnCount > rowCount)
            {
                var count = columnCount - rowCount;
                if (transposeOption == XLTransposeOptions.MoveCells)
                {
                    XLWorksheet.ThrowIfInsertDoesNotFit(bottom + 1, count, rows: true);
                    check.Insert(true, bottom + 1, count, left, right);
                }
                else
                    check.Clear(new Area(bottom + 1, left, bottom + count, right));
            }

            // The transpose moves the cells inside the square.
            check.Transpose(new Area(top, left, top + squareSide - 1, left + squareSide - 1));

            // The last step deletes the cells of the square outside the new range.
            if (rowCount > columnCount)
                check.Delete(true, new Area(top + columnCount, left, bottom, left + rowCount - 1));
            else if (columnCount > rowCount)
                check.Delete(false, new Area(top, left + rowCount, top + columnCount - 1, right));

            return check;
        }

        /// <summary>
        /// Throws when the transpose moves two equal texts to the header row of a table.
        /// </summary>
        private void ThrowIfTransposeRepeatsFieldName(Transposition transposition)
        {
            foreach (var table in Worksheet.Tables)
            {
                if (!table.ShowHeaderRow || !table.RangeAddress.IsValid)
                    continue;

                // A table that transposes itself gets the new range. A different table only follows the shifts.
                if ((ReferenceEquals(table, this) ? transposition.NewRange : transposition.ShiftTable(table.Area)) is not { } newArea)
                    continue;

                var newHeaderRow = newArea.SliceFromTop(1);
                var newHeaderCells = newHeaderRow.Select(transposition.GetSource).ToList();
                if (newHeaderCells.Zip(newHeaderRow).All(pair => pair.First == pair.Second))
                    continue;

                table.ThrowIfHeaderCellsRepeatName(newHeaderCells.OfType<Point>().Select(point => Worksheet.Cell(point.Row, point.Column)));
            }
        }

        private void TransposeRange(int squareSide)
        {
            var rowOffset = RangeAddress.FirstAddress.RowNumber - 1;
            var colOffset = RangeAddress.FirstAddress.ColumnNumber - 1;
            var square = new Area(rowOffset + 1, colOffset + 1, rowOffset + squareSide, colOffset + squareSide);
            Worksheet.Internals.CellsCollection.FormulaSlice.Spills.RetractAll(square);
            for (var row = 1; row <= squareSide; ++row)
            {
                for (var col = row + 1; col <= squareSide; ++col)
                {
                    var oldAddress = new Point(row + rowOffset, col + colOffset);
                    var newAddress = new Point(col + rowOffset, row + colOffset);
                    Worksheet.Internals.CellsCollection.SwapCellsContent(oldAddress, newAddress);
                }
            }

            Worksheet.Internals.CellsCollection.UpdateCellsOfComments(square);
            Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, square);
        }

        private void TransposeMerged()
        {
            var mergedRanges = Worksheet.Internals.MergedRanges;
            var mergesToTranspose = mergedRanges.Where<XLRange>(Contains).ToList();
            var transposedAreas = mergesToTranspose
                .Select(merge => merge.SheetRange)
                .Select(area => new Area(Transpose(area.FirstPoint), Transpose(area.LastPoint)))
                .ToList();

            // Other objects can use the same range object, so do not change its address.
            foreach (var merge in mergesToTranspose)
                mergedRanges.Remove(merge);

            foreach (var area in transposedAreas)
                mergedRanges.Add(Worksheet.Range(area));

            Point Transpose(Point point)
            {
                var top = RangeAddress.FirstAddress.RowNumber;
                var left = RangeAddress.FirstAddress.ColumnNumber;
                return new Point(top + point.Column - left, left + point.Row - top);
            }
        }

        private void MoveOrClearForTranspose(XLTransposeOptions transposeOption, int rowCount, int columnCount)
        {
            if (transposeOption == XLTransposeOptions.MoveCells)
            {
                if (rowCount > columnCount)
                    InsertColumnsAfter(false, rowCount - columnCount, false);
                else if (columnCount > rowCount)
                    InsertRowsBelow(false, columnCount - rowCount, false);
            }
            else
            {
                if (rowCount > columnCount)
                {
                    int toMove = rowCount - columnCount;
                    var rngToClear = Worksheet.Range(
                        RangeAddress.FirstAddress.RowNumber,
                        RangeAddress.LastAddress.ColumnNumber + 1,
                        RangeAddress.LastAddress.RowNumber,
                        RangeAddress.LastAddress.ColumnNumber + toMove);
                    rngToClear.Clear();
                }
                else if (columnCount > rowCount)
                {
                    int toMove = columnCount - rowCount;
                    var rngToClear = Worksheet.Range(
                        RangeAddress.LastAddress.RowNumber + 1,
                        RangeAddress.FirstAddress.ColumnNumber,
                        RangeAddress.LastAddress.RowNumber + toMove,
                        RangeAddress.LastAddress.ColumnNumber);
                    rngToClear.Clear();
                }
            }
        }

        public override bool Equals(object? obj)
        {
            var other = obj as XLRange;
            if (other == null)
                return false;
            return RangeAddress.Equals(other.RangeAddress)
                   && Worksheet.Equals(other.Worksheet);
        }

        public override int GetHashCode()
        {
            return RangeAddress.GetHashCode()
                   ^ Worksheet.GetHashCode();
        }

        public new IXLRange Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            base.Clear(clearOptions);
            return this;
        }

        public IXLRangeColumn? FindColumn(Func<IXLRangeColumn, bool> predicate)
        {
            Int32 columnCount = ColumnCount();
            for (Int32 c = 1; c <= columnCount; c++)
            {
                var column = Column(c);
                if (predicate == null || predicate(column))
                    return column;
            }
            return null;
        }

        public IXLRangeRow? FindRow(Func<IXLRangeRow, bool> predicate)
        {
            Int32 rowCount = RowCount();
            for (Int32 r = 1; r <= rowCount; r++)
            {
                var row = Row(r);
                if (predicate(row))
                    return row;
            }
            return null;
        }

        public override string ToString()
        {
            if (IsEntireSheet())
            {
                return Worksheet.Name;
            }
            else if (IsEntireRow())
            {
                return String.Concat(
                    Worksheet.Name.EscapeSheetName(),
                    '!',
                    RangeAddress.FirstAddress.RowNumber,
                    ':',
                    RangeAddress.LastAddress.RowNumber);
            }
            else if (IsEntireColumn())
            {
                return String.Concat(
                    Worksheet.Name.EscapeSheetName(),
                    '!',
                    RangeAddress.FirstAddress.ColumnLetter,
                    ':',
                    RangeAddress.LastAddress.ColumnLetter);
            }
            else
                return base.ToString();
        }
    }
}
