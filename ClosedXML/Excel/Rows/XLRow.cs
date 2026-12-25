using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Graphics;

namespace ClosedXML.Excel
{
    internal sealed class XLRow : XLRangeBase, IXLRow, IXLFormatContainer
    {
        /// <summary>
        /// Don't use directly, use properties.
        /// </summary>
        private XlRowFlags _flags;
        private Double _height;
        private Int32 _outlineLevel;

        /// <summary>
        /// The direct constructor should only be used in <see cref="XLWorksheet.RangeFactory"/>.
        /// </summary>
        public XLRow(XLWorksheet worksheet, Int32 row)
            : base(XLRangeAddress.EntireRow(worksheet, row))
        {
            SetRowNumber(row);

            _height = worksheet.RowHeight;
        }

        internal XLRowArea Area => new XLRowArea(Worksheet.Name, RowNumber());

        public override XLRangeType RangeType
        {
            get { return XLRangeType.Row; }
        }

        public Boolean Collapsed
        {
            get => _flags.HasFlag(XlRowFlags.Collapsed);
            set
            {
                if (value)
                    _flags |= XlRowFlags.Collapsed;
                else
                    _flags &= ~XlRowFlags.Collapsed;
            }
        }

        /// <summary>
        /// Distance in pixels from the bottom of the cells in the current row to the typographical
        /// baseline of the cell content if, hypothetically, the zoom level for the sheet containing
        /// this row is 100 percent and the cell has bottom-alignment formatting.
        /// </summary>
        /// <remarks>
        /// If the attribute is set, it sets customHeight to true even if the customHeight is explicitly
        /// set to false. Custom height means no auto-sizing by Excel on load, so if row has this
        /// attribute, it stops Excel from auto-sizing the height of a row to fit the content on load.
        /// </remarks>
        public Double? DyDescent { get; set; }

        /// <summary>
        /// Should cells in the row display phonetic? This doesn't actually affect whether the phonetic are
        /// shown in the row, that depends entirely on the <see cref="IXLCell.ShowPhonetic"/> property
        /// of a cell. This property determines whether a new cell in the row will have it's phonetic turned on
        /// (and also the state of the "Show or hide phonetic" in Excel when whole row is selected).
        /// Default is <c>false</c>.
        /// </summary>
        public Boolean ShowPhonetic
        {
            get => _flags.HasFlag(XlRowFlags.ShowPhonetic);
            set
            {
                if (value)
                    _flags |= XlRowFlags.ShowPhonetic;
                else
                    _flags &= ~XlRowFlags.ShowPhonetic;
            }
        }

        public Boolean Loading
        {
            get => _flags.HasFlag(XlRowFlags.Loading);
            set
            {
                if (value)
                    _flags |= XlRowFlags.Loading;
                else
                    _flags &= ~XlRowFlags.Loading;
            }
        }

        /// <summary>
        /// Does row have an individual height or is it derived from the worksheet <see cref="XLWorksheet.RowHeight"/>?
        /// </summary>
        public Boolean HeightChanged
        {
            get => _flags.HasFlag(XlRowFlags.HeightChanged);
            private set
            {
                if (value)
                    _flags |= XlRowFlags.HeightChanged;
                else
                    _flags &= ~XlRowFlags.HeightChanged;
            }
        }

        #region IXLRow Members

        public Double Height
        {
            get { return _height; }
            set
            {
                if (!Loading)
                    HeightChanged = true;

                _height = value;
            }
        }

        IXLCells IXLRow.Cells(String cellsInRow) => Cells(cellsInRow);

        IXLCells IXLRow.Cells(Int32 firstColumn, Int32 lastColumn) => Cells(firstColumn, lastColumn);

        public void ClearHeight()
        {
            Height = Worksheet.RowHeight;
            HeightChanged = false;
        }

        public void Delete()
        {
            int rowNumber = RowNumber();
            AsRange().Delete(XLShiftDeletedCells.ShiftCellsUp, areRowsMoved: true);
            Worksheet.DeleteRow(rowNumber);

            // The other comments keep the row above them.
            Worksheet.Internals.CellsCollection.LimitRowOffsetsOfComments(rowNumber);
        }

        public new IXLRows InsertRowsBelow(Int32 numberOfRows)
        {
            int rowNum = RowNumber();

            // Check before the rows collection changes.
            XLWorksheet.ThrowIfInsertDoesNotFit(rowNum + 1, numberOfRows, rows: true);
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(Worksheet, rows: true, rowNum + 1, numberOfRows))
            {
                Worksheet.Internals.RowsCollection.ShiftRowsDown(rowNum + 1, numberOfRows);
                var asRange = Worksheet.Row(rowNum).AsRange();
                asRange.InsertRowsBelowVoid(true, numberOfRows);
            }

            var newRows = Worksheet.Rows(rowNum + 1, rowNum + numberOfRows);
            var cellFormats = Worksheet.Internals.ColumnsCollection.Keys
                .Select(column => (Column: column, Format: Worksheet.GetStyleValue(new Point(rowNum, column))))
                .ToList();

            // No filter can show a new row below the filter.
            var isHidden = IsHidden && !Worksheet.IsLastFilteredRow(rowNum);
            foreach (var newRow in newRows)
            {
                var internalRow = Worksheet.Internals.RowsCollection[newRow.RowNumber()];
                internalRow._height = Height;
                internalRow.HeightChanged = HeightChanged;
                internalRow.FormatValue = FormatValue; // Is within a worbook
                internalRow.Collapsed = Collapsed;
                internalRow.IsHidden = isHidden;
                internalRow._outlineLevel = OutlineLevel;

                // A new row gives a format to its cells in the columns that the sheet has. At that time, the row has no format.
                foreach (var (column, format) in cellFormats)
                    Worksheet.Cell(internalRow.RowNumber(), column).FormatValue = format;
            }

            return newRows;
        }

        public new IXLRows InsertRowsAbove(Int32 numberOfRows)
        {
            int rowNum = RowNumber();
            if (rowNum > 1)
            {
                return Worksheet.Row(rowNum - 1).InsertRowsBelow(numberOfRows);
            }

            XLWorksheet.ThrowIfInsertDoesNotFit(rowNum, numberOfRows, rows: true);
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(Worksheet, rows: true, rowNum, numberOfRows))
            {
                Worksheet.Internals.RowsCollection.ShiftRowsDown(rowNum, numberOfRows);

                // Do not make the new row here. It gives a format to its cells, and these cells still have to move.
                Worksheet.Range(rowNum, 1, rowNum, XLHelper.MaxColumnNumber).InsertRowsAboveVoid(true, numberOfRows);
            }

            return Worksheet.Rows(rowNum, rowNum + numberOfRows - 1);
        }

        public new IXLRow Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            base.Clear(clearOptions);
            return this;
        }

        public IXLCell Cell(Int32 columnNumber)
        {
            return Cell(1, columnNumber);
        }

        public override XLCell Cell(String columnLetter)
        {
            return Cell(1, columnLetter);
        }

        IXLCell IXLRow.Cell(string columnLetter)
        {
            return Cell(columnLetter);
        }

        public override IXLCells Cells()
        {
            return Cells(true, XLCellsUsedOptions.All);
        }

        public override XLCells Cells(Boolean usedCellsOnly)
        {
            if (usedCellsOnly)
                return Cells(true, XLCellsUsedOptions.AllContents);
            else
            {
                var firstCell = FirstCellUsed();
                var lastCell = LastCellUsed();

                // A row without used cells has no cells between the first and the last used cell.
                if (firstCell is null || lastCell is null)
                    return Cells(true, XLCellsUsedOptions.AllContents);

                return Cells(firstCell.Address.ColumnNumber, lastCell.Address.ColumnNumber);
            }
        }

        public override XLCells Cells(String cellsInRow)
        {
            var retVal = new XLCells(Worksheet, false, XLCellsUsedOptions.AllContents);
            var rangePairs = cellsInRow.Split(',');
            foreach (string pair in rangePairs)
                retVal.Add(Range(pair.Trim()).RangeAddress);
            return retVal;
        }

        public XLCells Cells(Int32 firstColumn, Int32 lastColumn)
        {
            return Cells(firstColumn + ":" + lastColumn);
        }

        public IXLCells Cells(String firstColumn, String lastColumn)
        {
            return Cells(XLHelper.GetColumnNumberFromLetter(firstColumn) + ":"
                         + XLHelper.GetColumnNumberFromLetter(lastColumn));
        }

        public IXLRow AdjustToContents(Int32 startColumn)
        {
            return AdjustToContents(startColumn, XLHelper.MaxColumnNumber);
        }

        public IXLRow AdjustToContents(Int32 startColumn, Int32 endColumn)
        {
            return AdjustToContents(startColumn, endColumn, 0, Double.MaxValue);
        }

        public IXLRow AdjustToContents(Double minHeight, Double maxHeight)
        {
            return AdjustToContents(1, XLHelper.MaxColumnNumber, minHeight, maxHeight);
        }

        public IXLRow AdjustToContents(Int32 startColumn, Double minHeight, Double maxHeight)
        {
            return AdjustToContents(startColumn, XLHelper.MaxColumnNumber, minHeight, maxHeight);
        }

        public IXLRow AdjustToContents(Int32 startColumn, Int32 endColumn, Double minHeightPt, Double maxHeightPt)
        {
            var engine = Worksheet.Workbook.GraphicEngine;
            var dpi = new Dpi(Worksheet.Workbook.DpiX, Worksheet.Workbook.DpiY);

            var rowHeightPx = CalculateMinRowHeight(startColumn, endColumn, engine, dpi);

            var rowHeightPt = XLHelper.PixelsToPoints(rowHeightPx, dpi.Y);
            if (rowHeightPt <= 0)
                rowHeightPt = Worksheet.RowHeight;

            if (minHeightPt > rowHeightPt)
                rowHeightPt = minHeightPt;

            if (maxHeightPt < rowHeightPt)
                rowHeightPt = maxHeightPt;

            Height = rowHeightPt;

            return this;
        }

        private int CalculateMinRowHeight(int startColumn, int endColumn, IXLGraphicEngine engine, Dpi dpi)
        {
            var glyphs = new List<GlyphBox>();
            var rowHeightPx = 0;
            foreach (var cell in Row(startColumn, endColumn).CellsUsed().Cast<XLCell>())
            {
                // Clear maintains capacity -> reduce need for GC
                glyphs.Clear();

                if (cell.IsMerged())
                    continue;

                var cellFormat = Worksheet.GetStyleValue(cell.Point);

                cell.GetGlyphBoxes(engine, dpi, glyphs);
                var cellHeightPx = (int)Math.Ceiling(GetContentHeight(cellFormat.Alignment.TextRotation.Value, glyphs));

                rowHeightPx = Math.Max(cellHeightPx, rowHeightPx);
            }

            return rowHeightPx;
        }

        private static double GetContentHeight(int textRotationDeg, List<GlyphBox> glyphs)
        {
            if (textRotationDeg == 0)
            {
                var textHeight = 0d;
                var lineMaxHeight = 0d;
                foreach (var glyph in glyphs)
                {
                    if (!glyph.IsLineBreak)
                    {
                        var cellHeightPx = glyph.LineHeight;
                        lineMaxHeight = Math.Max(cellHeightPx, lineMaxHeight);
                    }
                    else
                    {
                        // At the end of each line, add height of the line to total height.
                        textHeight += lineMaxHeight;
                        lineMaxHeight = 0d;
                    }
                }

                // If the last line ends without EOL, it must be also counted
                textHeight += lineMaxHeight;

                return textHeight;
            }
            else if (textRotationDeg == 255)
            {
                // Glyphs are vertically aligned.
                var textHeight = glyphs.Sum(static g => g.LineHeight);
                return textHeight;
            }
            else
            {
                // Rotated text
                var width = 0d;
                var height = 0d;
                foreach (var glyph in glyphs)
                {
                    width += glyph.AdvanceWidth;
                    height = Math.Max(glyph.LineHeight, height);
                }

                // A negative angle turns the text down. It needs the same space as a positive angle.
                textRotationDeg = Math.Abs(textRotationDeg);
                var projectedWidth = Math.Sin(XLHelper.DegToRad(textRotationDeg)) * width;
                var projectedHeight = Math.Cos(XLHelper.DegToRad(textRotationDeg)) * height;
                return projectedWidth + projectedHeight;
            }
        }

        public IXLRow Hide()
        {
            IsHidden = true;
            return this;
        }

        public IXLRow Unhide()
        {
            IsHidden = false;
            return this;
        }

        public Boolean IsHidden
        {
            get => _flags.HasFlag(XlRowFlags.IsHidden);
            set
            {
                if (value)
                    _flags |= XlRowFlags.IsHidden;
                else
                    _flags &= ~XlRowFlags.IsHidden;
            }
        }

        public Int32 OutlineLevel
        {
            get { return _outlineLevel; }
            set
            {
                if (value is < 0 or > XLHelper.MaxOutlineLevel)
                    throw new ArgumentOutOfRangeException(nameof(value), $"Outline level must be between 0 and {XLHelper.MaxOutlineLevel}.");

                _outlineLevel = value;
            }
        }

        public IXLRow Group()
        {
            return Group(false);
        }

        public IXLRow Group(Int32 outlineLevel)
        {
            return Group(outlineLevel, false);
        }

        public IXLRow Ungroup()
        {
            return Ungroup(false);
        }

        public IXLRow Group(Boolean collapse)
        {
            if (OutlineLevel < XLHelper.MaxOutlineLevel)
                OutlineLevel += 1;

            Collapsed = collapse;
            return this;
        }

        public IXLRow Group(Int32 outlineLevel, Boolean collapse)
        {
            OutlineLevel = outlineLevel;
            Collapsed = collapse;
            return this;
        }

        public IXLRow Ungroup(Boolean ungroupFromAll)
        {
            if (ungroupFromAll)
                OutlineLevel = 0;
            else
            {
                if (OutlineLevel > 0)
                    OutlineLevel -= 1;
            }
            return this;
        }

        public IXLRow Collapse()
        {
            Collapsed = true;
            return Hide();
        }

        public IXLRow Expand()
        {
            Collapsed = false;
            return Unhide();
        }

        public Int32 CellCount()
        {
            return RangeAddress.LastAddress.ColumnNumber - RangeAddress.FirstAddress.ColumnNumber + 1;
        }

        public new IXLRow Sort()
        {
            return SortLeftToRight();
        }

        public new IXLRow SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false,
                                          Boolean ignoreBlanks = true)
        {
            base.SortLeftToRight(sortOrder, matchCase, ignoreBlanks);
            return this;
        }

        IXLRangeRow IXLRow.CopyTo(IXLCell target)
        {
            var copy = AsRange().CopyTo(target);
            return copy.Row(1);
        }

        IXLRangeRow IXLRow.CopyTo(IXLRangeBase target)
        {
            var copy = AsRange().CopyTo(target);
            return copy.Row(1);
        }

        public IXLRow CopyTo(IXLRow row)
        {
            // Check the copy and read its data before the first change, because both steps can throw.
            var source = AsRange();
            var target = (XLCell)row.FirstCell();
            var prepared = target.PrepareRangeCopy(source);
            row.Clear();
            var newRow = (XLRow)row;
            CopyPropertiesTo(newRow);

            // The clear keeps the format of the target row, and a row without a format has the formats of its own sheet.
            var isInSheet = newRow.Worksheet == Worksheet;
            if (FormatValue is null)
                newRow.FormatValue = isInSheet ? null : GetFormatForRowOf(newRow.Worksheet);

            target.CopyFrom(source, prepared);
            if (FormatValue is null && !isInSheet)
                CopyColumnFormatsTo(newRow);

            // The clear removed the cells that a new row gets in the columns of the sheet. A later change of the format of
            // the row or a column needs them.
            foreach (var columnNumber in newRow.Worksheet.Internals.ColumnsCollection.Keys)
                newRow.Worksheet.Cell(newRow.RowNumber(), columnNumber).PingStyle();

            return newRow;
        }

        /// <summary>
        /// Get the format for a copy of this row, which has no format, in a different sheet.
        /// </summary>
        /// <returns>The format of this sheet or <c>null</c>, if the empty cells of the other sheet already have it.</returns>
        private XLCellFormatValue? GetFormatForRowOf(XLWorksheet targetSheet)
        {
            var sheetFormat = GetFormatFor(targetSheet, Worksheet.GetFormat());
            var targetColumns = targetSheet.Internals.ColumnsCollection;
            var hasSheetFormat = XLCellFormatValue.AreSame(sheetFormat, targetSheet.GetFormat()) &&
                                 HasSheetFormat(targetColumns.Tail) &&
                                 targetColumns.Values.All(HasSheetFormat);
            return hasSheetFormat ? null : sheetFormat;

            bool HasSheetFormat(IXLFormatContainer? column)
            {
                return column?.FormatValue is not { } format || XLCellFormatValue.AreSame(format, sheetFormat);
            }
        }

        /// <summary>
        /// Give the format of the columns to the cells of a row in a different sheet. The copy of the cells skips a cell
        /// that has the format of its column.
        /// </summary>
        private void CopyColumnFormatsTo(XLRow newRow)
        {
            var sheetFormat = Worksheet.GetFormat();
            foreach (var (columnNumber, column) in Worksheet.Internals.ColumnsCollection)
            {
                if (column.FormatValue is null || XLCellFormatValue.AreSame(column.FormatValue, sheetFormat))
                    continue;

                var format = Worksheet.GetStyleValue(new Point(RowNumber(), columnNumber));
                newRow.Worksheet.Cell(newRow.RowNumber(), columnNumber).FormatValue = GetFormatFor(newRow.Worksheet, format);
            }
        }

        /// <summary>
        /// Get a format of this sheet for a different sheet. Only a different workbook needs a search of the format.
        /// </summary>
        private XLCellFormatValue GetFormatFor(XLWorksheet targetSheet, XLCellFormatValue format)
        {
            return targetSheet.Workbook == Worksheet.Workbook ? format : targetSheet.Workbook.Styles.GetRegisteredCellFormat(format);
        }

        /// <summary>
        /// Copy the height, the visibility and the format of the row. The method does not copy the cells.
        /// </summary>
        /// <param name="newRow">The row that gets the properties.</param>
        internal void CopyPropertiesTo(XLRow newRow)
        {
            newRow._height = _height;
            newRow.HeightChanged = HeightChanged;
            newRow.IsHidden = IsHidden;
            if (FormatValue is not null)
            {
                newRow.FormatValue = newRow.Worksheet.Workbook.Styles.GetRegisteredCellFormat(GetFormat());
            }
        }

        public IXLRangeRow Row(Int32 start, Int32 end)
        {
            return Range(1, start, 1, end).Row(1);
        }

        public IXLRangeRow Row(IXLCell start, IXLCell end)
        {
            return Row(start.Address.ColumnNumber, end.Address.ColumnNumber);
        }

        public IXLRangeRows Rows(String rows)
        {
            var retVal = new XLRangeRows(Worksheet);
            var rowPairs = rows.Split(',');
            foreach (string pair in rowPairs)
                AsRange().Rows(pair.Trim()).ForEach(retVal.Add);

            return retVal;
        }

        public IXLRow AddHorizontalPageBreak()
        {
            Worksheet.PageSetup.AddHorizontalPageBreak(RowNumber());
            return this;
        }

        public IXLRangeRow? RowUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents)
        {
            var firstCell = FirstCellUsed(options);
            var lastCell = LastCellUsed(options);
            if (firstCell is null || lastCell is null)
                return null;

            return Row(firstCell, lastCell);
        }

        #endregion IXLRow Members


        #region IXLFormatContainer

        /// <remarks>
        /// Format of a row or <c>null</c> for not defined format.
        /// </remarks>
        /// <inheritdoc cref="IXLFormatContainer.FormatValue"/>
        public XLCellFormatValue? FormatValue { get; set; }

        internal override XLCellFormat Format => XLCellFormat.ForRow(this);

        private XLCellFormatValue GetFormat()
        {
            return FormatValue ?? Worksheet.Workbook.Styles.DefaultCellFormat;
        }

        #endregion

        public override XLRange AsRange()
        {
            return Range(1, 1, 1, XLHelper.MaxColumnNumber);
        }

        internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
        {
            //do nothing
        }

        internal override void WorksheetRangeShiftedRows(XLRange range, int rowsShifted)
        {
            // rows are shifted by XLRowCollection
        }

        internal void SetRowNumber(Int32 row)
        {
            RangeAddress = new XLRangeAddress(
                new XLAddress(Worksheet, row, 1, RangeAddress.FirstAddress.FixedRow,
                              RangeAddress.FirstAddress.FixedColumn),
                new XLAddress(Worksheet,
                              row,
                              XLHelper.MaxColumnNumber,
                              RangeAddress.LastAddress.FixedRow,
                              RangeAddress.LastAddress.FixedColumn));
        }

        public override XLRange Range(String rangeAddressStr)
        {
            String rangeAddressToUse;
            if (rangeAddressStr.Contains(':') || rangeAddressStr.Contains('-'))
            {
                if (rangeAddressStr.Contains('-'))
                    rangeAddressStr = rangeAddressStr.Replace('-', ':');

                var arrRange = rangeAddressStr.Split(':');
                string firstPart = arrRange[0];
                string secondPart = arrRange[1];
                rangeAddressToUse = FixRowAddress(firstPart) + ":" + FixRowAddress(secondPart);
            }
            else
                rangeAddressToUse = FixRowAddress(rangeAddressStr);

            var rangeAddress = new XLRangeAddress(Worksheet, rangeAddressToUse);
            return Range(rangeAddress);
        }

        public IXLRow AdjustToContents()
        {
            return AdjustToContents(1);
        }

        private XLRow RowShift(Int32 rowsToShift)
        {
            return Worksheet.Row(RowNumber() + rowsToShift);
        }

        #region XLRow Above

        IXLRow IXLRow.RowAbove()
        {
            return RowAbove();
        }

        IXLRow IXLRow.RowAbove(Int32 step)
        {
            return RowAbove(step);
        }

        public XLRow RowAbove()
        {
            return RowAbove(1);
        }

        public XLRow RowAbove(Int32 step)
        {
            return RowShift(step * -1);
        }

        #endregion XLRow Above

        #region XLRow Below

        IXLRow IXLRow.RowBelow()
        {
            return RowBelow();
        }

        IXLRow IXLRow.RowBelow(Int32 step)
        {
            return RowBelow(step);
        }

        public XLRow RowBelow()
        {
            return RowBelow(1);
        }

        public XLRow RowBelow(Int32 step)
        {
            return RowShift(step);
        }

        #endregion XLRow Below

        public override Boolean IsEmpty()
        {
            return IsEmpty(XLCellsUsedOptions.AllContents);
        }

        public override Boolean IsEmpty(XLCellsUsedOptions options)
        {
            if (options.HasFlag(XLCellsUsedOptions.NormalFormats) && FormatValue is not null)
                return false;

            return base.IsEmpty(options);
        }

        public override Boolean IsEntireRow()
        {
            return true;
        }

        public override Boolean IsEntireColumn()
        {
            return false;
        }

        /// <summary>
        /// Flag enum to save space, instead of wasting byte for each flag.
        /// </summary>
        [Flags]
        private enum XlRowFlags : byte
        {
            Collapsed = 1,
            IsHidden = 2,
            ShowPhonetic = 4,
            HeightChanged = 8,
            Loading = 16
        }
    }
}
