using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Graphics;
using ClosedXML.Utils;

namespace ClosedXML.Excel
{
    internal class XLColumn : XLRangeBase, IXLColumn, IXLFormatContainer
    {
        private int _outlineLevel;

        /// <summary>
        /// The direct constructor should only be used in <see cref="XLWorksheet.RangeFactory"/>.
        /// </summary>
        public XLColumn(XLWorksheet worksheet, Int32 column)
            : base(XLRangeAddress.EntireColumn(worksheet, column))
        {
            SetColumnNumber(column);

            Width = worksheet.ColumnWidth;
        }

        /// <summary>
        /// Get area of this column.
        /// </summary>
        internal XLColumnArea Area => new(Worksheet.Name, ColumnNumber());

        public override XLRangeType RangeType
        {
            get { return XLRangeType.Column; }
        }

        public Boolean Collapsed { get; set; }

        #region IXLColumn Members

        public Double Width { get; set; }

        IXLCells IXLColumn.Cells(String cellsInColumn) => Cells(cellsInColumn);

        IXLCells IXLColumn.Cells(Int32 firstRow, Int32 lastRow) => Cells(firstRow, lastRow);

        public void Delete()
        {
            int columnNumber = ColumnNumber();
            Delete(XLShiftDeletedCells.ShiftCellsLeft);
            Worksheet.DeleteColumn(columnNumber);
        }

        public new IXLColumn Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            base.Clear(clearOptions);
            return this;
        }

        public IXLCell Cell(Int32 rowNumber)
        {
            return Cell(rowNumber, 1);
        }

        public override XLCells Cells(String cellsInColumn)
        {
            var retVal = new XLCells(Worksheet, false, XLCellsUsedOptions.All);
            var rangePairs = cellsInColumn.Split(',');
            foreach (string pair in rangePairs)
                retVal.Add(Range(pair.Trim()).RangeAddress);
            return retVal;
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

                // A column without used cells has no cells between the first and the last used cell.
                if (firstCell is null || lastCell is null)
                    return Cells(true, XLCellsUsedOptions.AllContents);

                return Cells(firstCell.Address.RowNumber, lastCell.Address.RowNumber);
            }
        }

        public XLCells Cells(Int32 firstRow, Int32 lastRow)
        {
            return Cells(firstRow + ":" + lastRow);
        }

        public new IXLColumns InsertColumnsAfter(Int32 numberOfColumns)
        {
            int columnNum = ColumnNumber();

            // Check before the columns collection changes.
            XLWorksheet.ThrowIfInsertDoesNotFit(columnNum + 1, numberOfColumns, rows: false);
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(Worksheet, rows: false, columnNum + 1, numberOfColumns))
            {
                Worksheet.Internals.ColumnsCollection.ShiftColumnsRight(columnNum + 1, numberOfColumns);
                Worksheet.Column(columnNum).InsertColumnsAfterVoid(true, numberOfColumns);
            }
            var newColumns = Worksheet.Columns(columnNum + 1, columnNum + numberOfColumns);
            foreach (var newColumn in newColumns)
            {
                var internalColumn = Worksheet.Internals.ColumnsCollection[newColumn.ColumnNumber()];
                internalColumn.Width = Width;
                internalColumn.FormatValue = FormatValue; // Is within a worbook
                internalColumn.Collapsed = Collapsed;
                internalColumn.IsHidden = IsHidden;

                // The sheet counts the outline levels of its columns, so use the property.
                internalColumn.OutlineLevel = OutlineLevel;

                // A new column gives a format to its cells in the rows that the sheet has. At that time, the column has no format.
                foreach (var row in Worksheet.Internals.RowsCollection.Keys)
                    Worksheet.Cell(row, internalColumn.ColumnNumber()).FormatValue = Worksheet.GetStyleValue(new Point(row, columnNum));
            }

            return newColumns;
        }

        public new IXLColumns InsertColumnsBefore(Int32 numberOfColumns)
        {
            int columnNum = ColumnNumber();
            if (columnNum > 1)
            {
                return Worksheet.Column(columnNum - 1).InsertColumnsAfter(numberOfColumns);
            }

            XLWorksheet.ThrowIfInsertDoesNotFit(columnNum, numberOfColumns, rows: false);
            using (ArrayFormulaShiftCheck.BeginInsertOfLines(Worksheet, rows: false, columnNum, numberOfColumns))
            {
                Worksheet.Internals.ColumnsCollection.ShiftColumnsRight(columnNum, numberOfColumns);

                // Do not make the new column here. It gives a format to its cells, and these cells still have to move.
                Worksheet.Range(1, columnNum, XLHelper.MaxRowNumber, columnNum).InsertColumnsBeforeVoid(true, numberOfColumns);
            }

            return Worksheet.Columns(columnNum, columnNum + numberOfColumns - 1);
        }

        public IXLColumn AdjustToContents()
        {
            return AdjustToContents(1);
        }

        public IXLColumn AdjustToContents(Int32 startRow)
        {
            return AdjustToContents(startRow, XLHelper.MaxRowNumber);
        }

        public IXLColumn AdjustToContents(Int32 startRow, Int32 endRow)
        {
            return AdjustToContents(startRow, endRow, 0, Double.MaxValue);
        }

        public IXLColumn AdjustToContents(Double minWidth, Double maxWidth)
        {
            return AdjustToContents(1, XLHelper.MaxRowNumber, minWidth, maxWidth);
        }

        public IXLColumn AdjustToContents(Int32 startRow, Double minWidth, Double maxWidth)
        {
            return AdjustToContents(startRow, XLHelper.MaxRowNumber, minWidth, maxWidth);
        }

        public IXLColumn AdjustToContents(Int32 startRow, Int32 endRow, Double minWidthNoC, Double maxWidthNoC)
        {
            var engine = Worksheet.Workbook.GraphicEngine;
            var dpi = new Dpi(Worksheet.Workbook.DpiX, Worksheet.Workbook.DpiY);
            var columnWidthPx = CalculateMinColumnWidth(startRow, endRow, engine, dpi);

            // Maximum digit width of the Normal style, rounded to pixels, so Calibri at 11 pts returns 7 pixels MDW (the correct value)
            var mdw = Worksheet.Workbook.MaxDigitWidth;

            var minWidthInPx = Math.Ceiling(XLHelper.NoCToPixels(minWidthNoC, mdw));
            if (columnWidthPx < minWidthInPx)
                columnWidthPx = (int)minWidthInPx;

            var maxWidthInPx = Math.Ceiling(XLHelper.NoCToPixels(maxWidthNoC, mdw));
            if (columnWidthPx > maxWidthInPx)
                columnWidthPx = (int)maxWidthInPx;

            var colMaxWidth = XLHelper.PixelToNoC(columnWidthPx, mdw);

            // If there is nothing in the column, use worksheet column width.
            if (colMaxWidth <= 0)
                colMaxWidth = Worksheet.ColumnWidth;

            Width = colMaxWidth;

            return this;
        }

        /// <summary>
        /// Calculate column width in pixels according to the content of cells.
        /// </summary>
        /// <param name="startRow">First row number whose content is used for determination.</param>
        /// <param name="endRow">Last row number whose content is used for determination.</param>
        /// <param name="engine">Engine to determine size of glyphs.</param>
        /// <param name="dpi">DPI of the worksheet.</param>
        private int CalculateMinColumnWidth(int startRow, int endRow, IXLGraphicEngine engine, Dpi dpi)
        {
            var autoFilterRows = new List<Int32>();
            if (this.Worksheet.AutoFilter != null && Worksheet.AutoFilter.Range != null)
                autoFilterRows.Add(this.Worksheet.AutoFilter.Range.FirstRow().RowNumber());

            autoFilterRows.AddRange(Worksheet.Tables
                .Select<XLTable, IXLRange?>(t => t.AutoFilter?.Range)
                .OfType<IXLRange>()
                .Select(range => range.FirstRow().RowNumber())
                .Where(rowNumber => !autoFilterRows.Contains(rowNumber)));

            // Cache MDW for each font to avoid too many allocations
            var scaledMdwMap = new Dictionary<XLFontFormatValue, double>(ReferenceEqualityComparer<XLFontFormatValue>.Instance);

            // Reusable buffer
            var glyphs = new List<GlyphBox>();
            var columnWidthPx = 0;
            foreach (var cell in Column(startRow, endRow).CellsUsed())
            {
                // Clear maintains capacity -> reduce need for GC
                glyphs.Clear();

                if (cell.IsMerged())
                    continue;

                var cellStyle = Worksheet.GetStyleValue(cell.Point);

                cell.GetGlyphBoxes(engine, dpi, glyphs);
                var textWidthPx = (int)Math.Ceiling(GetContentWidth(cellStyle.Alignment.TextRotation.Value, glyphs));

                if (!scaledMdwMap.TryGetValue(cellStyle.Font, out var scaledMdw))
                {
                    var mdw = engine.GetMaxDigitWidth(cellStyle.Font.ToFontBase(), dpi.X);
                    scaledMdw = Math.Round(mdw, MidpointRounding.AwayFromZero);
                    scaledMdwMap.Add(cellStyle.Font, scaledMdw);
                }

                // Not sure about rounding, but larger is probably better, so use ceiling.
                // Due to mismatched rendering, add 3% instead of 1.75%, to have additional space.
                var oneSidePadding = (int)Math.Ceiling(textWidthPx * 0.03 + scaledMdw / 4);

                // Cell width if calculated as content width + padding on each side of a content.
                // The one side padding is roughly 1.75% of content + MDW/4.
                // The additional pixel is there for lines between cells.
                var cellWidthPx = textWidthPx + 2 * oneSidePadding + 1;

                if (autoFilterRows.Contains(cell.Address.RowNumber))
                {
                    // Autofilter arrow is 16px at 96dpi, scaling through DPI, e.g. 20px at 120dpi
                    cellWidthPx += (int)Math.Round(16d * dpi.X / 96d, MidpointRounding.AwayFromZero);
                }

                columnWidthPx = Math.Max(cellWidthPx, columnWidthPx);
            }

            return columnWidthPx;
        }

        private static double GetContentWidth(int textRotationDeg, List<GlyphBox> glyphs)
        {
            if (textRotationDeg == 0)
            {
                var maxTextWidth = 0d;
                var lineTextWidth = 0d;
                foreach (var glyph in glyphs)
                {
                    if (!glyph.IsLineBreak)
                    {
                        lineTextWidth += glyph.AdvanceWidth;
                        maxTextWidth = Math.Max(lineTextWidth, maxTextWidth);
                    }
                    else
                        lineTextWidth = 0;
                }

                return maxTextWidth;
            }
            if (textRotationDeg == 255)
            {
                // Glyphs are arranged vertically, top to bottom.
                var maxGlyphWidth = 0d;
                foreach (var grapheme in glyphs)
                    maxGlyphWidth = Math.Max(grapheme.AdvanceWidth, maxGlyphWidth);

                return maxGlyphWidth;
            }
            else
            {
                // Glyphs are rotated
                if (textRotationDeg > 90)
                    textRotationDeg = 90 - textRotationDeg;

                // A negative angle turns the text down. It needs the same space as a positive angle.
                textRotationDeg = Math.Abs(textRotationDeg);

                var totalWidth = 0d;
                var maxHeight = 0d;
                foreach (var glyph in glyphs)
                {
                    totalWidth += glyph.AdvanceWidth;
                    maxHeight = Math.Max(maxHeight, glyph.LineHeight);
                }

                var projectedHeight = maxHeight * Math.Cos(XLHelper.DegToRad(90 - textRotationDeg));
                var projectedWidth = totalWidth * Math.Cos(XLHelper.DegToRad(textRotationDeg));
                return projectedWidth + projectedHeight;
            }
        }

        public IXLColumn Hide()
        {
            IsHidden = true;
            return this;
        }

        public IXLColumn Unhide()
        {
            IsHidden = false;
            return this;
        }

        public Boolean IsHidden { get; set; }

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

        public IXLColumn Group()
        {
            return Group(false);
        }

        public IXLColumn Group(Boolean collapse)
        {
            if (OutlineLevel < XLHelper.MaxOutlineLevel)
                OutlineLevel += 1;

            Collapsed = collapse;
            return this;
        }

        public IXLColumn Group(Int32 outlineLevel)
        {
            return Group(outlineLevel, false);
        }

        public IXLColumn Group(Int32 outlineLevel, Boolean collapse)
        {
            OutlineLevel = outlineLevel;
            Collapsed = collapse;
            return this;
        }

        public IXLColumn Ungroup()
        {
            return Ungroup(false);
        }

        public IXLColumn Ungroup(Boolean ungroupFromAll)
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

        public IXLColumn Collapse()
        {
            Collapsed = true;
            return Hide();
        }

        public IXLColumn Expand()
        {
            Collapsed = false;
            return Unhide();
        }

        public Int32 CellCount()
        {
            return RangeAddress.LastAddress.ColumnNumber - RangeAddress.FirstAddress.ColumnNumber + 1;
        }

        public IXLColumn Sort(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false,
                              Boolean ignoreBlanks = true)
        {
            Sort(1, sortOrder, matchCase, ignoreBlanks);
            return this;
        }

        IXLRangeColumn IXLColumn.Column(Int32 start, Int32 end) => Column(start, end);

        IXLRangeColumn IXLColumn.CopyTo(IXLCell target)
        {
            var copy = AsRange().CopyTo(target);
            return copy.Column(1);
        }

        IXLRangeColumn IXLColumn.CopyTo(IXLRangeBase target)
        {
            var copy = AsRange().CopyTo(target);
            return copy.Column(1);
        }

        public IXLColumn CopyTo(IXLColumn column)
        {
            // Check the copy and read its data before the first change, because both steps can throw.
            var target = (XLCell)column.FirstCell();
            var prepared = target.PrepareRangeCopy(this);
            var newColumn = (XLColumn)column;
            using var checkResumer = ArrayFormulaShiftCheck.BeginWrite([newColumn]);
            CopyPropertiesTo(newColumn);
            target.CopyFrom(this, prepared);

            return newColumn;
        }

        /// <summary>
        /// Copy the width, the format and the visibility of the column. The method does not copy the cells.
        /// </summary>
        /// <param name="newColumn">The column that gets the properties.</param>
        internal void CopyPropertiesTo(XLColumn newColumn)
        {
            newColumn.Width = Width;
            newColumn.FormatValue = newColumn.Worksheet.Workbook.Styles.GetRegisteredCellFormat(GetFormat());
            newColumn.IsHidden = IsHidden;
        }

        public XLRangeColumn Column(Int32 start, Int32 end)
        {
            return Range(start, 1, end, 1).Column(1);
        }

        public IXLRangeColumn Column(IXLCell start, IXLCell end)
        {
            return Column(start.Address.RowNumber, end.Address.RowNumber);
        }

        public IXLRangeColumns Columns(String columns)
        {
            var retVal = new XLRangeColumns(Worksheet);
            var columnPairs = columns.Split(',');
            foreach (string pair in columnPairs)
                AsRange().Columns(pair.Trim()).ForEach(retVal.Add);
            return retVal;
        }

        /// <summary>
        ///   Adds a vertical page break after this column.
        /// </summary>
        public IXLColumn AddVerticalPageBreak()
        {
            Worksheet.PageSetup.AddVerticalPageBreak(ColumnNumber());
            return this;
        }

        public IXLRangeColumn? ColumnUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents)
        {
            var firstCell = FirstCellUsed(options);
            var lastCell = LastCellUsed(options);
            if (firstCell is null || lastCell is null)
                return null;

            return Column(firstCell, lastCell);
        }

        #endregion IXLColumn Members

        #region IXLFormatContainer

        /// <remarks>
        /// Format of the column or <c>null</c> for default format.
        /// </remarks>
        /// <inheritdoc cref="IXLFormatContainer.FormatValue"/>
        public XLCellFormatValue? FormatValue { get; set; }

        internal override XLCellFormat Format => XLCellFormat.ForColumn(this);

        private XLCellFormatValue GetFormat()
        {
            return FormatValue ?? Worksheet.GetFormat();
        }

        #endregion

        public override XLRange AsRange()
        {
            return Range(1, 1, XLHelper.MaxRowNumber, 1);
        }

        internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
        {
            return; // Columns are shifted by XLColumnCollection
        }

        internal override void WorksheetRangeShiftedRows(XLRange range, int rowsShifted)
        {
            //do nothing
        }

        internal void SetColumnNumber(int column)
        {
            RangeAddress = new XLRangeAddress(
                new XLAddress(Worksheet,
                              1,
                              column,
                              RangeAddress.FirstAddress.FixedRow,
                              RangeAddress.FirstAddress.FixedColumn),
                new XLAddress(Worksheet,
                              XLHelper.MaxRowNumber,
                              column,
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
                rangeAddressToUse = FixColumnAddress(firstPart) + ":" + FixColumnAddress(secondPart);
            }
            else
                rangeAddressToUse = FixColumnAddress(rangeAddressStr);

            var rangeAddress = new XLRangeAddress(Worksheet, rangeAddressToUse);
            return Range(rangeAddress);
        }

        public IXLRangeColumn Range(int firstRow, int lastRow)
        {
            return Range(firstRow, 1, lastRow, 1).Column(1);
        }

        private XLColumn ColumnShift(Int32 columnsToShift)
        {
            return Worksheet.Column(ColumnNumber() + columnsToShift);
        }

        #region XLColumn Left

        IXLColumn IXLColumn.ColumnLeft()
        {
            return ColumnLeft();
        }

        IXLColumn IXLColumn.ColumnLeft(Int32 step)
        {
            return ColumnLeft(step);
        }

        public XLColumn ColumnLeft()
        {
            return ColumnLeft(1);
        }

        public XLColumn ColumnLeft(Int32 step)
        {
            return ColumnShift(step * -1);
        }

        #endregion XLColumn Left

        #region XLColumn Right

        IXLColumn IXLColumn.ColumnRight()
        {
            return ColumnRight();
        }

        IXLColumn IXLColumn.ColumnRight(Int32 step)
        {
            return ColumnRight(step);
        }

        public XLColumn ColumnRight()
        {
            return ColumnRight(1);
        }

        public XLColumn ColumnRight(Int32 step)
        {
            return ColumnShift(step);
        }

        #endregion XLColumn Right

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
            return false;
        }

        public override Boolean IsEntireColumn()
        {
            return true;
        }
    }
}
