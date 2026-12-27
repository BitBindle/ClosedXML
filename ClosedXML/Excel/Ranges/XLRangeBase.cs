using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Formatting;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    internal abstract class XLRangeBase : IXLRangeBase
    {
        private XLSortElements? _sortRows;
        private XLSortElements? _sortColumns;

        protected XLRangeBase(XLRangeAddress rangeAddress)
        {
            _rangeAddress = rangeAddress;
        }

        /// <summary>
        /// Get format API object tailored to the range type.
        /// </summary>
        internal abstract XLCellFormat Format { get; }

        protected virtual void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            Worksheet.RelocateRange(this, oldAddress, newAddress);
        }

        #region Public properties

        private XLRangeAddress _rangeAddress;

        public XLRangeAddress RangeAddress
        {
            get { return _rangeAddress; }
            protected set
            {
                if (_rangeAddress != value)
                {
                    var oldAddress = _rangeAddress;
                    _rangeAddress = value;
                    OnRangeAddressChanged(oldAddress, _rangeAddress);
                }
            }
        }

        public XLWorksheet Worksheet
        {
            get { return RangeAddress.Worksheet ?? throw new InvalidOperationException("The range has no worksheet."); }
        }

        internal Area SheetRange
        {
            get
            {
                if (!RangeAddress.IsValid)
                    throw new InvalidOperationException("Range address is invalid.");

                return Area.FromRangeAddress(RangeAddress);
            }
        }

        IXLDataValidation IXLRangeBase.CreateDataValidation()
        {
            return CreateDataValidation();
        }

        internal XLDataValidation CreateDataValidation()
        {
            return Worksheet.DataValidations.Create(SheetRange);
        }

        public IXLDataValidation? GetDataValidation()
        {
            Worksheet.DataValidations.TryGet(RangeAddress, out var existingDataValidation);
            return existingDataValidation;
        }

        #region IXLRangeBase Members

        public IXLStyle Style
        {
            get => Format;
            set => Format.SetStyle(value);
        }

        IXLRangeAddress IXLAddressable.RangeAddress
        {
            get { return RangeAddress; }
        }

        IXLWorksheet IXLRangeBase.Worksheet
        {
            get { return Worksheet; }
        }

        public String FormulaA1
        {
            set
            {
                ChangeCells(c =>
                {
                    c.FormulaA1 = value;
                    SetFormulaReference(c);
                });
            }
        }

        public String FormulaArrayA1
        {
            set
            {
                // An insert can move a merged range or a table out of the sheet. The address is then not valid.
                var range = Area.FromRangeAddress(RangeAddress);
                if (Worksheet.Internals.MergedRanges.Any<XLRange>(mergedRange => mergedRange.RangeAddress.IsValid && mergedRange.SheetRange.Intersects(range)))
                    throw new InvalidOperationException("Can't create array function over a merged range.");

                // Excel allows an array formula in one cell of a table.
                if ((range.Width > 1 || range.Height > 1) && Worksheet.Tables.Any<XLTable>(t => t.RangeAddress.IsValid && t.Area.Intersects(range)))
                    throw new InvalidOperationException("Can't create array function over a table.");

                if (Cells(false).Any<XLCell>(c => c.Formula is { Type: FormulaType.Array } formula && !range.Covers(formula.Range)))
                    throw new InvalidOperationException("Can't create array function that partially covers another array function.");

                if (Worksheet.Internals.CellsCollection.FormulaSlice.GetDataTables().Any(dataTable => dataTable.Range.Intersects(range) && !range.Covers(dataTable.Range)))
                    throw new InvalidOperationException("Can't create array function that partially covers a data table.");

                var formula = value.TrimFormulaEqual();
                var fixedFunctionsFormula = FormulaTransformation.FixFutureFunctions(formula, Worksheet.Name, SheetRange.FirstPoint);
                var arrayFormula = XLCellFormula.Array(FormulaTransformation.AddTableBrackets(fixedFunctionsFormula, Worksheet.Workbook, Worksheet), range, false);
                Worksheet.Workbook.CalcEngine.ThrowIfNotAddable(arrayFormula);
                Worksheet.ReadTableFieldsBeforeChange(range);
                Worksheet.SetArrayFormula(arrayFormula);
            }
        }

        public String FormulaR1C1
        {
            set
            {
                ChangeCells(c =>
                {
                    c.FormulaR1C1 = value;
                    SetFormulaReference(c);
                });
            }
        }

        public Boolean ShareString
        {
            set { Cells().ForEach(c => c.ShareString = value); }
        }

        public XLCellValue Value
        {
            set { ChangeCells(c => c.Value = value); }
        }

        #endregion IXLRangeBase Members

        #endregion Public properties

        #region IXLRangeBase Members

        IXLCells IXLRangeBase.Cells(String cells) => Cells(cells);

        IXLCells IXLRangeBase.Cells(Boolean usedCellsOnly) => Cells(usedCellsOnly);

        IXLCells IXLRangeBase.Cells(Boolean usedCellsOnly, XLCellsUsedOptions options) => Cells(usedCellsOnly, options);

        IXLCells IXLRangeBase.CellsUsed() => CellsUsed();

        IXLCell IXLRangeBase.FirstCell()
        {
            return FirstCell();
        }

        IXLCell IXLRangeBase.LastCell()
        {
            return LastCell();
        }

        IXLCell? IXLRangeBase.FirstCellUsed()
        {
            return FirstCellUsed(XLCellsUsedOptions.AllContents);
        }

        IXLCell? IXLRangeBase.FirstCellUsed(XLCellsUsedOptions options)
        {
            return FirstCellUsed(options, null);
        }

        IXLCell? IXLRangeBase.FirstCellUsed(Func<IXLCell, Boolean> predicate)
        {
            return FirstCellUsed(predicate);
        }

        IXLCell? IXLRangeBase.FirstCellUsed(XLCellsUsedOptions options, Func<IXLCell, Boolean> predicate)
        {
            return FirstCellUsed(options, predicate);
        }

        IXLCell? IXLRangeBase.LastCellUsed()
        {
            return LastCellUsed(XLCellsUsedOptions.AllContents);
        }

        IXLCell? IXLRangeBase.LastCellUsed(XLCellsUsedOptions options)
        {
            return LastCellUsed(options, null);
        }

        IXLCell? IXLRangeBase.LastCellUsed(Func<IXLCell, Boolean> predicate)
        {
            return LastCellUsed(predicate);
        }

        IXLCell? IXLRangeBase.LastCellUsed(XLCellsUsedOptions options, Func<IXLCell, Boolean> predicate)
        {
            return LastCellUsed(options, predicate);
        }

        public virtual IXLCells Cells()
        {
            return Cells(false);
        }

        public virtual XLCells Cells(Boolean usedCellsOnly)
        {
            return Cells(usedCellsOnly, XLCellsUsedOptions.AllContents);
        }

        public XLCells Cells(Boolean usedCellsOnly, XLCellsUsedOptions options)
        {
            var cells = new XLCells(Worksheet, usedCellsOnly, options) { RangeAddress };
            return cells;
        }

        public virtual XLCells Cells(String cells)
        {
            return Ranges(cells).Cells();
        }

        public IXLCells Cells(Func<IXLCell, Boolean> predicate)
        {
            var cells = new XLCells(Worksheet, false, XLCellsUsedOptions.AllContents, predicate) { RangeAddress };
            return cells;
        }

        public XLCells CellsUsed()
        {
            return Cells(true);
        }

        public IXLRange Merge()
        {
            return Merge(true);
        }

        public IXLRange Merge(Boolean checkIntersect)
        {
            if (RangeAddress.FirstAddress.Equals(RangeAddress.LastAddress))
                return Worksheet.Range(RangeAddress);

            var asRange = AsRange();

            if (checkIntersect)
            {
                // The load and XLCell.CopyFrom merge without this check, so they keep the cells of the source.
                ArrayFormulaShiftCheck.ThrowIfMergeHasArrayFormula(Worksheet, SheetRange);

                var intersectedMergedRanges =
                    Worksheet.Internals.MergedRanges.GetIntersectedRanges(RangeAddress).ToList();
                foreach (var intersectedMergedRange in intersectedMergedRanges)
                {
                    Worksheet.Internals.MergedRanges.Remove(intersectedMergedRange);
                }

                var firstCell = FirstCell();
                using (Worksheet.HoldTableFields(SheetRange))
                {
                    var cellsUsed =
                        CellsUsedInternal(XLCellsUsedOptions.All & ~XLCellsUsedOptions.MergedRanges, c => c.Point != firstCell.Point).ToList<XLCell>();
                    cellsUsed.ForEach(c => c.Clear(XLClearOptions.All
                                                   & ~XLClearOptions.MergedRanges
                                                   & ~XLClearOptions.NormalFormats, calledFromRange: true, readTableFields: false));
                }

                Worksheet.ReadTableFields(SheetRange);

                // When a range is merged, remaining cells of the area take on the format of the first cell
                if (firstCell.FormatValue is null)
                {
                    Worksheet.Internals.CellsCollection.FormatSlice.Clear(SheetRange);
                }
                else
                {
                    // Merging removes borders that are not consistent across the whole border, even on the first cell
                    var area = SheetRange;
                    var leftBorder = GetVerticalBorder(area.LeftColumn, area.TopRow, area.BottomRow, static b => b.Left);
                    var topBorder = GetHorizontalBorder(area.TopRow, area.LeftColumn, area.RightColumn, static b => b.Top);
                    var rightBorder = GetVerticalBorder(area.RightColumn, area.TopRow, area.BottomRow, static b => b.Right);
                    var bottomBorder = GetHorizontalBorder(area.BottomRow, area.LeftColumn, area.RightColumn, static b => b.Bottom);

                    var cellsCollection = Worksheet.Internals.CellsCollection;
                    var borderlessFormat = Worksheet.Workbook.Styles.GetModifiedFormat(firstCell.FormatValue, _ => XLBorderFormatValue.None);
                    cellsCollection.FormatSlice.SetAll(SheetRange, borderlessFormat);

                    if (leftBorder is not null && leftBorder.Value.IsVisible)
                        cellsCollection.ApplyFormatOnAll(SheetRange.SliceFromLeft(1), b => b with { Left = leftBorder.Value });

                    if (topBorder is not null && topBorder.Value.IsVisible)
                        cellsCollection.ApplyFormatOnAll(SheetRange.SliceFromTop(1), b => b with { Top = topBorder.Value });

                    if (rightBorder is not null && rightBorder.Value.IsVisible)
                        cellsCollection.ApplyFormatOnAll(SheetRange.SliceFromRight(1), b => b with { Right = rightBorder.Value });

                    if (bottomBorder is not null && bottomBorder.Value.IsVisible)
                        cellsCollection.ApplyFormatOnAll(SheetRange.SliceFromBottom(1), b => b with { Bottom = bottomBorder.Value });
                }
            }

            Worksheet.Internals.MergedRanges.Add(asRange);
            return asRange;
        }

        private XLBorderLine? GetHorizontalBorder(int row, int minColumn, int maxColumn, Func<XLBorderFormatValue, XLBorderLine> borderSide)
        {
            var initialSide = borderSide(Worksheet.GetStyleValue(new Point(row, minColumn)).Border);
            for (var column = minColumn + 1; column <= maxColumn; ++column)
            {
                var currentSide = borderSide(Worksheet.GetStyleValue(new Point(row, column)).Border);
                if (currentSide != initialSide)
                    return null;
            }

            return initialSide;
        }

        private XLBorderLine? GetVerticalBorder(int column, int minRow, int maxRow, Func<XLBorderFormatValue, XLBorderLine> borderSide)
        {
            var initialSide = borderSide(Worksheet.GetStyleValue(new Point(minRow, column)).Border);
            for (var row = minRow + 1; row <= maxRow; ++row)
            {
                var currentSide = borderSide(Worksheet.GetStyleValue(new Point(row, column)).Border);
                if (currentSide != initialSide)
                    return null;
            }

            return initialSide;
        }

        public IXLRange Unmerge()
        {
            string tAddress = RangeAddress.ToString();
            var asRange = AsRange();
            if (Worksheet.Internals.MergedRanges.Select<XLRange, string>(m => m.RangeAddress.ToString()).Any(mAddress => mAddress == tAddress))
                Worksheet.Internals.MergedRanges.Remove(asRange);

            return asRange;
        }

        public IXLRangeBase Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            if (!clearOptions.HasFlag(XLClearOptions.Contents))
            {
                ClearCells(clearOptions);
                return this;
            }

            using (Worksheet.HoldTableFields(SheetRange))
                ClearCells(clearOptions);

            Worksheet.ReadTableFields(SheetRange);

            return this;
        }

        /// <summary>
        /// Clear the range, but do not change the fields of its tables. For example, a copy to the range can write the same
        /// names again.
        /// </summary>
        internal void ClearCells(XLClearOptions clearOptions = XLClearOptions.All)
        {
            using var resumer = ArrayFormulaShiftCheck.BeginClear([this], clearOptions);
            var cellClearOptions = clearOptions
                    & ~XLClearOptions.ConditionalFormats
                    & ~XLClearOptions.DataValidation
                    & ~XLClearOptions.MergedRanges
                    & ~XLClearOptions.Sparklines;
            var cellUsedOptions = cellClearOptions.ToCellsUsedOptions();
            foreach (var cell in CellsUsedInternal(cellUsedOptions))
            {
                // We'll clear the conditional formatting, data validations, sparklines
                // and merged ranges later down.
                cell.Clear(cellClearOptions, calledFromRange: true, readTableFields: false);
            }

            if (clearOptions.HasFlag(XLClearOptions.ConditionalFormats))
                Worksheet.ConditionalFormats.Clear(SheetRange);

            if (clearOptions.HasFlag(XLClearOptions.DataValidation))
            {
                var validation = CreateDataValidation();
                Worksheet.DataValidations.Delete(validation);
            }

            if (clearOptions.HasFlag(XLClearOptions.MergedRanges))
                ClearMerged();

            if (clearOptions.HasFlag(XLClearOptions.Sparklines))
                RemoveSparklines();

            if (clearOptions == XLClearOptions.All)
            {
                // The loop skips a cell with an empty text, so mark the dependents of all cells.
                var area = Area.FromRangeAddress(RangeAddress);
                Worksheet.Internals.CellsCollection.Clear(area);
                Worksheet.Workbook.CalcEngine.MarkDirty(Worksheet, area);
            }
        }

        public IXLRangeBase Relative(IXLRangeBase sourceBaseRange, IXLRangeBase targetBaseRange)
        {
            var xlSourceBaseRangeAddress = (XLRangeAddress)sourceBaseRange.RangeAddress;
            var xlTargetBaseRangeAddress = (XLRangeAddress)targetBaseRange.RangeAddress;
            var xlRangeAddress = this.RangeAddress.Relative(in xlSourceBaseRangeAddress, in xlTargetBaseRangeAddress);

            return ((XLRangeBase)targetBaseRange).Range(in xlRangeAddress);
        }

        internal void RemoveSparklines()
        {
            Worksheet.SparklineGroups.GetSparklines(this).ToList()
                .ForEach(sl => Worksheet.SparklineGroups.Remove(sl.Location));
        }

        public void DeleteComments()
        {
            Cells().DeleteComments();
        }

        public bool Contains(String rangeAddress)
        {
            string addressToUse = rangeAddress.Contains("!")
                                      ? rangeAddress.Substring(rangeAddress.IndexOf("!") + 1)
                                      : rangeAddress;

            XLAddress firstAddress;
            XLAddress lastAddress;
            if (addressToUse.Contains(':'))
            {
                var arrRange = addressToUse.Split(':');
                firstAddress = XLAddress.Create(Worksheet, arrRange[0]);
                lastAddress = XLAddress.Create(Worksheet, arrRange[1]);
            }
            else
            {
                firstAddress = XLAddress.Create(Worksheet, addressToUse);
                lastAddress = XLAddress.Create(Worksheet, addressToUse);
            }
            return Contains(firstAddress, lastAddress);
        }

        public bool Contains(IXLRangeBase range)
        {
            return Contains((XLAddress)range.RangeAddress.FirstAddress, (XLAddress)range.RangeAddress.LastAddress);
        }

        public bool Intersects(string rangeAddress)
        {
            var range = Worksheet.Range(rangeAddress) ?? throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.", nameof(rangeAddress));
            return Intersects(range);
        }

        public bool Intersects(IXLRangeBase range)
        {
            if (!range.RangeAddress.IsValid || !RangeAddress.IsValid)
                return false;
            var ma = range.RangeAddress;
            var ra = RangeAddress;
            return ra.Intersects(ma);
        }

        IXLRange IXLRangeBase.AsRange()
        {
            return AsRange();
        }

        public virtual XLRange AsRange()
        {
            return Worksheet.Range(RangeAddress);
        }

        public IXLRange AddToNamed(String name)
        {
            return AddToNamed(name, XLScope.Workbook);
        }

        public IXLRange AddToNamed(String name, XLScope scope)
        {
            return AddToNamed(name, scope, null);
        }

        public IXLRange AddToNamed(String name, XLScope scope, String? comment)
        {
            var definedNames = scope == XLScope.Workbook
                                  ? Worksheet.Workbook.DefinedNamesInternal
                                  : Worksheet.DefinedNames;

            if (definedNames.TryGetScopedValue(name, out var definedName))
                definedName.Add(RangeAddress.ToStringFixed(XLReferenceStyle.A1, true));
            else
                definedNames.Add(name, RangeAddress.ToStringFixed(XLReferenceStyle.A1, true), comment);

            return AsRange();
        }

        public IXLRangeBase SetValue(XLCellValue value)
        {
            ChangeCells(c => c.SetValue(value));
            return this;
        }

        /// <summary>
        /// Write a value or a formula to each cell. The range must contain all cells of each array formula.
        /// </summary>
        private void ChangeCells(Action<IXLCell> change)
        {
            using (ArrayFormulaShiftCheck.BeginWrite([this]))
                Cells().ForEach(change);
        }

        private void SetFormulaReference(IXLCell cell)
        {
            // An empty text removes the formula. A merged cell can keep a different formula, because the write skips it.
            if (((XLCell)cell).Formula is { Type: FormulaType.Normal, IsDynamic: false })
                cell.FormulaReference = RangeAddress;
        }

        public Boolean IsMerged()
        {
            return Cells().Any(c => c.IsMerged());
        }

        public virtual Boolean IsEmpty()
        {
            return !CellsUsed().Any<XLCell>() || CellsUsed().Any<XLCell>(c => c.IsEmpty());
        }

        public virtual Boolean IsEmpty(XLCellsUsedOptions options)
        {
            foreach (var cell in CellsUsed(options))
            {
                if (!cell.IsEmpty(options))
                {
                    return false;
                }
            }
            return true;
        }

        public virtual Boolean IsEntireRow()
        {
            return RangeAddress.IsEntireRow();
        }

        public virtual Boolean IsEntireColumn()
        {
            return RangeAddress.IsEntireColumn();
        }

        public Boolean IsEntireSheet()
        {
            return RangeAddress.IsEntireSheet();
        }

        #endregion IXLRangeBase Members

        public IXLCells Search(String searchText, CompareOptions compareOptions = CompareOptions.Ordinal, Boolean searchFormulae = false)
        {
            var culture = CultureInfo.CurrentCulture;
            return CellsUsed(XLCellsUsedOptions.AllContents, c =>
            {
                try
                {
                    if (searchFormulae)
                        return c.HasFormula
                               && culture.CompareInfo.IndexOf(c.FormulaA1, searchText, compareOptions) >= 0
                               || culture.CompareInfo.IndexOf(c.Value.ToString(CultureInfo.CurrentCulture), searchText, compareOptions) >= 0;
                    else
                        return culture.CompareInfo.IndexOf(c.Value.ToString(CultureInfo.CurrentCulture), searchText, compareOptions) >= 0;
                }
                catch
                {
                    return false;
                }
            });
        }

        internal XLCell FirstCell()
        {
            return Cell(1, 1);
        }

        internal XLCell LastCell()
        {
            return Cell(RowCount(), ColumnCount());
        }

        internal XLCell? FirstCellUsed()
        {
            return FirstCellUsed(XLCellsUsedOptions.AllContents, predicate: null);
        }

        internal XLCell? FirstCellUsed(Func<IXLCell, Boolean> predicate)
        {
            return FirstCellUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLCell? FirstCellUsed(XLCellsUsedOptions options, Func<IXLCell, Boolean>? predicate = null)
        {
            var cellsUsed = CellsUsedInternal(options, r => r.FirstCell(), predicate).ToList();

            if (!cellsUsed.Any())
                return null;

            var firstRow = cellsUsed.Min(c => c.Address.RowNumber);
            var firstColumn = cellsUsed.Min(c => c.Address.ColumnNumber);

            if (firstRow < RangeAddress.FirstAddress.RowNumber)
                firstRow = RangeAddress.FirstAddress.RowNumber;

            if (firstColumn < RangeAddress.FirstAddress.ColumnNumber)
                firstColumn = RangeAddress.FirstAddress.ColumnNumber;

            return Worksheet.Cell(firstRow, firstColumn);
        }

        internal XLCell? LastCellUsed()
        {
            return LastCellUsed(XLCellsUsedOptions.AllContents, predicate: null);
        }

        internal XLCell? LastCellUsed(Func<IXLCell, Boolean> predicate)
        {
            return LastCellUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal XLCell? LastCellUsed(XLCellsUsedOptions options, Func<IXLCell, Boolean>? predicate = null)
        {
            var cellsUsed = CellsUsedInternal(options, r => r.LastCell(), predicate).ToList();

            if (!cellsUsed.Any())
                return null;

            var lastRow = cellsUsed.Max(c => c.Address.RowNumber);
            var lastColumn = cellsUsed.Max(c => c.Address.ColumnNumber);

            if (lastRow > RangeAddress.LastAddress.RowNumber)
                lastRow = RangeAddress.LastAddress.RowNumber;

            if (lastColumn > RangeAddress.LastAddress.ColumnNumber)
                lastColumn = RangeAddress.LastAddress.ColumnNumber;

            return Worksheet.Cell(lastRow, lastColumn);
        }

        internal XLCell Cell(Int32 row, Int32 column)
        {
            return Cell(new Point(row, column));
        }

        internal XLCell Cell(Point point)
        {
            return Cell(new XLAddress(Worksheet, point.Row, point.Column, false, false));
        }

        public virtual XLCell? Cell(String cellAddressInRange)
        {
            if (XLHelper.IsValidA1Address(cellAddressInRange))
                return Cell(XLAddress.Create(Worksheet, cellAddressInRange));

            if (Worksheet.DefinedNames.TryGetValue(cellAddressInRange, out var definedName))
                return definedName.Ranges.First().FirstCell().CastTo<XLCell>();

            return null;
        }

        public XLCell Cell(Int32 row, String column)
        {
            return Cell(new XLAddress(Worksheet, row, column, false, false));
        }

        public XLCell Cell(IXLAddress cellAddressInRange)
        {
            return Cell(cellAddressInRange.RowNumber, cellAddressInRange.ColumnNumber);
        }

        public XLCell Cell(in XLAddress cellAddressInRange)
        {
            Int32 absRow = cellAddressInRange.RowNumber + RangeAddress.FirstAddress.RowNumber - 1;
            Int32 absColumn = cellAddressInRange.ColumnNumber + RangeAddress.FirstAddress.ColumnNumber - 1;

            if (absRow <= 0 || absRow > XLHelper.MaxRowNumber)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(cellAddressInRange),
                    String.Format("Row number must be between 1 and {0}", XLHelper.MaxRowNumber)
                );
            }

            if (absColumn <= 0 || absColumn > XLHelper.MaxColumnNumber)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(cellAddressInRange),
                    String.Format("Column number must be between 1 and {0}", XLHelper.MaxColumnNumber)
                );
            }

            var cell = Worksheet.Internals.CellsCollection.GetCell(new Point(absRow, absColumn));
            return cell;
        }

        public Int32 RowCount()
        {
            return RangeAddress.LastAddress.RowNumber - RangeAddress.FirstAddress.RowNumber + 1;
        }

        public Int32 RowCount(XLCellsUsedOptions cellsUsedOptions)
        {
            var lcu = LastCellUsed(cellsUsedOptions);
            if (lcu == null) return 0;

            var fcu = FirstCellUsed(cellsUsedOptions);
            if (fcu == null) return 0;

            return lcu.Address.RowNumber - fcu.Address.RowNumber + 1;
        }

        public Int32 RowNumber()
        {
            return RangeAddress.FirstAddress.RowNumber;
        }

        public Int32 ColumnCount()
        {
            return RangeAddress.LastAddress.ColumnNumber - RangeAddress.FirstAddress.ColumnNumber + 1;
        }

        public Int32 ColumnCount(XLCellsUsedOptions cellsUsedOptions)
        {
            var lcu = LastCellUsed(cellsUsedOptions);
            if (lcu == null) return 0;

            var fcu = FirstCellUsed(cellsUsedOptions);
            if (fcu == null) return 0;

            return lcu.Address.ColumnNumber - fcu.Address.ColumnNumber + 1;
        }

        public Int32 ColumnNumber()
        {
            return RangeAddress.FirstAddress.ColumnNumber;
        }

        public String ColumnLetter()
        {
            return RangeAddress.FirstAddress.ColumnLetter;
        }

        public virtual XLRange? Range(String rangeAddressStr)
        {
            var rangeAddress = new XLRangeAddress(Worksheet, rangeAddressStr);
            return Range(rangeAddress);
        }

        internal abstract void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted);

        internal abstract void WorksheetRangeShiftedRows(XLRange range, int rowsShifted);

        public abstract XLRangeType RangeType { get; }

        public XLRange Range(IXLCell firstCell, IXLCell lastCell)
        {
            var newFirstCellAddress = (XLAddress)firstCell.Address;
            var newLastCellAddress = (XLAddress)lastCell.Address;

            return GetRange(newFirstCellAddress, newLastCellAddress);
        }

        /// <summary>
        /// Get the range between two opposite corners. Each address of a caller goes through this method. All other ranges
        /// come from the address of an existing range. So all members of a range can use the first address as the top left
        /// cell.
        /// </summary>
        private XLRange GetRange(XLAddress newFirstCellAddress, XLAddress newLastCellAddress)
        {
            if (!this.Worksheet.Equals(newFirstCellAddress.Worksheet))
                throw new ArgumentException("The address refers to a different worksheet.", nameof(newFirstCellAddress));

            if (!this.Worksheet.Equals(newLastCellAddress.Worksheet))
                throw new ArgumentException("The address refers to a different worksheet.", nameof(newLastCellAddress));

            var newRangeAddress = new XLRangeAddress(newFirstCellAddress, newLastCellAddress);

            // For corners in the normal order, these comparisons are sufficient. The second corner limits the first corner.
            if (newFirstCellAddress.RowNumber > newLastCellAddress.RowNumber
                || newFirstCellAddress.ColumnNumber > newLastCellAddress.ColumnNumber
                || newFirstCellAddress.RowNumber < RangeAddress.FirstAddress.RowNumber
                || newLastCellAddress.RowNumber > RangeAddress.LastAddress.RowNumber
                || newFirstCellAddress.ColumnNumber < RangeAddress.FirstAddress.ColumnNumber
                || newLastCellAddress.ColumnNumber > RangeAddress.LastAddress.ColumnNumber)
            {
                newRangeAddress = GetNormalAddressInRange(newRangeAddress);
            }

            if (newFirstCellAddress.Worksheet != null)
                return newFirstCellAddress.Worksheet.GetOrCreateRange(newRangeAddress);
            else if (Worksheet != null)
                return Worksheet.GetOrCreateRange(newRangeAddress);
            else
                return new XLRange(newRangeAddress, Style);
        }

        /// <summary>
        /// Get the address with the normal order of the corners.
        /// </summary>
        /// <exception cref="ArgumentOutOfRangeException">The address is outside this range.</exception>
        private XLRangeAddress GetNormalAddressInRange(XLRangeAddress address)
        {
            // An invalid corner does not have a position, so it stays at its place.
            if (address.IsValid)
                address = address.Normalize();

            var first = address.FirstAddress;
            var last = address.LastAddress;
            if (first.RowNumber < RangeAddress.FirstAddress.RowNumber
                || first.RowNumber > RangeAddress.LastAddress.RowNumber
                || last.RowNumber > RangeAddress.LastAddress.RowNumber
                || first.ColumnNumber < RangeAddress.FirstAddress.ColumnNumber
                || first.ColumnNumber > RangeAddress.LastAddress.ColumnNumber
                || last.ColumnNumber > RangeAddress.LastAddress.ColumnNumber)
            {
                throw new ArgumentOutOfRangeException($"The cells {first} and {last} are outside the range '{ToString()}'.");
            }

            return address;
        }

        public XLRange Range(String firstCellAddress, String lastCellAddress)
        {
            var rangeAddress = new XLRangeAddress(XLAddress.Create(Worksheet, firstCellAddress),
                                                  XLAddress.Create(Worksheet, lastCellAddress));
            return Range(rangeAddress);
        }

        internal XLRange Range(Area area)
        {
            return Range(area.TopRow, area.LeftColumn, area.BottomRow, area.RightColumn);
        }

        internal XLRange Range(Int32 firstCellRow, Int32 firstCellColumn, Int32 lastCellRow, Int32 lastCellColumn)
        {
            var rangeAddress = new XLRangeAddress
            (
                new XLAddress
                (
                    Worksheet,
                    firstCellRow + RangeAddress.FirstAddress.RowNumber - 1,
                    firstCellColumn + RangeAddress.FirstAddress.ColumnNumber - 1,
                    fixedRow: false,
                    fixedColumn: false
                ),
                new XLAddress
                (
                    Worksheet,
                    lastCellRow + RangeAddress.FirstAddress.RowNumber - 1,
                    lastCellColumn + RangeAddress.FirstAddress.ColumnNumber - 1,
                    fixedRow: false,
                    fixedColumn: false
                )
            );
            return Range(rangeAddress);
        }

        public XLRange Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
        {
            var rangeAddress = new XLRangeAddress((XLAddress)firstCellAddress, (XLAddress)lastCellAddress);
            return Range(rangeAddress);
        }

        public XLRange Range(IXLRangeAddress rangeAddress)
        {
            var xlRangeAddress = (XLRangeAddress)rangeAddress;
            return Range(in xlRangeAddress);
        }

        internal XLRange Range(in XLRangeAddress rangeAddress)
        {
            var ws = rangeAddress.FirstAddress.Worksheet ??
                     rangeAddress.LastAddress.Worksheet ??
                     Worksheet;

            var newFirstCellAddress = new XLAddress(ws,
                                 rangeAddress.FirstAddress.RowNumber,
                                 rangeAddress.FirstAddress.ColumnNumber,
                                 rangeAddress.FirstAddress.FixedRow,
                                 rangeAddress.FirstAddress.FixedColumn);

            var newLastCellAddress = new XLAddress(ws,
                                rangeAddress.LastAddress.RowNumber,
                                rangeAddress.LastAddress.ColumnNumber,
                                rangeAddress.LastAddress.FixedRow,
                                rangeAddress.LastAddress.FixedColumn);

            return GetRange(newFirstCellAddress, newLastCellAddress);
        }

        public virtual XLRanges Ranges(String ranges)
        {
            var retVal = new XLRanges(Worksheet);
            var rangePairs = ranges.Split(',');
            foreach (string pair in rangePairs)
                retVal.Add(RangeOrThrow(pair.Trim()));
            return retVal;
        }

        public IXLRanges Ranges(params String[] ranges)
        {
            var retVal = new XLRanges(Worksheet);
            foreach (string pair in ranges)
                retVal.Add(RangeOrThrow(pair));
            return retVal;
        }

        private XLRange RangeOrThrow(String rangeAddress)
        {
            return Range(rangeAddress) ?? throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.", nameof(rangeAddress));
        }

        protected String FixColumnAddress(String address)
        {
            if (Int32.TryParse(address, out Int32 rowNumber))
                return RangeAddress.FirstAddress.ColumnLetter + (rowNumber + RangeAddress.FirstAddress.RowNumber - 1).ToInvariantString();
            return address;
        }

        protected String FixRowAddress(String address)
        {
            if (Int32.TryParse(address, out Int32 columnNumber))
                return XLHelper.GetColumnLetterFromNumber(columnNumber + RangeAddress.FirstAddress.ColumnNumber - 1) + RangeAddress.FirstAddress.RowNumber.ToInvariantString();
            return address;
        }

        public IXLCells CellsUsed(XLCellsUsedOptions options)
        {
            var cells = new XLCells(Worksheet, true, options) { RangeAddress };
            return cells;
        }

        public IXLCells CellsUsed(Func<IXLCell, Boolean> predicate)
        {
            var cells = new XLCells(Worksheet, true, XLCellsUsedOptions.AllContents, predicate) { RangeAddress };
            return cells;
        }

        public IXLCells CellsUsed(XLCellsUsedOptions options, Func<IXLCell, Boolean> predicate)
        {
            return CellsUsedInternal(options, predicate);
        }

        internal XLCells CellsUsedInternal(XLCellsUsedOptions options, Func<XLCell, Boolean>? predicate = null)
        {
            var cells = new XLCells(Worksheet, true, options, predicate) { RangeAddress };
            return cells;
        }

        /// <summary>
        /// Make this range larger after an insert. The parts of the sheet that use the same range object keep the old area.
        /// </summary>
        private void Expand(XLRangeAddress expandedAddress)
        {
            var oldAddress = RangeAddress;
            if (!oldAddress.IsValid)
            {
                // The insert moved the range out of the sheet, so there is no old area to keep.
                RangeAddress = expandedAddress;
                Worksheet.RestoreRange(this);
                return;
            }

            if (this is not XLRange range || RangeType != XLRangeType.Range)
            {
                if (this is XLTable table)
                {
                    table.ExpandFields(expandedAddress);
                    table.ChangeColumns(expandedAddress);
                    return;
                }

                RangeAddress = expandedAddress;
                return;
            }

            var collections = new[] { Worksheet.Internals.MergedRanges, (XLRanges)Worksheet.SelectedRanges }
                .Where(ranges => ranges.GetIntersectedRanges(oldAddress).Any(other => other.RangeAddress.Equals(oldAddress)))
                .ToList();

            // Another range object can have the same address, so remove the area before the address changes.
            foreach (var ranges in collections)
                ranges.Remove(range);

            RangeAddress = expandedAddress;
            Worksheet.KeepArea(range, oldAddress, collections);
        }

        /// <summary>
        /// Check that an insert of rows or columns that expands this range does not put a table on cells of a different table or autofilter.
        /// The insert also must not move only some cells of a different table.
        /// </summary>
        /// <param name="expandedAddress">The address of this range after the insert.</param>
        /// <param name="rows"><c>true</c> for an insert of rows, <c>false</c> for an insert of columns.</param>
        /// <param name="firstLine">The first new row or column.</param>
        /// <param name="numberOfLines">The number of new rows or columns.</param>
        /// <exception cref="InvalidOperationException">
        /// The insert puts a table on cells of a different table or autofilter, or it moves only some cells of a different table.
        /// </exception>
        private void ThrowIfTableOverlaps(XLRangeAddress expandedAddress, Boolean rows, Int32 firstLine, Int32 numberOfLines)
        {
            // The insert throws if the new lines do not fit in the sheet.
            var maxLine = rows ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber;
            if (this is not XLTable { RangeAddress.IsValid: true } table || numberOfLines <= 0 || numberOfLines > maxLine - firstLine + 1)
                return;

            var area = table.Area;
            var lastLine = firstLine + numberOfLines - 1;
            var inserted = rows
                ? new Area(firstLine, area.LeftColumn, lastLine, area.RightColumn)
                : new Area(area.TopRow, firstLine, area.BottomRow, lastLine);
            var insert = new XLCellShift(Worksheet, inserted, IsInsert: true, rows);
            TableOverlapCheck.ThrowIfShiftBreaksTables(Worksheet, [insert], table, Area.FromRangeAddress(expandedAddress));
        }

        /// <summary>
        /// Get the address of this range with the new rows and columns of an insert. Call it before the insert, because the
        /// insert can move the range. The range ends at the last row and the last column of the sheet.
        /// </summary>
        private XLRangeAddress GetExpandedAddress(Int32 numberOfRows, Int32 numberOfColumns)
        {
            var lastAddress = RangeAddress.LastAddress;
            return new XLRangeAddress(
                RangeAddress.FirstAddress,
                new XLAddress(Worksheet,
                              Math.Min(lastAddress.RowNumber + numberOfRows, XLHelper.MaxRowNumber),
                              Math.Min(lastAddress.ColumnNumber + numberOfColumns, XLHelper.MaxColumnNumber),
                              lastAddress.FixedRow,
                              lastAddress.FixedColumn));
        }

        public IXLRangeColumns InsertColumnsAfter(Int32 numberOfColumns)
        {
            return InsertColumnsAfter(numberOfColumns, true);
        }

        public IXLRangeColumns InsertColumnsAfter(Int32 numberOfColumns, Boolean expandRange)
        {
            // The new column is outside of the sheet. The last column is empty, so the insert changes nothing.
            if (numberOfColumns == 1 && RangeAddress.LastAddress.ColumnNumber == XLHelper.MaxColumnNumber && AsRange().LastColumn().IsEmpty(XLCellsUsedOptions.Contents))
                return AsRange().Columns(ColumnCount(), ColumnCount());

            var expandedAddress = GetExpandedAddress(0, numberOfColumns);
            if (expandRange)
                ThrowIfTableOverlaps(expandedAddress, rows: false, RangeAddress.LastAddress.ColumnNumber + 1, numberOfColumns);

            var retVal = InsertColumnsAfter(false, numberOfColumns);
            if (expandRange)
                Expand(expandedAddress);

            return retVal;
        }

        public IXLRangeColumns InsertColumnsAfter(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft = true)
        {
            return InsertColumnsAfterInternal(onlyUsedCells, numberOfColumns, formatFromLeft).Columns();
        }

        public void InsertColumnsAfterVoid(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft = true)
        {
            InsertColumnsAfterInternal(onlyUsedCells, numberOfColumns, formatFromLeft);
        }

        /// <returns>The inserted range.</returns>
        private XLRange InsertColumnsAfterInternal(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft)
        {
            int columnCount = ColumnCount();
            int firstColumn = RangeAddress.FirstAddress.ColumnNumber + columnCount;
            XLWorksheet.ThrowIfInsertDoesNotFit(firstColumn, numberOfColumns, rows: false);
            int lastColumn = firstColumn + ColumnCount() - 1;
            if (lastColumn > XLHelper.MaxColumnNumber)
                lastColumn = XLHelper.MaxColumnNumber;

            int firstRow = RangeAddress.FirstAddress.RowNumber;
            int lastRow = firstRow + RowCount() - 1;
            if (lastRow > XLHelper.MaxRowNumber)
                lastRow = XLHelper.MaxRowNumber;

            var newRange = Worksheet.Range(firstRow, firstColumn, lastRow, lastColumn);
            return newRange.InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft);
        }

        public IXLRangeColumns InsertColumnsBefore(Int32 numberOfColumns)
        {
            return InsertColumnsBefore(numberOfColumns, false);
        }

        public IXLRangeColumns InsertColumnsBefore(Int32 numberOfColumns, Boolean expandRange)
        {
            var expandedAddress = GetExpandedAddress(0, numberOfColumns);
            if (expandRange)
                ThrowIfTableOverlaps(expandedAddress, rows: false, RangeAddress.FirstAddress.ColumnNumber, numberOfColumns);

            var retVal = InsertColumnsBefore(false, numberOfColumns);
            if (expandRange)
                Expand(expandedAddress);

            return retVal;
        }

        public IXLRangeColumns InsertColumnsBefore(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft = true)
        {
            return InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft).Columns();
        }

        public void InsertColumnsBeforeVoid(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft = true)
        {
            InsertColumnsBeforeInternal(onlyUsedCells, numberOfColumns, formatFromLeft);
        }

        /// <returns>The inserted range.</returns>
        private XLRange InsertColumnsBeforeInternal(Boolean onlyUsedCells, Int32 numberOfColumns, Boolean formatFromLeft)
        {
            if (numberOfColumns <= 0 || numberOfColumns > XLHelper.MaxColumnNumber)
                throw new ArgumentOutOfRangeException(nameof(numberOfColumns),
                    $"Number of columns to insert must be a positive number no more than {XLHelper.MaxColumnNumber}");

            // An insert of sheet columns moves the columns and sets this parameter. An insert through a range of full columns is the same.
            var areColumnsMoved = IsEntireColumn();
            if (areColumnsMoved && !onlyUsedCells)
                return SheetLineInsert.InsertColumns(Worksheet, RangeAddress.FirstAddress.ColumnNumber, numberOfColumns, formatFromLeft);

            ArrayFormulaShiftCheck.ThrowIfInsertSplits(Worksheet, rows: false, RangeAddress.FirstAddress.ColumnNumber, numberOfColumns,
                RangeAddress.FirstAddress.RowNumber, RangeAddress.LastAddress.RowNumber);

            // This throws if the inserted cells do not fit in the sheet, so do it before the first change.
            var insertedRange = new Area(
                Point.FromAddress(RangeAddress.FirstAddress),
                new Point(RangeAddress.LastAddress.RowNumber, RangeAddress.FirstAddress.ColumnNumber + numberOfColumns - 1));

            var insertedColumns = Area.FromRangeAddress(RangeAddress).SliceFromLeft(1).ExtendRight(numberOfColumns - 1);
            ReadTableColumns(new XLCellShift(Worksheet, insertedColumns, IsInsert: true, IsRowShift: false));
            ShiftFormulaReferences(new ReferenceShiftOnInsertRefModVisitor(new SheetArea(Worksheet.Name, insertedColumns), shiftDown: false));

            Worksheet.Internals.CellsCollection.InsertAreaAndShiftRight(insertedRange);
            if (!areColumnsMoved && insertedRange.RightColumn < XLHelper.MaxColumnNumber)
                ShiftedCellFormats.KeepMovedColumns(Worksheet, insertedRange.RightRange(), numberOfColumns);

            Int32 firstRowReturn = RangeAddress.FirstAddress.RowNumber;
            Int32 lastRowReturn = RangeAddress.LastAddress.RowNumber;
            Int32 firstColumnReturn = RangeAddress.FirstAddress.ColumnNumber;
            Int32 lastColumnReturn = RangeAddress.FirstAddress.ColumnNumber + numberOfColumns - 1;

            Worksheet.NotifyRangeShiftedColumns(AsRange(), numberOfColumns);

            var rangeToReturn = Worksheet.Range(firstRowReturn, firstColumnReturn, lastRowReturn, lastColumnReturn);

            // We deliberately ignore conditional formats and data validation here. Their shifting is handled elsewhere
            var contentFlags = XLCellsUsedOptions.All
                & ~XLCellsUsedOptions.ConditionalFormats
                & ~XLCellsUsedOptions.DataValidation;

            if (formatFromLeft && rangeToReturn.RangeAddress.FirstAddress.ColumnNumber > 1)
            {
                ShiftedCellFormats.CopyFromLeft(Worksheet, insertedRange, areColumnsMoved);
            }
            else
            {
                var lastRoUsed = rangeToReturn.LastRowUsed(contentFlags);
                if (lastRoUsed != null)
                {
                    Int32 lastRoReturned = lastRoUsed.RowNumber();
                    for (Int32 ro = 1; ro <= lastRoReturned; ro++)
                    {
                        var styleToUse =
                            Worksheet.Internals.RowsCollection.TryGetValue(ro, out var row)
                                ? row.Style
                                : Worksheet.Style;

                        rangeToReturn.Row(ro).Style = styleToUse;
                    }
                }
            }

            return rangeToReturn;
        }

        public IXLRangeRows InsertRowsBelow(Int32 numberOfRows)
        {
            return InsertRowsBelow(numberOfRows, true);
        }

        public IXLRangeRows InsertRowsBelow(Int32 numberOfRows, Boolean expandRange)
        {
            // The new row is outside of the sheet. The last row is empty, so the insert changes nothing.
            if (numberOfRows == 1 && RangeAddress.LastAddress.RowNumber == XLHelper.MaxRowNumber && AsRange().LastRow().IsEmpty(XLCellsUsedOptions.Contents))
                return AsRange().Rows(RowCount(), RowCount());

            var expandedAddress = GetExpandedAddress(numberOfRows, 0);
            if (expandRange)
                ThrowIfTableOverlaps(expandedAddress, rows: true, RangeAddress.LastAddress.RowNumber + 1, numberOfRows);

            var retVal = InsertRowsBelow(false, numberOfRows);
            if (expandRange)
                Expand(expandedAddress);

            return retVal;
        }

        public IXLRangeRows InsertRowsBelow(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove = true)
        {
            return InsertRowsBelowInternal(onlyUsedCells, numberOfRows, formatFromAbove).Rows();
        }

        public void InsertRowsBelowVoid(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove = true)
        {
            InsertRowsBelowInternal(onlyUsedCells, numberOfRows, formatFromAbove);
        }

        /// <returns>The inserted range.</returns>
        private XLRange InsertRowsBelowInternal(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove)
        {
            int rowCount = RowCount();
            int firstRow = RangeAddress.FirstAddress.RowNumber + rowCount;
            XLWorksheet.ThrowIfInsertDoesNotFit(firstRow, numberOfRows, rows: true);
            int lastRow = firstRow + RowCount() - 1;
            if (lastRow > XLHelper.MaxRowNumber)
                lastRow = XLHelper.MaxRowNumber;

            int firstColumn = RangeAddress.FirstAddress.ColumnNumber;
            int lastColumn = firstColumn + ColumnCount() - 1;
            if (lastColumn > XLHelper.MaxColumnNumber)
                lastColumn = XLHelper.MaxColumnNumber;

            var newRange = Worksheet.Range(firstRow, firstColumn, lastRow, lastColumn);
            return newRange.InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove);
        }

        public IXLRangeRows InsertRowsAbove(Int32 numberOfRows)
        {
            return InsertRowsAbove(numberOfRows, false);
        }

        public IXLRangeRows InsertRowsAbove(Int32 numberOfRows, Boolean expandRange)
        {
            var expandedAddress = GetExpandedAddress(numberOfRows, 0);
            if (expandRange)
                ThrowIfTableOverlaps(expandedAddress, rows: true, RangeAddress.FirstAddress.RowNumber, numberOfRows);

            var retVal = InsertRowsAbove(false, numberOfRows);
            if (expandRange)
                Expand(expandedAddress);

            return retVal;
        }

        public void InsertRowsAboveVoid(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove = true)
        {
            InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove);
        }

        public IXLRangeRows InsertRowsAbove(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove = true)
        {
            return InsertRowsAboveInternal(onlyUsedCells, numberOfRows, formatFromAbove).Rows();
        }

        /// <returns>The inserted range.</returns>
        private XLRange InsertRowsAboveInternal(Boolean onlyUsedCells, Int32 numberOfRows, Boolean formatFromAbove)
        {
            if (numberOfRows <= 0 || numberOfRows > XLHelper.MaxRowNumber)
                throw new ArgumentOutOfRangeException(nameof(numberOfRows),
                    $"Number of rows to insert must be a positive number no more than {XLHelper.MaxRowNumber}");

            // An insert of sheet rows moves the rows and sets this parameter. An insert through a range of full rows is the same.
            var areRowsMoved = IsEntireRow();
            if (areRowsMoved && !onlyUsedCells)
                return SheetLineInsert.InsertRows(Worksheet, RangeAddress.FirstAddress.RowNumber, numberOfRows, formatFromAbove);

            ArrayFormulaShiftCheck.ThrowIfInsertSplits(Worksheet, rows: true, RangeAddress.FirstAddress.RowNumber, numberOfRows,
                RangeAddress.FirstAddress.ColumnNumber, RangeAddress.LastAddress.ColumnNumber);

            // This throws if the inserted cells do not fit in the sheet, so do it before the first change.
            var insertedRange = new Area(
                Point.FromAddress(RangeAddress.FirstAddress),
                new Point(RangeAddress.FirstAddress.RowNumber + numberOfRows - 1, RangeAddress.LastAddress.ColumnNumber));

            var insertedRows = Area.FromRangeAddress(RangeAddress).SliceFromTop(1).ExtendBelow(numberOfRows - 1);
            ReadTableColumns(new XLCellShift(Worksheet, insertedRows, IsInsert: true, IsRowShift: true));

            ShiftFormulaReferences(new ReferenceShiftOnInsertRefModVisitor(new SheetArea(Worksheet.Name, insertedRows), shiftDown: true));

            // The new rows get their heights after this move.
            Worksheet.Internals.CellsCollection.InsertAreaAndShiftDown(insertedRange, areRowsMoved);
            if (!areRowsMoved && insertedRange.BottomRow < XLHelper.MaxRowNumber)
                ShiftedCellFormats.KeepMovedRows(Worksheet, insertedRange.BelowRange(), numberOfRows);

            Int32 firstRowReturn = RangeAddress.FirstAddress.RowNumber;
            Int32 lastRowReturn = RangeAddress.FirstAddress.RowNumber + numberOfRows - 1;
            Int32 firstColumnReturn = RangeAddress.FirstAddress.ColumnNumber;
            Int32 lastColumnReturn = RangeAddress.LastAddress.ColumnNumber;

            Worksheet.NotifyRangeShiftedRows(AsRange(), numberOfRows, areRowsMoved);

            var rangeToReturn = Worksheet.Range(firstRowReturn, firstColumnReturn, lastRowReturn, lastColumnReturn);

            // We deliberately ignore conditional formats and data validation here. Their shifting is handled elsewhere
            var contentFlags = XLCellsUsedOptions.All
                & ~XLCellsUsedOptions.ConditionalFormats
                & ~XLCellsUsedOptions.DataValidation;

            if (formatFromAbove && rangeToReturn.RangeAddress.FirstAddress.RowNumber > 1)
            {
                ShiftedCellFormats.CopyFromAbove(Worksheet, insertedRange, areRowsMoved);
            }
            else
            {
                var lastCoUsed = rangeToReturn.LastColumnUsed(contentFlags);
                if (lastCoUsed != null)
                {
                    Int32 lastCoReturned = lastCoUsed.ColumnNumber();
                    for (Int32 co = 1; co <= lastCoReturned; co++)
                    {
                        var styleToUse =
                            Worksheet.Internals.ColumnsCollection.TryGetValue(co, out var column)
                                ? column.Style
                                : Worksheet.Style;

                        rangeToReturn.Style = styleToUse;
                    }
                }
            }

            return rangeToReturn;
        }

        /// <summary>
        /// Read the names and the new formulas of the table columns before the shift moves the cells. A total that leaves its
        /// table gets the name of the table.
        /// </summary>
        private void ReadTableColumns(XLCellShift shift)
        {
            foreach (var table in Worksheet.Tables)
            {
                table.ReadFieldNames(shift);
                table.ReadColumnFormulas(shift);
            }

            // The user can add a removed table again.
            foreach (var table in Worksheet.Tables.GetAllTables())
                table.WriteTableNameInTotals(shift);
        }

        /// <summary>
        /// Shift the references in the formula of each formula cell of the workbook.
        /// </summary>
        private void ShiftFormulaReferences(CopyVisitor refMod)
        {
            var shiftedSharedFormulas = new HashSet<XLCellFormula>(ReferenceEqualityComparer.Instance);
            foreach (var sheet in Worksheet.Workbook.WorksheetsInternal)
            {
                foreach (var cell in sheet.Internals.CellsCollection.GetCells(c => c.Formula is not null))
                    cell.ShiftFormulaReferences(refMod, shiftedSharedFormulas);
            }
        }

        private void ClearMerged()
        {
            var mergeToDelete = Worksheet.Internals.MergedRanges.GetIntersectedRanges(RangeAddress).ToList();
            mergeToDelete.ForEach(m => Worksheet.Internals.MergedRanges.Remove(m));
        }

        public Boolean Contains(IXLCell cell)
        {
            return Contains((XLAddress)cell.Address);
        }

        public bool Contains(XLAddress first, XLAddress last)
        {
            return Contains(first) && Contains(last);
        }

        public bool Contains(XLAddress address)
        {
            return RangeAddress.Contains(in address);
        }

        /// <summary>
        /// Throw when a delete of this range changes only part of an array formula or a data table. A move of only some cells of a table also throws.
        /// </summary>
        internal void ThrowIfDeleteSplitsArrayFormula(XLShiftDeletedCells shiftDeleteCells)
        {
            var rows = shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp;
            ArrayFormulaShiftCheck.ThrowIfDeleteSplits(Worksheet, rows, Area.FromRangeAddress(RangeAddress));
        }

        public void Delete(XLShiftDeletedCells shiftDeleteCells)
        {
            if (!RangeAddress.IsValid) return;

            ThrowIfDeleteSplitsArrayFormula(shiftDeleteCells);
            Worksheet.SparklineGroups.Remove(this);

            ReadTableColumns(new XLCellShift(Worksheet, SheetRange, IsInsert: false, IsRowShift: shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp));

            // Shift formulas first
            var deletedArea = new SheetArea(Worksheet.Name, Area.FromRangeAddress(RangeAddress));
            ShiftFormulaReferences(new ReferenceShiftOnDeleteRefModVisitor(deletedArea, shiftDeleteCells));

            // The shift can change the address of this range, so the rest of the method uses the area.
            var range = Area.FromRangeAddress(RangeAddress);
            if (shiftDeleteCells == XLShiftDeletedCells.ShiftCellsUp)
            {
                // The rows below full rows move with their heights and their other properties.
                var areRowsMoved = range.HasFullRowWidth;
                Worksheet.Internals.CellsCollection.DeleteAreaAndShiftUp(range, areRowsMoved);
                if (!areRowsMoved && range.BottomRow < XLHelper.MaxRowNumber)
                    ShiftedCellFormats.KeepMovedRows(Worksheet, new Area(range.TopRow, range.LeftColumn, XLHelper.MaxRowNumber - range.Height, range.RightColumn), -range.Height);

                Worksheet.NotifyRangeShiftedRows(AsRange(), -range.Height, areRowsMoved);
                if (areRowsMoved)
                    Worksheet.DeleteRows(range.TopRow, range.Height);
            }
            else
            {
                var areColumnsMoved = range.HasFullColumnHeight;
                Worksheet.Internals.CellsCollection.DeleteAreaAndShiftLeft(range);
                if (!areColumnsMoved && range.RightColumn < XLHelper.MaxColumnNumber)
                    ShiftedCellFormats.KeepMovedColumns(Worksheet, new Area(range.TopRow, range.LeftColumn, range.BottomRow, XLHelper.MaxColumnNumber - range.Width), -range.Width);

                Worksheet.NotifyRangeShiftedColumns(AsRange(), -range.Width);
                if (areColumnsMoved)
                    Worksheet.Internals.ColumnsCollection.DeleteColumns(range.LeftColumn, range.Width);
            }
        }

        public override string ToString()
        {
            return String.Concat(
                Worksheet.Name.EscapeSheetName(),
                '!',
                RangeAddress.FirstAddress,
                ':',
                RangeAddress.LastAddress);
        }

        protected IXLRangeAddress ShiftColumns(IXLRangeAddress thisRangeAddress, XLRange shiftedRange, int columnsShifted)
        {
            if (!thisRangeAddress.IsValid || !shiftedRange.RangeAddress.IsValid) return thisRangeAddress;

            bool allRowsAreCovered = thisRangeAddress.FirstAddress.RowNumber >= shiftedRange.RangeAddress.FirstAddress.RowNumber &&
                                     thisRangeAddress.LastAddress.RowNumber <= shiftedRange.RangeAddress.LastAddress.RowNumber;

            if (!allRowsAreCovered)
                return thisRangeAddress;

            bool shiftLeftBoundary = (columnsShifted > 0 && thisRangeAddress.FirstAddress.ColumnNumber >= shiftedRange.RangeAddress.FirstAddress.ColumnNumber) ||
                                     (columnsShifted < 0 && thisRangeAddress.FirstAddress.ColumnNumber > shiftedRange.RangeAddress.FirstAddress.ColumnNumber);

            bool shiftRightBoundary = thisRangeAddress.LastAddress.ColumnNumber >= shiftedRange.RangeAddress.FirstAddress.ColumnNumber;

            int newLeftBoundary = thisRangeAddress.FirstAddress.ColumnNumber;
            if (shiftLeftBoundary)
            {
                if (newLeftBoundary + columnsShifted > shiftedRange.RangeAddress.FirstAddress.ColumnNumber)
                    newLeftBoundary = newLeftBoundary + columnsShifted;
                else
                    newLeftBoundary = shiftedRange.RangeAddress.FirstAddress.ColumnNumber;
            }

            int newRightBoundary = thisRangeAddress.LastAddress.ColumnNumber;
            if (shiftRightBoundary)
            {
                // A delete can end after the range. It removes only the columns of the range from the first deleted column.
                newRightBoundary = Math.Max(newRightBoundary + columnsShifted, shiftedRange.RangeAddress.FirstAddress.ColumnNumber - 1);

                // An insert removes the columns that it moves out of the sheet.
                newRightBoundary = Math.Min(newRightBoundary, XLHelper.MaxColumnNumber);
            }

            bool destroyedByShift = newRightBoundary < newLeftBoundary;

            if (destroyedByShift)
                return new XLRangeAddress(Worksheet.InvalidAddress, Worksheet.InvalidAddress);

            var firstAddress = (XLAddress)thisRangeAddress.FirstAddress;
            var lastAddress = (XLAddress)thisRangeAddress.LastAddress;

            if (shiftLeftBoundary)
                firstAddress = new XLAddress(Worksheet,
                                             thisRangeAddress.FirstAddress.RowNumber,
                                             newLeftBoundary,
                                             thisRangeAddress.FirstAddress.FixedRow,
                                             thisRangeAddress.FirstAddress.FixedColumn);

            if (shiftRightBoundary)
                lastAddress = new XLAddress(Worksheet,
                                            thisRangeAddress.LastAddress.RowNumber,
                                            newRightBoundary,
                                            thisRangeAddress.LastAddress.FixedRow,
                                            thisRangeAddress.LastAddress.FixedColumn);

            return new XLRangeAddress(firstAddress, lastAddress);
        }

        protected IXLRangeAddress ShiftRows(IXLRangeAddress thisRangeAddress, XLRange shiftedRange, int rowsShifted)
        {
            if (!thisRangeAddress.IsValid || !shiftedRange.RangeAddress.IsValid) return thisRangeAddress;

            bool allColumnsAreCovered = thisRangeAddress.FirstAddress.ColumnNumber >= shiftedRange.RangeAddress.FirstAddress.ColumnNumber &&
                                        thisRangeAddress.LastAddress.ColumnNumber <= shiftedRange.RangeAddress.LastAddress.ColumnNumber;

            if (!allColumnsAreCovered)
                return thisRangeAddress;

            bool shiftTopBoundary = (rowsShifted > 0 && thisRangeAddress.FirstAddress.RowNumber >= shiftedRange.RangeAddress.FirstAddress.RowNumber) ||
                                    (rowsShifted < 0 && thisRangeAddress.FirstAddress.RowNumber > shiftedRange.RangeAddress.FirstAddress.RowNumber);

            bool shiftBottomBoundary = thisRangeAddress.LastAddress.RowNumber >= shiftedRange.RangeAddress.FirstAddress.RowNumber;

            int newTopBoundary = thisRangeAddress.FirstAddress.RowNumber;
            if (shiftTopBoundary)
            {
                if (newTopBoundary + rowsShifted > shiftedRange.RangeAddress.FirstAddress.RowNumber)
                    newTopBoundary = newTopBoundary + rowsShifted;
                else
                    newTopBoundary = shiftedRange.RangeAddress.FirstAddress.RowNumber;
            }

            int newBottomBoundary = thisRangeAddress.LastAddress.RowNumber;
            if (shiftBottomBoundary)
            {
                // A delete can end after the range. It removes only the rows of the range from the first deleted row.
                newBottomBoundary = Math.Max(newBottomBoundary + rowsShifted, shiftedRange.RangeAddress.FirstAddress.RowNumber - 1);

                // An insert removes the rows that it moves out of the sheet.
                newBottomBoundary = Math.Min(newBottomBoundary, XLHelper.MaxRowNumber);
            }

            bool destroyedByShift = newBottomBoundary < newTopBoundary;

            if (destroyedByShift)
                return new XLRangeAddress(Worksheet.InvalidAddress, Worksheet.InvalidAddress);

            var firstAddress = (XLAddress)thisRangeAddress.FirstAddress;
            var lastAddress = (XLAddress)thisRangeAddress.LastAddress;

            if (shiftTopBoundary)
                firstAddress = new XLAddress(Worksheet,
                                             newTopBoundary,
                                             thisRangeAddress.FirstAddress.ColumnNumber,
                                             thisRangeAddress.FirstAddress.FixedRow,
                                             thisRangeAddress.FirstAddress.FixedColumn);

            if (shiftBottomBoundary)
                lastAddress = new XLAddress(Worksheet,
                                            newBottomBoundary,
                                            thisRangeAddress.LastAddress.ColumnNumber,
                                            thisRangeAddress.LastAddress.FixedRow,
                                            thisRangeAddress.LastAddress.FixedColumn);

            return new XLRangeAddress(firstAddress, lastAddress);
        }

        public IXLRange? RangeUsed()
        {
            return RangeUsed(XLCellsUsedOptions.AllContents);
        }

        public IXLRange? RangeUsed(XLCellsUsedOptions options)
        {
            var firstCell = FirstCellUsed(options);
            var lastCell = LastCellUsed(options);
            if (firstCell is null || lastCell is null)
                return null;
            return Worksheet.Range(firstCell, lastCell);
        }

        public virtual void CopyTo(IXLRangeBase target)
        {
            CopyTo((XLCell)target.FirstCell());
        }

        internal void CopyTo(XLCell target)
        {
            target.CopyFrom(this);
        }

        //public IXLChart CreateChart(Int32 firstRow, Int32 firstColumn, Int32 lastRow, Int32 lastColumn)
        //{
        //    IXLChart chart = new XLChartWorksheet;
        //    chart.FirstRow = firstRow;
        //    chart.LastRow = lastRow;
        //    chart.LastColumn = lastColumn;
        //    chart.FirstColumn = firstColumn;
        //    Worksheet.Charts.Add(chart);
        //    return chart;
        //}

        IXLPivotTable IXLRangeBase.CreatePivotTable(IXLCell targetCell, String name)
        {
            return CreatePivotTable(targetCell, name);
        }

        public XLPivotTable CreatePivotTable(IXLCell targetCell, String name)
        {
            return (XLPivotTable)targetCell.Worksheet.PivotTables.Add(name, targetCell, AsRange());
        }

        public virtual IXLAutoFilter SetAutoFilter()
        {
            return SetAutoFilter(true);
        }

        public IXLAutoFilter SetAutoFilter(Boolean value)
        {
            if (value)
                return Worksheet.AutoFilter.Set(this);
            else
                return Worksheet.AutoFilter.Clear();
        }

        #region Sort

        public IXLSortElements SortRows
        {
            get { return _sortRows ?? (_sortRows = new XLSortElements()); }
        }

        public IXLSortElements SortColumns
        {
            get { return _sortColumns ?? (_sortColumns = new XLSortElements()); }
        }

        private String DefaultSortString()
        {
            var sb = new StringBuilder();
            Int32 maxColumn = ColumnCount();

            // A range without used cells is sorted by its first column.
            if (maxColumn == XLHelper.MaxColumnNumber)
                maxColumn = LastCellUsed(XLCellsUsedOptions.All)?.Address.ColumnNumber ?? 1;
            for (int i = 1; i <= maxColumn; i++)
            {
                if (sb.Length > 0)
                    sb.Append(',');

                sb.Append(i);
            }

            return sb.ToString();
        }

        public IXLRangeBase Sort()
        {
            if (!SortColumns.Any())
            {
                return Sort(DefaultSortString());
            }

            SortRangeRows();
            return this;
        }

        public IXLRangeBase Sort(String columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            SortColumns.Clear();
            if (String.IsNullOrWhiteSpace(columnsToSortBy))
            {
                columnsToSortBy = DefaultSortString();
            }

            SortColumns.CastTo<XLSortElements>().AddRange(ParseSortOrder(columnsToSortBy, sortOrder, matchCase, ignoreBlanks));

            SortRangeRows();
            return this;
        }

        public IXLRangeBase Sort(Int32 columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return Sort(columnToSortBy.ToString(), sortOrder, matchCase, ignoreBlanks);
        }

        public IXLRangeBase SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            SortRows.Clear();

            // A range without used cells is sorted by its first row.
            var firstRow = RangeAddress.FirstAddress.RowNumber;
            var lastRowUsed = LastCellUsed(XLCellsUsedOptions.All)?.Address.RowNumber ?? firstRow;
            var maxRow = lastRowUsed - firstRow + 1;

            for (int i = 1; i <= maxRow; i++)
            {
                SortRows.Add(i, sortOrder, ignoreBlanks, matchCase);
            }

            SortRangeColumns();
            return this;
        }

        private void SortRangeRows()
        {
            var sortRange = SheetRange;
            var cellsCollection = Worksheet.Internals.CellsCollection;
            if (sortRange.IsEntireColumn())
            {
                // If we're dealing with the entire column, we're not interested in the unused cells
                var lastRowUsed = cellsCollection.LastRowUsed(Area.Full, XLCellsUsedOptions.Contents);

                // A worksheet without used cells has nothing to sort.
                if (lastRowUsed == 0)
                    return;

                sortRange = new Area(sortRange.FirstPoint, new Point(lastRowUsed, sortRange.RightColumn));
            }

            var comparer = new XLRangeRowsSortComparer(Worksheet, sortRange, SortColumns);
            CalculateFormulasIn(SortColumns.Select(sortColumn =>
            {
                var column = sortRange.LeftColumn + sortColumn.ElementNumber - 1;
                return new Area(sortRange.TopRow, column, sortRange.BottomRow, column);
            }));

            var rows = new int[sortRange.Height];
            for (var i = 0; i < sortRange.Height; ++i)
                rows[i] = i + sortRange.TopRow;

            Array.Sort(rows, comparer);

            // A sort can put a data row into the header row of a table. Each field must keep a unique name.
            foreach (var table in Worksheet.Tables.Where<XLTable>(table => table.IsHeaderRowIn(sortRange)))
            {
                var area = table.Area.SliceFromTop(1).Intersect(sortRange)!.Value;
                var newHeaderRow = rows[area.TopRow - sortRange.TopRow];
                if (newHeaderRow == area.TopRow)
                    continue;

                var values = Enumerable.Range(area.LeftColumn, area.Width)
                    .Select(column => Worksheet.Cell(newHeaderRow, column).CachedValue)
                    .ToList();
                table.ThrowIfHeaderValuesRepeatName(area.FirstPoint, values);
            }

            using (Worksheet.HoldTableFields(sortRange))
            {
                cellsCollection.RemapRows(rows, sortRange);
                Worksheet.OnSorted(sortRange);
            }

            Worksheet.ReadTableFields(sortRange);
        }

        private void SortRangeColumns()
        {
            var sortRange = SheetRange;
            var cellsCollection = Worksheet.Internals.CellsCollection;
            if (sortRange.IsEntireRow())
            {
                // If we're dealing with the entire row, we're not interested in the unused cells
                var lastColumnCell = cellsCollection.LastColumnUsed(Area.Full, XLCellsUsedOptions.Contents);

                // A worksheet without used cells has nothing to sort.
                if (lastColumnCell == 0)
                    return;

                sortRange = new Area(sortRange.FirstPoint, new Point(sortRange.BottomRow, lastColumnCell));
            }

            var comparer = new XLRangeColumnsSortComparer(Worksheet, sortRange, SortRows);
            CalculateFormulasIn(SortRows.Select(sortRow =>
            {
                var row = sortRange.TopRow + sortRow.ElementNumber - 1;
                return new Area(row, sortRange.LeftColumn, row, sortRange.RightColumn);
            }));

            var columns = new int[sortRange.Width];
            for (var i = 0; i < sortRange.Width; ++i)
                columns[i] = i + sortRange.LeftColumn;

            Array.Sort(columns, comparer);

            var tables = Worksheet.GetTablesToShift().Where(table => table.IsHeaderRowIn(sortRange)).ToList();

            // The move of the cells changes the array.
            var oldColumns = tables.Count > 0 ? columns.ToArray() : columns;
            Worksheet.ReadTableFieldsBeforeChange(sortRange);
            cellsCollection.RemapColumns(columns, sortRange);
            Worksheet.OnSorted(sortRange);
            foreach (var table in tables)
                table.MoveFields(sortRange, oldColumns);
        }

        /// <summary>
        /// Calculate the changed formulas of the workbook, if a cell of the areas needs it. Call it before code that reads the
        /// stored values, for example a sort.
        /// </summary>
        internal void CalculateFormulasIn(IEnumerable<Area> areas)
        {
            var needsCalculation = areas
                .SelectMany(area => Worksheet.Internals.CellsCollection.GetCells(area, cell => cell.Formula is not null))
                .Any(cell => cell.NeedsRecalculation);

            // A formula can fail, for example because of a circular reference. The cell then keeps its stored value.
            if (needsCalculation)
                Worksheet.Workbook.CalcEngine.CalculateFormulas(Worksheet.Workbook);
        }

        private IEnumerable<XLSortElement> ParseSortOrder(string columnsToSortBy, XLSortOrder defaultSortOrder, bool matchCase, bool ignoreBlanks)
        {
            foreach (var sortColumn in columnsToSortBy.Split(',').Select(coPair => coPair.Trim()))
            {
                var sortOrder = defaultSortOrder;

                String columnName;
                if (sortColumn.Contains(' '))
                {
                    var pair = sortColumn.Split(' ');
                    columnName = pair[0];
                    sortOrder = pair[1].Equals("ASC", StringComparison.OrdinalIgnoreCase) ? XLSortOrder.Ascending : XLSortOrder.Descending;
                }
                else
                {
                    columnName = sortColumn;
                }

                if (!Int32.TryParse(columnName, out Int32 columnNumber))
                    columnNumber = XLHelper.GetColumnNumberFromLetter(columnName);

                yield return new XLSortElement(
                    columnNumber,
                    sortOrder,
                    ignoreBlanks,
                    matchCase);
            }
        }

        #endregion Sort

        public XLRangeColumn ColumnQuick(Int32 column)
        {
            var firstCellAddress = new XLAddress(Worksheet,
                                                 RangeAddress.FirstAddress.RowNumber,
                                                 RangeAddress.FirstAddress.ColumnNumber + column - 1,
                                                 false,
                                                 false);
            var lastCellAddress = new XLAddress(Worksheet,
                                                RangeAddress.LastAddress.RowNumber,
                                                RangeAddress.FirstAddress.ColumnNumber + column - 1,
                                                false,
                                                false);
            return Worksheet.RangeColumn(new XLRangeAddress(firstCellAddress, lastCellAddress));
        }

        public IXLConditionalFormat AddConditionalFormat()
        {
            var cf = new XLConditionalFormat(Worksheet, SheetRange.ToAreaList());
            Worksheet.ConditionalFormats.Add(cf);
            return cf;
        }

        public void Select()
        {
            Worksheet.SelectedRanges.Add(AsRange());
        }

        public IXLRangeBase Grow()
        {
            return Grow(1);
        }

        public IXLRangeBase Grow(int growCount)
        {
            var firstRow = Math.Max(1, this.RangeAddress.FirstAddress.RowNumber - growCount);
            var firstColumn = Math.Max(1, this.RangeAddress.FirstAddress.ColumnNumber - growCount);

            var lastRow = Math.Min(XLHelper.MaxRowNumber, this.RangeAddress.LastAddress.RowNumber + growCount);
            var lastColumn = Math.Min(XLHelper.MaxColumnNumber, this.RangeAddress.LastAddress.ColumnNumber + growCount);

            return this.Worksheet.Range(firstRow, firstColumn, lastRow, lastColumn);
        }

        public IXLRangeBase? Shrink()
        {
            return Shrink(1);
        }

        public IXLRangeBase? Shrink(int shrinkCount)
        {
            var firstRow = this.RangeAddress.FirstAddress.RowNumber + shrinkCount;
            var firstColumn = this.RangeAddress.FirstAddress.ColumnNumber + shrinkCount;

            var lastRow = this.RangeAddress.LastAddress.RowNumber - shrinkCount;
            var lastColumn = this.RangeAddress.LastAddress.ColumnNumber - shrinkCount;

            if (firstRow > lastRow || firstColumn > lastColumn)
                return null;

            return this.Worksheet.Range(firstRow, firstColumn, lastRow, lastColumn);
        }

        public IXLRangeAddress? Intersection(IXLRangeBase? otherRange, Func<IXLCell, Boolean>? thisRangePredicate = null, Func<IXLCell, Boolean>? otherRangePredicate = null)
        {
            if (otherRange == null)
                return null;

            if (!this.Worksheet.Equals(otherRange.Worksheet))
                return null;

            if (thisRangePredicate == null && otherRangePredicate == null)
            {
                // Special case, no predicates. We can optimise this a bit then.
                return this.RangeAddress.Intersection(otherRange.RangeAddress);
            }
            else
            {
                thisRangePredicate = thisRangePredicate ?? (c => true);
                otherRangePredicate = otherRangePredicate ?? (c => true);

                var intersectionCells = this.Cells(c => thisRangePredicate(c) && otherRange.Cells(otherRangePredicate).Contains(c));

                if (!intersectionCells.Any())
                    return null;

                var firstRow = intersectionCells.Min(c => c.Address.RowNumber);
                var firstColumn = intersectionCells.Min(c => c.Address.ColumnNumber);

                var lastRow = intersectionCells.Max(c => c.Address.RowNumber);
                var lastColumn = intersectionCells.Max(c => c.Address.ColumnNumber);

                return new XLRangeAddress
                (
                    new XLAddress(this.Worksheet, firstRow, firstColumn, fixedRow: false, fixedColumn: false),
                    new XLAddress(this.Worksheet, lastRow, lastColumn, fixedRow: false, fixedColumn: false)
                );
            }
        }

        public IXLCells SurroundingCells(Func<IXLCell, Boolean>? predicate = null)
        {
            var cells = new XLCells(Worksheet, false, XLCellsUsedOptions.AllContents, predicate);
            this.Grow().Cells(c => !this.Contains(c)).OfType<XLCell>().ForEach(cells.Add);
            return cells;
        }

        public IXLCells Union(IXLRangeBase? otherRange, Func<IXLCell, Boolean>? thisRangePredicate = null, Func<IXLCell, Boolean>? otherRangePredicate = null)
        {
            if (otherRange == null)
                return thisRangePredicate is null ? Cells() : Cells(thisRangePredicate);

            var cells = new XLCells(Worksheet, false, XLCellsUsedOptions.AllContents);
            if (!this.Worksheet.Equals(otherRange.Worksheet))
                return cells;

            if (thisRangePredicate == null) thisRangePredicate = c => true;
            if (otherRangePredicate == null) otherRangePredicate = c => true;

            this.Cells(thisRangePredicate).Concat(otherRange.Cells(otherRangePredicate)).Distinct().OfType<XLCell>().ForEach(cells.Add);
            return cells;
        }

        public IXLCells Difference(IXLRangeBase? otherRange, Func<IXLCell, Boolean>? thisRangePredicate = null, Func<IXLCell, Boolean>? otherRangePredicate = null)
        {
            if (otherRange == null)
                return thisRangePredicate is null ? Cells() : Cells(thisRangePredicate);

            var cells = new XLCells(Worksheet, false, XLCellsUsedOptions.AllContents);
            if (!this.Worksheet.Equals(otherRange.Worksheet))
                return cells;

            if (thisRangePredicate == null) thisRangePredicate = c => true;
            if (otherRangePredicate == null) otherRangePredicate = c => true;

            this.Cells(c => thisRangePredicate(c) && !otherRange.Cells(otherRangePredicate).Contains(c)).OfType<XLCell>().ForEach(cells.Add);
            return cells;
        }

        private IEnumerable<IXLCell> CellsUsedInternal(XLCellsUsedOptions options, Func<IXLRange, IXLCell> selector, Func<IXLCell, bool>? predicate)
        {
            predicate ??= (t => true);

            // To avoid unnecessary initialization of thousands cells to not hang on very large CFs, DVs or merged ranges.
            var opt = options
                      & ~XLCellsUsedOptions.ConditionalFormats
                      & ~XLCellsUsedOptions.DataValidation
                      & ~XLCellsUsedOptions.MergedRanges;

            // If opt == 0 then we're basically back at unconstrained, so just set back the original options
            if (opt == XLCellsUsedOptions.NoConstraints)
                opt = options;

            IEnumerable<IXLCell> cellsUsed = CellsUsed(opt, predicate);

            if (options.HasFlag(XLCellsUsedOptions.ConditionalFormats))
            {
                var area = SheetRange;
                cellsUsed = cellsUsed.Union(
                    Worksheet.ConditionalFormats
                        .SelectMany<XLConditionalFormat, Area>(cf => cf.Areas.IntersectingWith(area))
                        .Select(cfArea => Worksheet.Range(cfArea))
                        .Select(selector)
                        .Where(predicate)
                );
            }
            if (options.HasFlag(XLCellsUsedOptions.DataValidation))
            {
                cellsUsed = cellsUsed.Union(
                    Worksheet.DataValidations
                        .GetAllInRange(RangeAddress)
                        .SelectMany(dv => dv.Ranges)
                        .Select(selector)
                        .Where(predicate)
                );
            }
            if (options.HasFlag(XLCellsUsedOptions.MergedRanges))
            {
                cellsUsed = cellsUsed.Union(
                    Worksheet.MergedRanges.GetIntersectedRanges(RangeAddress)
                        .Select(selector)
                        .Where(predicate)
                );
            }

            return cellsUsed;
        }
    }
}
