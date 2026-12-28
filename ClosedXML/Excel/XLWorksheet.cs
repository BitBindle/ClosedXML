using ClosedXML.Excel.Caching;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Drawings;
using ClosedXML.Excel.Ranges.Index;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using ClosedXML.Excel.Formatting;
using ClosedXML.Excel.InsertData;
using static ClosedXML.Excel.XLProtectionAlgorithm;

namespace ClosedXML.Excel
{
    internal class XLWorksheet : XLRangeBase, IXLWorksheet, IXLFormatContainer
    {
        #region Fields

        private readonly XLRangeFactory _rangeFactory;
        private readonly XLRangeRepository _rangeRepository;
        private readonly List<IXLRangeIndex> _rangeIndices;

        /// <summary>
        /// The repository has only one range for each address. If two ranges get the same address, one of them loses its
        /// entry. It is here, so it still moves with its cells.
        /// </summary>
        private readonly ConditionalWeakTable<XLRangeBase, Object?> _rangesWithoutEntry = [];

        private readonly XLRanges _selectedRanges;

        internal Int32 ZOrder = 1;
        private String _name;
        internal Int32 _position;

        private Double _rowHeight;
        private Boolean _tabActive;
        private XLSheetProtection _protection;

        /// <summary>
        /// Fake address to be used everywhere the invalid address is needed.
        /// </summary>
        internal readonly XLAddress InvalidAddress;

        #endregion Fields

        #region Constructor

        public XLWorksheet(String sheetName, XLWorkbook workbook, UInt32 sheetId)
            : base(
                new XLRangeAddress(
                    new XLAddress(null, XLHelper.MinRowNumber, XLHelper.MinColumnNumber, false, false),
                    new XLAddress(null, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber, false, false))
                )
        {
            Workbook = workbook;
            SheetId = sheetId;
            InvalidAddress = new XLAddress(this, 0, 0, false, false);

            var firstAddress = new XLAddress(this, RangeAddress.FirstAddress.RowNumber, RangeAddress.FirstAddress.ColumnNumber,
                                                   RangeAddress.FirstAddress.FixedRow, RangeAddress.FirstAddress.FixedColumn);
            var lastAddress = new XLAddress(this, RangeAddress.LastAddress.RowNumber, RangeAddress.LastAddress.ColumnNumber,
                                                  RangeAddress.LastAddress.FixedRow, RangeAddress.LastAddress.FixedColumn);
            RangeAddress = new XLRangeAddress(firstAddress, lastAddress);
            _rangeFactory = new XLRangeFactory(this);
            _rangeRepository = new XLRangeRepository(workbook, _rangeFactory.Create);
            _rangeIndices = new List<IXLRangeIndex>();

            Pictures = new XLPictures(this);
            DefinedNames = new XLDefinedNames(this);
            SheetView = new XLSheetView(this);
            Tables = new XLTables();
            Hyperlinks = new XLHyperlinks(this);
            DataValidations = new XLDataValidations(this);
            PivotTables = new XLPivotTables(this);
            _protection = new XLSheetProtection(DefaultProtectionAlgorithm);
            AutoFilter = new XLAutoFilter();
            ConditionalFormats = new XLConditionalFormats(this);
            ExtensionRules = new XLExtensionRules(this);
            SparklineGroupsInternal = new XLSparklineGroups(this);
            Internals = new XLWorksheetInternals
            {
                CellsCollection = new XLCellsCollection(this),
                ColumnsCollection = new XLColumnsCollection(),
                RowsCollection = new XLRowsCollection(),
                MergedRanges = new XLRanges(this, InvalidateSpills)
            };
            PageSetup = new XLPageSetup((XLPageSetup)workbook.PageOptions, this);
            Outline = new XLOutline(workbook.Outline);
            _columnWidth = workbook.ColumnWidth;
            ColumnWidthChanged = workbook.ColumnWidthChanged;
            _rowHeight = workbook.RowHeight;
            RowHeightChanged = Math.Abs(workbook.RowHeight - XLWorkbook.DefaultRowHeight) > XLHelper.Epsilon;

            XLHelper.ValidateSheetName(sheetName);
            _name = sheetName;
            Charts = new XLCharts();
            ShowFormulas = workbook.ShowFormulas;
            ShowGridLines = workbook.ShowGridLines;
            ShowOutlineSymbols = workbook.ShowOutlineSymbols;
            ShowRowColHeaders = workbook.ShowRowColHeaders;
            ShowRuler = workbook.ShowRuler;
            ShowWhiteSpace = workbook.ShowWhiteSpace;
            ShowZeros = workbook.ShowZeros;
            RightToLeft = workbook.RightToLeft;
            TabColor = XLColor.Automatic;
            _selectedRanges = new XLRanges(this);

            Author = workbook.Author;
        }

        #endregion Constructor

        internal SheetArea Area => new(Name, Excel.Area.Full);

        [Obsolete($"Use {nameof(DefinedNames)} instead.")]
        IXLDefinedNames IXLWorksheet.NamedRanges => DefinedNames;

        IXLDefinedNames IXLWorksheet.DefinedNames => DefinedNames;

        internal XLDefinedNames DefinedNames { get; }

        public override XLRangeType RangeType
        {
            get { return XLRangeType.Worksheet; }
        }

        /// <summary>
        /// Reference to a VML that contains notes, forms controls and so on. All such things are generally unified into
        /// a single legacy VML file, set during load/save.
        /// </summary>
        public string? LegacyDrawingId;

        private Double _columnWidth;

        public XLWorksheetInternals Internals { get; }

        /// <summary>
        /// The number of active operations that checked all their lines for array formulas before they
        /// started. These operations are a delete of many parts and an insert of full rows or columns.
        /// While the number is more than zero, an insert or a delete does not check array formulas again.
        /// </summary>
        internal int ArrayFormulaChecksSuspended { get; set; }

        /// <summary>
        /// Does an operation with more than one insert or delete show the rows outside of the filters at its end?
        /// </summary>
        private bool _isFilterChange;

        internal XLSparklineGroups SparklineGroupsInternal { get; }

        public XLRangeFactory RangeFactory
        {
            get { return _rangeFactory; }
        }

        internal Boolean RowHeightChanged { get; set; }

        internal Boolean ColumnWidthChanged { get; set; }

        /// <summary>
        /// <para>
        /// The id of a sheet that is unique across the workbook, kept across load/save.
        /// The ids of sheets are not reused. That is important for referencing the sheet
        /// range/point through sheetId. If sheetIds were reused, references would refer
        /// to the wrong sheet after the original sheetId was reused. Excel also doesn't
        /// reuse sheetIds.
        /// </para>
        /// <para>
        /// Referencing sheet through non-reused sheetIds means that reference can survive
        /// sheet renaming without any changes. Always &gt; 0 (Excel will crash on 0).
        /// </para>
        /// </summary>
        internal UInt32 SheetId { get; set; }

        /// <summary>
        /// A cached <c>r:id</c> of the sheet from the file. If the sheet is a new one (not
        /// yet saved), the value is null until workbook is saved. Use <see cref="SheetId"/>
        /// instead is possible. Mostly for removing deleted sheet parts during save.
        /// </summary>
        internal String? RelId { get; set; }

        public XLDataValidations DataValidations { get; private set; }

        public IXLCharts Charts { get; private set; }

        public XLSheetProtection Protection
        {
            get => _protection;
            set => _protection = value.Clone().CastTo<XLSheetProtection>();
        }

        public XLAutoFilter AutoFilter { get; private set; }

        /// <summary>
        /// The sort state of the file for cells that are not in an autofilter. A sort of the cells removes it.
        /// </summary>
        internal XLSortState? SortState { get; set; }

        public bool IsDeleted { get; internal set; }

        #region IXLFormatContainer

        /// <remarks>
        /// Format of a worksheet or <c>null</c> if worksheet has no format. In OOXML, worksheet
        /// doesn't actually has a format by itself, so this is mostly virtual. If all columns have
        /// format during the load, it is set to the format of the last column in a sheet (XFD).
        /// </remarks>
        /// <inheritdoc cref="IXLFormatContainer.FormatValue"/>
        public XLCellFormatValue? FormatValue { get; set; }

        internal override XLCellFormat Format => XLCellFormat.ForWorksheet(this);

        internal XLCellFormatValue GetFormat()
        {
            return FormatValue ?? Workbook.Styles.DefaultCellFormat;
        }

        #endregion

        #region IXLWorksheet Members

        public XLWorkbook Workbook { get; }

        public Double ColumnWidth
        {
            get { return _columnWidth; }
            set
            {
                ColumnWidthChanged = true;
                _columnWidth = value;
            }
        }

        public Double RowHeight
        {
            get { return _rowHeight; }
            set
            {
                RowHeightChanged = true;
                _rowHeight = value;
            }
        }

        public String Name
        {
            get { return _name; }
            set
            {
                if (_name == value) return;

                XLHelper.ValidateSheetName(value);

                Workbook.WorksheetsInternal.Rename(_name, value);
                _name = value;
            }
        }

        public Int32 Position
        {
            get { return _position; }
            set
            {
                if (value > Workbook.WorksheetsInternal.Count + Workbook.UnsupportedSheets.Count + 1)
                    throw new ArgumentOutOfRangeException(nameof(value), "Index must be equal or less than the number of worksheets + 1.");

                if (value == _position)
                    return;

                // The workbook does not have the deleted sheet, so the other sheets and the formulas do not change.
                if (IsDeleted)
                {
                    _position = value;
                    return;
                }

                // The visitor needs the old order of the sheets.
                var visitor = new MovedSheetVisitor(this, value);
                if (value < _position)
                {
                    Workbook.WorksheetsInternal
                        .Where<XLWorksheet>(w => w.Position >= value && w.Position < _position)
                        .ForEach(w => w._position += 1);
                    Workbook.UnsupportedSheets
                        .Where(w => w.Position >= value && w.Position < _position)
                        .ForEach(w => w.Position += 1);
                }

                if (value > _position)
                {
                    Workbook.WorksheetsInternal
                        .Where<XLWorksheet>(w => w.Position <= value && w.Position > _position)
                        .ForEach(w => (w)._position -= 1);
                    Workbook.UnsupportedSheets
                        .Where(w => w.Position <= value && w.Position > _position)
                        .ForEach(w => w.Position -= 1);
                }

                _position = value;
                Workbook.WorksheetsInternal.OnSheetMoved(visitor);
                Workbook.NotifyWorksheetMoved(this);
            }
        }

        public IXLPageSetup PageSetup { get; private set; }

        public IXLOutline Outline { get; private set; }

        IXLRow? IXLWorksheet.FirstRowUsed()
        {
            return FirstRowUsed();
        }

        IXLRow? IXLWorksheet.FirstRowUsed(XLCellsUsedOptions options)
        {
            return FirstRowUsed(options);
        }

        IXLRow? IXLWorksheet.LastRowUsed()
        {
            return LastRowUsed();
        }

        IXLRow? IXLWorksheet.LastRowUsed(XLCellsUsedOptions options)
        {
            return LastRowUsed(options);
        }

        IXLColumn IXLWorksheet.LastColumn()
        {
            return LastColumn();
        }

        IXLColumn IXLWorksheet.FirstColumn()
        {
            return FirstColumn();
        }

        IXLRow IXLWorksheet.FirstRow()
        {
            return FirstRow();
        }

        IXLRow IXLWorksheet.LastRow()
        {
            return LastRow();
        }

        IXLColumn? IXLWorksheet.FirstColumnUsed()
        {
            return FirstColumnUsed();
        }

        IXLColumn? IXLWorksheet.FirstColumnUsed(XLCellsUsedOptions options)
        {
            return FirstColumnUsed(options);
        }

        IXLColumn? IXLWorksheet.LastColumnUsed()
        {
            return LastColumnUsed();
        }

        IXLColumn? IXLWorksheet.LastColumnUsed(XLCellsUsedOptions options)
        {
            return LastColumnUsed(options);
        }

        public IXLColumns Columns()
        {
            var columnMap = new HashSet<Int32>();

            columnMap.UnionWith(Internals.CellsCollection.ColumnsUsedKeys);
            columnMap.UnionWith(Internals.ColumnsCollection.Keys);

            var retVal = new XLColumns(Workbook, this, this, columnMap.Select(Column));
            return retVal;
        }

        public IXLColumns Columns(String columns)
        {
            var retVal = new XLColumns(Workbook, null, this);
            var columnPairs = columns.Split(',');
            foreach (string tPair in columnPairs.Select(pair => pair.Trim()))
            {
                String firstColumn;
                String lastColumn;
                if (tPair.Contains(':') || tPair.Contains('-'))
                {
                    var columnRange = XLHelper.SplitRange(tPair);
                    firstColumn = columnRange[0];
                    lastColumn = columnRange[1];
                }
                else
                {
                    firstColumn = tPair;
                    lastColumn = tPair;
                }

                if (Int32.TryParse(firstColumn, out int tmp))
                {
                    foreach (IXLColumn col in Columns(Int32.Parse(firstColumn), Int32.Parse(lastColumn)))
                        retVal.Add((XLColumn)col);
                }
                else
                {
                    foreach (IXLColumn col in Columns(firstColumn, lastColumn))
                        retVal.Add((XLColumn)col);
                }
            }
            return retVal;
        }

        public IXLColumns Columns(String firstColumn, String lastColumn)
        {
            return Columns(XLHelper.GetColumnNumberFromLetter(firstColumn),
                           XLHelper.GetColumnNumberFromLetter(lastColumn));
        }

        public IXLColumns Columns(Int32 firstColumn, Int32 lastColumn)
        {
            var retVal = new XLColumns(Workbook, null, this);

            for (int co = firstColumn; co <= lastColumn; co++)
                retVal.Add(Column(co));
            return retVal;
        }

        public IXLRows Rows()
        {
            var rowMap = new HashSet<Int32>();

            rowMap.UnionWith(Internals.CellsCollection.RowsUsedKeys);
            rowMap.UnionWith(Internals.RowsCollection.Keys);

            var retVal = new XLRows(Workbook, this, this, rowMap.Select(Row));
            return retVal;
        }

        public IXLRows Rows(String rows)
        {
            var retVal = new XLRows(Workbook, null, this);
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

                Rows(Int32.Parse(firstRow), Int32.Parse(lastRow))
                    .ForEach(row => retVal.Add((XLRow)row));
            }
            return retVal;
        }

        public IXLRows Rows(Int32 firstRow, Int32 lastRow)
        {
            var retVal = new XLRows(Workbook, null, this);

            for (int ro = firstRow; ro <= lastRow; ro++)
                retVal.Add(Row(ro));
            return retVal;
        }

        IXLRow IXLWorksheet.Row(Int32 row)
        {
            return Row(row);
        }

        IXLColumn IXLWorksheet.Column(Int32 column)
        {
            return Column(column);
        }

        IXLColumn IXLWorksheet.Column(String column)
        {
            return Column(column);
        }

        IXLCell IXLWorksheet.Cell(int row, int column)
        {
            return Cell(row, column);
        }

        IXLCell IXLWorksheet.Cell(string cellAddressInRange)
        {
            return Cell(cellAddressInRange) ?? throw new ArgumentException($"'{cellAddressInRange}' is not A1 address or workbook named range.");
        }

        IXLCell IXLWorksheet.Cell(int row, string column)
        {
            return Cell(row, column);
        }

        IXLCell IXLWorksheet.Cell(IXLAddress cellAddressInRange)
        {
            return Cell(cellAddressInRange);
        }

        IXLRange IXLWorksheet.Range(IXLRangeAddress rangeAddress)
        {
            return Range(rangeAddress);
        }

        IXLRange IXLWorksheet.Range(string rangeAddress)
        {
            return Range(rangeAddress) ?? throw new ArgumentException($"'{rangeAddress}' is not A1 address or named range.");
        }

        IXLRange IXLWorksheet.Range(IXLCell firstCell, IXLCell lastCell)
        {
            return Range(firstCell, lastCell);
        }

        IXLRange IXLWorksheet.Range(string firstCellAddress, string lastCellAddress)
        {
            return Range(firstCellAddress, lastCellAddress);
        }

        IXLRange IXLWorksheet.Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress)
        {
            return Range(firstCellAddress, lastCellAddress);
        }

        IXLRange IXLWorksheet.Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn)
        {
            return Range(firstCellRow, firstCellColumn, lastCellRow, lastCellColumn);
        }

        IXLRanges IXLWorksheet.Ranges(String ranges) => Ranges(ranges);

        public IXLWorksheet CollapseRows()
        {
            Enumerable.Range(1, XLHelper.MaxOutlineLevel).ForEach(i => CollapseRows(i));
            return this;
        }

        public IXLWorksheet CollapseColumns()
        {
            Enumerable.Range(1, XLHelper.MaxOutlineLevel).ForEach(i => CollapseColumns(i));
            return this;
        }

        public IXLWorksheet ExpandRows()
        {
            Enumerable.Range(1, XLHelper.MaxOutlineLevel).ForEach(i => ExpandRows(i));
            return this;
        }

        public IXLWorksheet ExpandColumns()
        {
            Enumerable.Range(1, XLHelper.MaxOutlineLevel).ForEach(i => ExpandColumns(i));
            return this;
        }

        public IXLWorksheet CollapseRows(Int32 outlineLevel)
        {
            if (outlineLevel is < 1 or > XLHelper.MaxOutlineLevel)
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), $"Outline level must be between 1 and {XLHelper.MaxOutlineLevel}.");

            Internals.RowsCollection.Values.Where(r => r.OutlineLevel == outlineLevel).ForEach(r => r.Collapse());
            return this;
        }

        public IXLWorksheet CollapseColumns(Int32 outlineLevel)
        {
            if (outlineLevel is < 1 or > XLHelper.MaxOutlineLevel)
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), $"Outline level must be between 1 and {XLHelper.MaxOutlineLevel}.");

            Internals.ColumnsCollection.Values.Where(c => c.OutlineLevel == outlineLevel).ForEach(c => c.Collapse());
            if (Internals.ColumnsCollection.Tail is { } tail && tail.OutlineLevel == outlineLevel)
                tail.Collapse();

            return this;
        }

        public IXLWorksheet ExpandRows(Int32 outlineLevel)
        {
            if (outlineLevel is < 1 or > XLHelper.MaxOutlineLevel)
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), $"Outline level must be between 1 and {XLHelper.MaxOutlineLevel}.");

            Internals.RowsCollection.Values.Where(r => r.OutlineLevel == outlineLevel).ForEach(r => r.Expand());
            return this;
        }

        public IXLWorksheet ExpandColumns(Int32 outlineLevel)
        {
            if (outlineLevel is < 1 or > XLHelper.MaxOutlineLevel)
                throw new ArgumentOutOfRangeException(nameof(outlineLevel), $"Outline level must be between 1 and {XLHelper.MaxOutlineLevel}.");

            Internals.ColumnsCollection.Values.Where(c => c.OutlineLevel == outlineLevel).ForEach(c => c.Expand());
            if (Internals.ColumnsCollection.Tail is { } tail && tail.OutlineLevel == outlineLevel)
                tail.Expand();

            return this;
        }

        public void Delete()
        {
            Workbook.WorksheetsInternal.Delete(Name);
        }


        [Obsolete($"Used {nameof(DefinedName)} instead.")]
        IXLDefinedName IXLWorksheet.NamedRange(String name) => DefinedName(name);

        IXLDefinedName IXLWorksheet.DefinedName(String name) => DefinedName(name);

        internal XLDefinedName DefinedName(String name)
        {
            return DefinedNames.DefinedName(name);
        }

        IXLSheetView IXLWorksheet.SheetView { get => SheetView; }

        public XLSheetView SheetView { get; private set; }

        IXLTables IXLWorksheet.Tables => Tables;

        internal XLTables Tables { get; }

        public IXLTable Table(Int32 index)
        {
            return Tables.Table(index);
        }

        public IXLTable Table(String name)
        {
            return Tables.Table(name);
        }

        public IXLWorksheet CopyTo(String newSheetName)
        {
            return CopyTo(Workbook, newSheetName, Workbook.WorksheetsInternal.Count + 1);
        }

        public IXLWorksheet CopyTo(String newSheetName, Int32 position)
        {
            return CopyTo(Workbook, newSheetName, position);
        }

        public IXLWorksheet CopyTo(XLWorkbook workbook)
        {
            return CopyTo(workbook, Name, workbook.WorksheetsInternal.Count + 1);
        }

        public IXLWorksheet CopyTo(XLWorkbook workbook, String newSheetName)
        {
            return CopyTo(workbook, newSheetName, workbook.WorksheetsInternal.Count + 1);
        }

        public IXLWorksheet CopyTo(XLWorkbook workbook, String newSheetName, Int32 position)
        {
            if (this.IsDeleted)
                throw new InvalidOperationException($"`{this.Name}` has been deleted and cannot be copied.");

            // A new name changes the formula of a total, so read the names before the copy of the cells. A table with two equal
            // header texts has no fields. The read throws before the first change.
            foreach (var table in Tables)
            {
                if (table.RangeAddress.IsValid)
                    _ = table.GetCalculatedFieldNames();
            }

            using var heldNames = new FieldNameHold(Tables);
            using var copiedNames = new FieldNameHold();

            var targetSheet = (XLWorksheet)workbook.WorksheetsInternal.Add(newSheetName, position);

            // A new row or column gets the format and the size of the sheet, so set them first.
            targetSheet.ColumnWidth = ColumnWidth;
            targetSheet.ColumnWidthChanged = ColumnWidthChanged;
            targetSheet.RowHeight = RowHeight;
            targetSheet.RowHeightChanged = RowHeightChanged;

            // The default format of another workbook can be different, so the empty cells need the format of this one.
            var sheetFormat = workbook == Workbook ? FormatValue : GetFormat();
            if (sheetFormat is not null)
                targetSheet.FormatValue = workbook.Styles.GetRegisteredCellFormat(sheetFormat);

            // The copy of the cells below copies the cells of the rows and columns. A copy of the cells
            // of one row can have only part of an array formula, so copy only the properties here.
            foreach (var (columnNumber, column) in Internals.ColumnsCollection)
            {
                var targetColumn = targetSheet.Column(columnNumber);
                column.CopyPropertiesTo(targetColumn);
                targetColumn.OutlineLevel = column.OutlineLevel;
                targetColumn.Collapsed = column.Collapsed;
            }

            foreach (var (rowNumber, row) in Internals.RowsCollection)
            {
                var targetRow = targetSheet.Row(rowNumber);
                row.CopyPropertiesTo(targetRow);
                targetRow.OutlineLevel = row.OutlineLevel;
                targetRow.Collapsed = row.Collapsed;
            }

            Internals.CellsCollection.GetCells().ForEach(c =>
            {
                var targetCell = targetSheet.Cell(c.Address.RowNumber, c.Address.ColumnNumber);
                targetCell.CopyFromInternal(c, XLCellCopyOptions.Values | XLCellCopyOptions.Styles);
                targetCell.RemoveCopiedSpillValue(c, Excel.Area.Full);
            });
            ArrayFormulaCopy.CopyAll(this, targetSheet);
            Internals.ColumnsCollection.Tail?.CopyTo(targetSheet);
            foreach (var dataValidation in DataValidations)
            {
                targetSheet.DataValidations.CopyFrom(dataValidation);
            }

            targetSheet.Visibility = Visibility;
            targetSheet.TabColor = TabColor;
            targetSheet.Protection = Protection;
            targetSheet.ShowFormulas = ShowFormulas;
            targetSheet.ShowGridLines = ShowGridLines;
            targetSheet.ShowOutlineSymbols = ShowOutlineSymbols;
            targetSheet.ShowRowColHeaders = ShowRowColHeaders;
            targetSheet.ShowRuler = ShowRuler;
            targetSheet.ShowWhiteSpace = ShowWhiteSpace;
            targetSheet.ShowZeros = ShowZeros;
            targetSheet.RightToLeft = RightToLeft;
            targetSheet.PageSetup = new XLPageSetup((XLPageSetup)PageSetup, targetSheet);
            ((XLHeaderFooter)targetSheet.PageSetup.Header).Changed = true;
            ((XLHeaderFooter)targetSheet.PageSetup.Footer).Changed = true;
            targetSheet.Outline = new XLOutline(Outline);
            targetSheet.SheetView = new XLSheetView(targetSheet, SheetView);
            targetSheet.SelectedRanges.RemoveAll();

            foreach (var picture in Pictures)
                picture.CopyToSheetCopy(targetSheet);

            var newTableNames = CopyTablesTo(targetSheet, copiedNames);
            DefinedNames.ForEach<XLDefinedName>(nr => nr.CopyTo(targetSheet)); // Names must modify table references, so keep the order.
            copiedNames.ReplaceChangedHeaderFormulas();
            // Pivot tables that share a cache also share its copy in another workbook.
            var pivotCaches = new Dictionary<XLPivotCache, XLPivotCache>();
            foreach (var pivotTable in PivotTables)
            {
                if (!pivotCaches.TryGetValue(pivotTable.PivotCache, out var targetCache))
                {
                    targetCache = workbook.PivotCachesInternal.GetOrCopy(pivotTable.PivotCache);
                    pivotCaches.Add(pivotTable.PivotCache, targetCache);
                }

                pivotTable.CopyTo(targetSheet.Cell(pivotTable.TargetCell.Address.CastTo<XLAddress>().WithoutWorksheet()), targetCache);
            }

            // The conditional formats and the rules of the extension list have a common order.
            foreach (var cf in ConditionalFormats)
                targetSheet.ConditionalFormats.Add(new XLConditionalFormat(targetSheet, cf, cf.Areas) { Priority = cf.Priority });

            foreach (var rule in ExtensionRules)
                targetSheet.ExtensionRules.Add(new XLConditionalFormat(targetSheet, rule, rule.Areas) { Priority = rule.Priority });

            // The copy of the cells does not copy the sparklines, so copy all sparkline groups here.
            SparklineGroups.CopyTo(targetSheet);
            if (newTableNames.Count > 0)
                targetSheet.RenameTablesInRules(new XLTableRename(newTableNames));

            // The merge keeps the copied cells. A merge with the check clears all cells except the first cell.
            MergedRanges.ForEach(mr => targetSheet.Range(((XLRangeAddress)mr.RangeAddress).WithoutWorksheet()).Merge(false));

            // The area of a copied pivot table is one cell until Excel fills it. Excel asks the user before it replaces other cells.
            foreach (var pivotTable in PivotTables)
                pivotTable.ClearCells(targetSheet);

            SelectedRanges.ForEach(sr => targetSheet.SelectedRanges.Add(targetSheet.Range(((XLRangeAddress)sr.RangeAddress).WithoutWorksheet())));

            if (AutoFilter.IsEnabled && AutoFilter.Range is not null)
            {
                var range = targetSheet.Range(((XLRangeAddress)AutoFilter.Range.RangeAddress).WithoutWorksheet());
                range.SetAutoFilter();
                targetSheet.AutoFilter.CopyConditionsFrom(AutoFilter);
            }

            targetSheet.SortState = SortState?.Copy(workbook.Styles);

            return targetSheet;
        }

        /// <summary>
        /// Read the names of the fields one time before a change of several header cells, and hold them until the dispose. Then
        /// call <see cref="ReadTableFields"/>.
        /// </summary>
        internal FieldNameHold HoldTableFields(Area area) => FieldNameHold.ForChange(Tables.Where<XLTable>(table => table.IsHeaderRowIn(area)));

        /// <summary>
        /// Read the names of the fields before a change of their header cells. The formulas use these names, and after the change
        /// no cell has them. The read also writes the names to the empty header cells, because the name of an empty cell depends
        /// on the other cells. Call <see cref="ReadTableFields"/> after the change.
        /// </summary>
        internal void ReadTableFieldsBeforeChange(Area area)
        {
            foreach (var table in Tables)
            {
                if (table.IsHeaderRowIn(area))
                    table.ReadUniqueFieldNames();
            }
        }

        /// <summary>
        /// Change the fields and the totals of the tables to the contents of the cells in the area.
        /// </summary>
        internal void ReadTableFields(Area changedArea)
        {
            foreach (var table in Tables)
                table.ReadFieldsAfterChange(changedArea);
        }

        /// <summary>
        /// Call after the area gets a new formula. A new formula does not change the names of the fields. The calculation can
        /// change them.
        /// </summary>
        internal void OnFormulaSet(Area changedArea)
        {
            foreach (var table in Tables)
                table.OnFormulaSet(changedArea);
        }

        /// <summary>
        /// Call after the area loses a formula. The formula can be the total of a field.
        /// </summary>
        internal void OnFormulaRemoved(Area changedArea)
        {
            foreach (var table in Tables)
                table.ReadTotals(changedArea);
        }

        /// <summary>
        /// Get the tables that a shift does not move, but that can get different header cells or totals cells. Call the method
        /// before the tables move.
        /// </summary>
        private List<XLTable> GetTablesWithChangedCells(XLCellShift shift)
        {
            return Tables.Where<XLTable>(table => table.RangeAddress.IsValid && !table.IsMovedBy(shift) && table.Area.Intersects(shift.MovedArea)).ToList();
        }

        /// <summary>
        /// Copy the tables to a copy of the sheet. The copy already has the cells. The name of a table must be unique in
        /// the workbook. If a copied table gets a new name, the formulas of the copied sheet use the new name.
        /// </summary>
        /// <param name="targetSheet">The copy of the sheet.</param>
        /// <param name="copiedNames">The copies keep the names of their fields until the dispose of the object.</param>
        /// <returns>The new names of the tables. The key is the name of the source.</returns>
        private Dictionary<string, string> CopyTablesTo(XLWorksheet targetSheet, FieldNameHold copiedNames)
        {
            var newNames = new Dictionary<string, string>();
            var usedNames = TableNameGenerator.GetTableNames(targetSheet.Workbook);

            // The copy gets the defined names of this sheet after the tables.
            usedNames.UnionWith(DefinedNames.Select<XLDefinedName, string>(definedName => definedName.Name));
            foreach (var table in Tables)
            {
                var newName = TableNameGenerator.GetCopyName(targetSheet.Workbook, table.Name, usedNames);
                table.CopyTo(targetSheet, copyData: false, newName, copiedNames);
                if (newName != table.Name)
                    newNames.Add(table.Name, newName);
            }

            if (newNames.Count > 0)
                targetSheet.RenameTablesInFormulas(targetSheet.Tables, Excel.Area.Full, newNames);

            return newNames;
        }

        /// <summary>
        /// Change the names of tables in the conditional formats, the data validations and the sparklines of a copied sheet.
        /// </summary>
        private void RenameTablesInRules(XLTableRename rename)
        {
            foreach (var listener in new IWorkbookListener[] { DataValidations, ConditionalFormats, ExtensionRules }.Concat(SparklineGroupsInternal))
                listener.OnReferencesRenamed(rename);
        }

        /// <summary>
        /// Change the names of tables in the formulas of copied cells.
        /// </summary>
        /// <param name="tables">The copied tables. The formula of a hidden totals row is not in a cell.</param>
        /// <param name="area">The area of the copied cells.</param>
        /// <param name="newNames">The new names. The key is the old name.</param>
        internal void RenameTablesInFormulas(IEnumerable<XLTable> tables, Area area, Dictionary<string, string> newNames)
        {
            var tableRename = new RenameRefModVisitor { Tables = newNames };
            foreach (var formula in tables.SelectMany(table => table.HiddenTotalsRowFormulas))
                formula.ChangeNames(tableRename);

            foreach (var formula in tables.SelectMany(table => table.CalculatedColumnFormulas))
                formula.ChangeNames(tableRename);

            var formulaSlice = Internals.CellsCollection.FormulaSlice;
            var renamedFormulas = new List<(Point Point, XLCellFormula Formula)>();
            using (var enumerator = formulaSlice.GetForwardEnumerator(area))
            {
                while (enumerator.MoveNext())
                {
                    // All cells of an array formula share the formula, so change it only one time.
                    if (enumerator.Current is not { } formula || (formula.Type == FormulaType.Array && formula.Range.FirstPoint != enumerator.Point))
                        continue;

                    if (formula.GetCopyWithTableNames(enumerator.Point, Name, tableRename) is { } renamedFormula)
                        renamedFormulas.Add((enumerator.Point, renamedFormula));
                }
            }

            foreach (var (point, formula) in renamedFormulas)
            {
                if (formula.Type == FormulaType.Array)
                    SetArrayFormula(formula);
                else
                    formulaSlice.Set(point, formula);
            }
        }

        /// <summary>
        /// Set an array formula in all cells of its range. The method does not check the cells of the range.
        /// </summary>
        /// <param name="arrayFormula">The array formula.</param>
        internal void SetArrayFormula(XLCellFormula arrayFormula)
        {
            var range = arrayFormula.Range;
            Internals.CellsCollection.FormulaSlice.SetArray(range, arrayFormula);

            // The sheet part keeps the text result of a formula, not the shared string table.
            var valueSlice = Internals.CellsCollection.ValueSlice;
            foreach (var point in range)
                valueSlice.SetShareString(point, false);

            // All cells of the range share the formula, so this marks all cells.
            arrayFormula.IsDirty = true;
            Workbook.CalcEngine.MarkDirty(this, range);
            OnFormulaSet(range);
        }

        /// <summary>
        /// Mark the dynamic array formulas that need a cell of the area for their spill as dirty. A merged range or a
        /// table of the area changed, so it can block the spill or allow it.
        /// </summary>
        internal void InvalidateSpills(Area area) => Internals.CellsCollection.FormulaSlice.Spills.Invalidate(area);

        /// <summary>
        /// Set a data table formula. A data table has its formula only in the first cell of its range.
        /// </summary>
        /// <param name="dataTable">The data table formula.</param>
        internal void SetDataTable(XLCellFormula dataTable)
        {
            var point = dataTable.Range.FirstPoint;
            Internals.CellsCollection.FormulaSlice.Set(point, dataTable);
            Internals.CellsCollection.ValueSlice.SetShareString(point, false);
        }

        internal XLHyperlinks Hyperlinks { get; }

        IXLHyperlinks IXLWorksheet.Hyperlinks => Hyperlinks;

        IXLDataValidations IXLWorksheet.DataValidations
        {
            get { return DataValidations; }
        }

        private XLWorksheetVisibility _visibility;

        public XLWorksheetVisibility Visibility
        {
            get { return _visibility; }
            set
            {
                if (value != XLWorksheetVisibility.Visible)
                    TabSelected = false;

                _visibility = value;
            }
        }

        public IXLWorksheet Hide()
        {
            Visibility = XLWorksheetVisibility.Hidden;
            return this;
        }

        public IXLWorksheet Unhide()
        {
            Visibility = XLWorksheetVisibility.Visible;
            return this;
        }

        IXLSheetProtection IXLProtectable<IXLSheetProtection, XLSheetProtectionElements>.Protection
        {
            get => Protection;
            set => Protection = (XLSheetProtection)value;
        }

        public IXLSheetProtection Protect(Algorithm algorithm = DefaultProtectionAlgorithm)
        {
            return Protection.Protect(algorithm);
        }

        public IXLSheetProtection Protect(XLSheetProtectionElements allowedElements)
            => Protection.Protect(allowedElements);

        public IXLSheetProtection Protect(Algorithm algorithm, XLSheetProtectionElements allowedElements)
            => Protection.Protect(algorithm, allowedElements);

        public IXLSheetProtection Protect(String password, Algorithm algorithm = DefaultProtectionAlgorithm)
        {
            return Protection.Protect(password, algorithm, XLSheetProtectionElements.SelectEverything);
        }

        public IXLSheetProtection Protect(String password, Algorithm algorithm, XLSheetProtectionElements allowedElements)
        {
            return Protection.Protect(password, algorithm, allowedElements);
        }

        IXLElementProtection IXLProtectable.Protect(Algorithm algorithm)
        {
            return Protect(algorithm);
        }

        IXLElementProtection IXLProtectable.Protect(String password, Algorithm algorithm)
        {
            return Protect(password, algorithm);
        }

        public IXLSheetProtection Unprotect()
        {
            return Protection.Unprotect();
        }

        public IXLSheetProtection Unprotect(String password)
        {
            return Protection.Unprotect(password);
        }

        IXLElementProtection IXLProtectable.Unprotect()
        {
            return Unprotect();
        }

        IXLElementProtection IXLProtectable.Unprotect(String password)
        {
            return Unprotect(password);
        }

        public new IXLRange Sort()
        {
            return GetRangeForSort().Sort();
        }

        public new IXLRange Sort(String columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
                                 Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return GetRangeForSort().Sort(columnsToSortBy, sortOrder, matchCase, ignoreBlanks);
        }

        public new IXLRange Sort(Int32 columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending,
                                 Boolean matchCase = false, Boolean ignoreBlanks = true)
        {
            return GetRangeForSort().Sort(columnToSortBy, sortOrder, matchCase, ignoreBlanks);
        }

        public new IXLRange SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false,
                                            Boolean ignoreBlanks = true)
        {
            return GetRangeForSort().SortLeftToRight(sortOrder, matchCase, ignoreBlanks);
        }

        public Boolean ShowFormulas { get; set; }

        public Boolean ShowGridLines { get; set; }

        public Boolean ShowOutlineSymbols { get; set; }

        public Boolean ShowRowColHeaders { get; set; }

        public Boolean ShowRuler { get; set; }

        public Boolean ShowWhiteSpace { get; set; }

        public Boolean ShowZeros { get; set; }

        public IXLWorksheet SetShowFormulas()
        {
            ShowFormulas = true;
            return this;
        }

        public IXLWorksheet SetShowFormulas(Boolean value)
        {
            ShowFormulas = value;
            return this;
        }

        public IXLWorksheet SetShowGridLines()
        {
            ShowGridLines = true;
            return this;
        }

        public IXLWorksheet SetShowGridLines(Boolean value)
        {
            ShowGridLines = value;
            return this;
        }

        public IXLWorksheet SetShowOutlineSymbols()
        {
            ShowOutlineSymbols = true;
            return this;
        }

        public IXLWorksheet SetShowOutlineSymbols(Boolean value)
        {
            ShowOutlineSymbols = value;
            return this;
        }

        public IXLWorksheet SetShowRowColHeaders()
        {
            ShowRowColHeaders = true;
            return this;
        }

        public IXLWorksheet SetShowRowColHeaders(Boolean value)
        {
            ShowRowColHeaders = value;
            return this;
        }

        public IXLWorksheet SetShowRuler()
        {
            ShowRuler = true;
            return this;
        }

        public IXLWorksheet SetShowRuler(Boolean value)
        {
            ShowRuler = value;
            return this;
        }

        public IXLWorksheet SetShowWhiteSpace()
        {
            ShowWhiteSpace = true;
            return this;
        }

        public IXLWorksheet SetShowWhiteSpace(Boolean value)
        {
            ShowWhiteSpace = value;
            return this;
        }

        public IXLWorksheet SetShowZeros()
        {
            ShowZeros = true;
            return this;
        }

        public IXLWorksheet SetShowZeros(Boolean value)
        {
            ShowZeros = value;
            return this;
        }

        public XLColor TabColor { get; set; }

        public IXLWorksheet SetTabColor(XLColor color)
        {
            TabColor = color;
            return this;
        }

        public Boolean TabSelected { get; set; }

        public Boolean TabActive
        {
            get { return _tabActive; }
            set
            {
                if (value && !_tabActive)
                {
                    foreach (XLWorksheet ws in Worksheet.Workbook.WorksheetsInternal)
                        ws._tabActive = false;

                    foreach (var unsupportedSheet in Workbook.UnsupportedSheets.Where(us => us.IsActive))
                    {
                        unsupportedSheet.IsActive = false;
                        unsupportedSheet.IsReplaced = true;
                    }
                }
                _tabActive = value;
            }
        }

        public IXLWorksheet SetTabSelected()
        {
            TabSelected = true;
            return this;
        }

        public IXLWorksheet SetTabSelected(Boolean value)
        {
            TabSelected = value;
            return this;
        }

        public IXLWorksheet SetTabActive()
        {
            TabActive = true;
            return this;
        }

        public IXLWorksheet SetTabActive(Boolean value)
        {
            TabActive = value;
            return this;
        }

        IXLPivotTable IXLWorksheet.PivotTable(String name)
        {
            return PivotTable(name);
        }

        IXLPivotTables IXLWorksheet.PivotTables => PivotTables;

        public XLPivotTables PivotTables { get; }

        public Boolean RightToLeft { get; set; }

        public IXLWorksheet SetRightToLeft()
        {
            RightToLeft = true;
            return this;
        }

        public IXLWorksheet SetRightToLeft(Boolean value)
        {
            RightToLeft = value;
            return this;
        }

        public override XLRanges Ranges(String ranges)
        {
            var retVal = new XLRanges(Workbook);
            foreach (string rangeAddressStr in ranges.Split(',').Select(s => s.Trim()))
            {
                if (rangeAddressStr.StartsWith("#REF!"))
                {
                    continue;
                }
                else if (XLHelper.IsValidRangeAddress(rangeAddressStr))
                {
                    retVal.Add(Range(new XLRangeAddress(Worksheet, rangeAddressStr)));
                }
                else if (DefinedNames.TryGetValue(rangeAddressStr, out var worksheetNamedRange))
                {
                    worksheetNamedRange.Ranges.ForEach(retVal.Add);
                }
                else if (Workbook.DefinedNames.TryGetValue(rangeAddressStr, out var workbookDefinedName)
                    && workbookDefinedName.Ranges.First().Worksheet == this)
                {
                    workbookDefinedName.Ranges.ForEach(retVal.Add);
                }
            }
            return retVal;
        }

        IXLAutoFilter IXLWorksheet.AutoFilter
        {
            get { return AutoFilter; }
        }

        public IXLRows RowsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents, Func<IXLRow, Boolean>? predicate = null)
        {
            var rows = new XLRows(Workbook, worksheet: null, this);
            var rowsUsed = new HashSet<Int32>();
            foreach (var rowNum in Internals.RowsCollection.Keys.Concat(Internals.CellsCollection.RowsUsedKeys))
            {
                if (!rowsUsed.Add(rowNum))
                {
                    continue;
                }
                var row = Row(rowNum);
                if (!row.IsEmpty(options) && (predicate == null || predicate(row)))
                    rows.Add(row);
            }
            return rows;
        }

        public IXLRows RowsUsed(Func<IXLRow, Boolean>? predicate = null)
        {
            return RowsUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        public IXLColumns ColumnsUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents, Func<IXLColumn, Boolean>? predicate = null)
        {
            var columns = new XLColumns(Workbook, worksheet: null, defaultStyleSheet: this);
            var columnsUsed = new HashSet<Int32>();
            Internals.ColumnsCollection.Keys.ForEach(r => columnsUsed.Add(r));
            Internals.CellsCollection.ColumnsUsedKeys.ForEach(r => columnsUsed.Add(r));
            foreach (var columnNum in columnsUsed)
            {
                var column = Column(columnNum);
                if (!column.IsEmpty(options) && (predicate == null || predicate(column)))
                    columns.Add(column);
            }
            return columns;
        }

        public IXLColumns ColumnsUsed(Func<IXLColumn, Boolean>? predicate = null)
        {
            return ColumnsUsed(XLCellsUsedOptions.AllContents, predicate);
        }

        internal void RegisterRangeIndex(IXLRangeIndex rangeIndex)
        {
            _rangeIndices.Add(rangeIndex);
        }

        internal void Cleanup()
        {
            Internals.Dispose();
            foreach (var picture in Pictures)
                picture.Dispose();

            _rangeRepository.Clear();
            _rangesWithoutEntry.Clear();
            _rangeIndices.Clear();
        }

        #endregion IXLWorksheet Members

        #region Outlines

        public Int32 GetMaxColumnOutline()
        {
            return Internals.ColumnsCollection.Values.Select(column => column.OutlineLevel).DefaultIfEmpty(0).Max();
        }

        public Int32 GetMaxRowOutline()
        {
            return Internals.RowsCollection.Values.Select(row => row.OutlineLevel).DefaultIfEmpty(0).Max();
        }

        #endregion Outlines

        public XLRow? FirstRowUsed()
        {
            return FirstRowUsed(XLCellsUsedOptions.AllContents);
        }

        public XLRow? FirstRowUsed(XLCellsUsedOptions options)
        {
            var rngRow = AsRange().FirstRowUsed(options);
            return rngRow != null ? Row(rngRow.RangeAddress.FirstAddress.RowNumber) : null;
        }

        public XLRow? LastRowUsed()
        {
            return LastRowUsed(XLCellsUsedOptions.AllContents);
        }

        public XLRow? LastRowUsed(XLCellsUsedOptions options)
        {
            var rngRow = AsRange().LastRowUsed(options);
            return rngRow != null ? Row(rngRow.RangeAddress.LastAddress.RowNumber) : null;
        }

        public XLColumn LastColumn()
        {
            return Column(XLHelper.MaxColumnNumber);
        }

        public XLColumn FirstColumn()
        {
            return Column(1);
        }

        public XLRow FirstRow()
        {
            return Row(1);
        }

        public XLRow LastRow()
        {
            return Row(XLHelper.MaxRowNumber);
        }

        public XLColumn? FirstColumnUsed()
        {
            return FirstColumnUsed(XLCellsUsedOptions.AllContents);
        }

        public XLColumn? FirstColumnUsed(XLCellsUsedOptions options)
        {
            var rngColumn = AsRange().FirstColumnUsed(options);
            return rngColumn != null ? Column(rngColumn.RangeAddress.FirstAddress.ColumnNumber) : null;
        }

        public XLColumn? LastColumnUsed()
        {
            return LastColumnUsed(XLCellsUsedOptions.AllContents);
        }

        public XLColumn? LastColumnUsed(XLCellsUsedOptions options)
        {
            var rngColumn = AsRange().LastColumnUsed(options);
            return rngColumn != null ? Column(rngColumn.RangeAddress.LastAddress.ColumnNumber) : null;
        }

        public XLRow Row(Int32 row)
        {
            return Row(row, true);
        }

        public XLColumn Column(Int32 columnNumber)
        {
            return Column(columnNumber, true);
        }

        internal XLColumn Column(Int32 columnNumber, Boolean pingCells)
        {
            if (columnNumber <= 0 || columnNumber > XLHelper.MaxColumnNumber)
                throw new ArgumentOutOfRangeException(nameof(columnNumber), $"Column number must be between 1 and {XLHelper.MaxColumnNumber}");

            if (Internals.ColumnsCollection.TryGetValue(columnNumber, out var column))
                return column;
            else
            {
                if (pingCells)
                {
                    // This is a new column so we're going to reference all
                    // cells in this column to preserve their formatting
                    Internals.RowsCollection.Keys.ForEach(r => Cell(r, columnNumber).PingStyle());
                }

                column = RangeFactory.CreateColumn(columnNumber);
                if (Internals.ColumnsCollection.Tail is { } tail && tail.Contains(columnNumber))
                    tail.CopyPropertiesTo(column);

                Internals.ColumnsCollection.Add(columnNumber, column);
            }

            return column;
        }

        public IXLColumn Column(String column)
        {
            return Column(XLHelper.GetColumnNumberFromLetter(column));
        }

        public override XLRange AsRange()
        {
            return Range(1, 1, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);
        }

        internal override void WorksheetRangeShiftedColumns(XLRange range, int columnsShifted)
        {
            if (!range.IsEntireColumn())
            {
                var model = new XLRangeAddress(
                    range.RangeAddress.FirstAddress,
                    new XLAddress(range.RangeAddress.LastAddress.RowNumber, XLHelper.MaxColumnNumber, false, false));
                var rangesToSplit = Worksheet.MergedRanges
                    .GetIntersectedRanges(model)
                    .Where(r => r.RangeAddress.FirstAddress.RowNumber < range.RangeAddress.FirstAddress.RowNumber ||
                                r.RangeAddress.LastAddress.RowNumber > range.RangeAddress.LastAddress.RowNumber)
                    .ToList();
                foreach (var rangeToSplit in rangesToSplit)
                {
                    Worksheet.MergedRanges.Remove(rangeToSplit);
                }
            }

            ShiftPageBreaksColumns(range, columnsShifted);
            ShiftColumnNumbers(range, columnsShifted);

            var sheetListeners = GetSheetListeners();

            if (columnsShifted > 0)
            {
                var insertedArea = Excel.Area
                    .FromRangeAddress(range.RangeAddress)
                    .SliceFromLeft(1)
                    .ExtendRight(columnsShifted - 1);
                ShiftSortStates(new XLCellShift(this, insertedArea, IsInsert: true, IsRowShift: false));
                foreach (var listener in sheetListeners)
                    listener.OnInsertAreaAndShiftRight(range.Worksheet, insertedArea);
            }
            else if (columnsShifted < 0)
            {
                var area = Excel.Area.FromRangeAddress(range.RangeAddress);
                ShiftSortStates(new XLCellShift(this, area, IsInsert: false, IsRowShift: false));
                foreach (var listener in sheetListeners)
                    listener.OnDeleteAreaAndShiftLeft(range.Worksheet, area);
            }
        }

        private void ShiftPageBreaksColumns(XLRange range, int columnsShifted)
        {
            // A shift of some cells of a column doesn't move the column.
            if (range.IsEntireColumn())
                ShiftPageBreaks(PageSetup.ColumnBreaks, range.RangeAddress.FirstAddress.ColumnNumber, columnsShifted, XLHelper.MaxColumnNumber);
        }

        /// <summary>
        /// Move the page breaks after an insert or a delete of full rows or full columns.
        /// </summary>
        /// <param name="breaks">The last line before each break.</param>
        /// <param name="firstLine">The first inserted or deleted line.</param>
        /// <param name="shift">The number of inserted lines, or the negative number of deleted lines.</param>
        /// <param name="lastLine">The number of the last line of a sheet.</param>
        private static void ShiftPageBreaks(List<Int32> breaks, Int32 firstLine, Int32 shift, Int32 lastLine)
        {
            for (var i = 0; i < breaks.Count; i++)
            {
                // The lines before and after the deleted lines stay on different pages.
                if (breaks[i] >= firstLine)
                    breaks[i] = Math.Max(breaks[i] + shift, firstLine - 1);
            }

            var shiftedBreaks = breaks.Where(b => b > 0 && b <= lastLine).Distinct().Order().ToList();
            breaks.Clear();
            breaks.AddRange(shiftedBreaks);
        }

        internal override void WorksheetRangeShiftedRows(XLRange range, int rowsShifted)
        {
            if (!range.IsEntireRow())
            {
                var model = new XLRangeAddress(
                    range.RangeAddress.FirstAddress,
                    new XLAddress(XLHelper.MaxRowNumber, range.RangeAddress.LastAddress.ColumnNumber, false, false));
                var rangesToSplit = Worksheet.MergedRanges
                    .GetIntersectedRanges(model)
                    .Where(r => r.RangeAddress.FirstAddress.ColumnNumber < range.RangeAddress.FirstAddress.ColumnNumber ||
                                r.RangeAddress.LastAddress.ColumnNumber > range.RangeAddress.LastAddress.ColumnNumber)
                    .ToList();
                foreach (var rangeToSplit in rangesToSplit)
                {
                    Worksheet.MergedRanges.Remove(rangeToSplit);
                }
            }

            ShiftPageBreaksRows(range, rowsShifted);
            ShiftRowNumbers(range, rowsShifted);

            var sheetListeners = GetSheetListeners();

            if (rowsShifted > 0)
            {
                var insertedArea = Excel.Area
                    .FromRangeAddress(range.RangeAddress)
                    .SliceFromTop(1)
                    .ExtendBelow(rowsShifted - 1);
                ShiftSortStates(new XLCellShift(this, insertedArea, IsInsert: true, IsRowShift: true));
                foreach (var listener in sheetListeners)
                    listener.OnInsertAreaAndShiftDown(range.Worksheet, insertedArea);
            }
            else if (rowsShifted < 0)
            {
                var area = Excel.Area.FromRangeAddress(range.RangeAddress);
                ShiftSortStates(new XLCellShift(this, area, IsInsert: false, IsRowShift: true));
                foreach (var listener in sheetListeners)
                    listener.OnDeleteAreaAndShiftUp(range.Worksheet, area);
            }
        }

        /// <summary>
        /// Shift the parts of the sheet that have row numbers instead of ranges.
        /// </summary>
        private void ShiftRowNumbers(XLRange range, int rowsShifted)
        {
            var area = Excel.Area.FromRangeAddress(range.RangeAddress);
            if (!area.HasFullRowWidth)
                return;

            var pageSetup = (XLPageSetup)PageSetup;
            if (rowsShifted > 0)
                pageSetup.InsertRows(area.TopRow, rowsShifted);
            else
                pageSetup.DeleteRows(area.TopRow, -rowsShifted);
        }

        /// <summary>
        /// Shift the parts of the sheet that have column numbers instead of ranges.
        /// </summary>
        private void ShiftColumnNumbers(XLRange range, int columnsShifted)
        {
            var area = Excel.Area.FromRangeAddress(range.RangeAddress);
            if (area.HasFullColumnHeight)
            {
                var pageSetup = (XLPageSetup)PageSetup;
                if (columnsShifted > 0)
                    pageSetup.InsertColumns(area.LeftColumn, columnsShifted);
                else
                    pageSetup.DeleteColumns(area.LeftColumn, -columnsShifted);
            }

            // The ranges of the filters have not been shifted yet.
            if (AutoFilter.Range is { RangeAddress.IsValid: true } filterRange)
                ShiftFilter(AutoFilter, filterRange.RangeAddress);

            foreach (var table in GetTablesToShift())
            {
                if (table.ExistingAutoFilter is { } tableFilter)
                    ShiftFilter(tableFilter, table.RangeAddress);
            }

            void ShiftFilter(XLAutoFilter filter, IXLRangeAddress filterAddress)
            {
                var filterArea = Excel.Area.FromRangeAddress(filterAddress);
                if (columnsShifted > 0)
                    filter.InsertColumns(filterArea, area.SliceFromLeft(1).ExtendRight(columnsShifted - 1));
                else
                    filter.DeleteColumns(filterArea, area);
            }
        }

        /// <summary>
        /// Get the hidden rows that a delete of cells shows. The delete removes a condition of their filter, and they match the
        /// other conditions. A filter that loses its last condition is not part of the result.
        /// </summary>
        /// <param name="deletedArea">The deleted area. The delete shifts cells to the left.</param>
        /// <returns>The filters with their rows. Give them to <see cref="ShowFilteredRows"/> after the delete.</returns>
        internal List<(XLAutoFilter Filter, IReadOnlyList<XLRow> Rows)> GetFilteredRowsShownByDelete(Area deletedArea)
        {
            var shownRows = new List<(XLAutoFilter, IReadOnlyList<XLRow>)>();
            AddShownRows(AutoFilter);
            foreach (var table in Tables.Cast<XLTable>())
            {
                // A table without a header row has no active filter, so its rows stay hidden.
                if (table.HasFilterCondition)
                    AddShownRows(table.AutoFilter);
            }

            return shownRows;

            void AddShownRows(XLAutoFilter filter)
            {
                var rows = filter.GetRowsShownByDelete(deletedArea);
                if (rows.Count > 0)
                    shownRows.Add((filter, rows));
            }
        }

        /// <summary>
        /// Show the rows that no filter hides after a delete of cells.
        /// </summary>
        /// <param name="shownRows">The result of <see cref="GetFilteredRowsShownByDelete"/> from before the delete.</param>
        internal void ShowFilteredRows(List<(XLAutoFilter Filter, IReadOnlyList<XLRow> Rows)> shownRows)
        {
            if (shownRows.Count == 0)
                return;

            foreach (var (filter, rows) in shownRows)
            {
                // The filter of a table in the same rows can also hide a row. The delete can have removed this filter.
                var otherFilteredRows = GetFilteredRows(except: filter);
                foreach (var row in rows)
                {
                    if (!IsInRows(otherFilteredRows, row.RowNumber()))
                        row.Unhide();
                }
            }

            Workbook.CalcEngine.OnFilterChanged();
        }

        /// <summary>
        /// Move the references of the sort states. The ranges of the filters have not been shifted yet.
        /// </summary>
        private void ShiftSortStates(XLCellShift shift)
        {
            if (SortState?.TryShift(shift) == false)
                SortState = null;

            if (AutoFilter.Range is { RangeAddress.IsValid: true } filterRange)
                AutoFilter.ShiftSortState(Excel.Area.FromRangeAddress(filterRange.RangeAddress), shift, hasHeaderRow: true);

            foreach (var table in GetTablesToShift())
                table.ExistingAutoFilter?.ShiftSortState(table.FilterArea, shift, table.ShowHeaderRow, table.Area);
        }

        /// <summary>
        /// Remove the sort states of a file that the sort of an area changes.
        /// </summary>
        internal void OnSorted(Area sortedArea)
        {
            if (SortState?.Intersects(sortedArea) == true)
                SortState = null;

            AutoFilter.OnSorted(sortedArea);
            foreach (var table in GetTablesToShift())
                table.ExistingAutoFilter?.OnSorted(sortedArea);
        }

        /// <summary>
        /// Get the tables that move with their cells. A removed table is one of them, because it can come back to the sheet.
        /// </summary>
        internal List<XLTable> GetTablesToShift()
        {
            return Tables.GetAllTables().Where(table => table.RangeAddress.IsValid).ToList();
        }

        private List<ISheetListener> GetSheetListeners()
        {
            var sheetListeners = new List<ISheetListener>
            {
                Workbook.CalcEngine,
                Hyperlinks,
                Workbook.DefinedNamesInternal,
                Workbook.PivotCachesInternal,
                Workbook.DrawingReferences,
                PivotTables,
            };
            foreach (var unsupportedSheet in Workbook.UnsupportedSheets)
                sheetListeners.Add(unsupportedSheet.DefinedNames);

            foreach (var worksheet in Workbook.WorksheetsInternal)
                sheetListeners.Add(worksheet.DefinedNames);

            // A hidden totals row can contain formulas for any worksheet.
            foreach (var worksheet in Workbook.WorksheetsInternal)
                sheetListeners.Add(worksheet.Tables);

            // Their formulas can refer to any worksheet, notify about all changes
            foreach (var worksheet in Workbook.WorksheetsInternal)
            {
                sheetListeners.Add(worksheet.DataValidations);
                sheetListeners.AddRange(worksheet.SparklineGroupsInternal);
                sheetListeners.Add(worksheet.ConditionalFormats);
                sheetListeners.Add(worksheet.ExtensionRules);
            }

            return sheetListeners;
        }

        private void ShiftPageBreaksRows(XLRange range, int rowsShifted)
        {
            // A shift of some cells of a row doesn't move the row.
            if (range.IsEntireRow())
                ShiftPageBreaks(PageSetup.RowBreaks, range.RangeAddress.FirstAddress.RowNumber, rowsShifted, XLHelper.MaxRowNumber);
        }

        private List<XLTable> GetTablesWithTotalsRowIn(Area area)
        {
            return Enumerable.Where<XLTable>(Tables, table => table.ShowTotalsRow && table.RangeAddress.IsValid && area.Covers(table.Area.SliceFromBottom(1))).ToList();
        }

        /// <summary>
        /// Remove the filter, the tables, the print areas and the merged ranges that lose all cells.
        /// </summary>
        /// <param name="lostArea">The deleted cells, or the cells that an insert moves out of the sheet.</param>
        /// <param name="rows">Does the change shift rows?</param>
        /// <param name="isFixed">Does the change keep a range with this area?</param>
        private void RemovePartsWithoutCells(Area lostArea, Boolean rows, Func<Area, Boolean>? isFixed = null)
        {
            var deletedFilterRows = new List<Area>();
            if (AutoFilter.Range is { } filterRange && IsLost(filterRange))
            {
                AddFilteredRows(deletedFilterRows, AutoFilter);
                AutoFilter.Remove();
                AutoFilter.Range = null;
            }

            foreach (var table in Enumerable.Where<XLTable>(Tables, IsLost).ToList())
            {
                AddFilteredRows(deletedFilterRows, table);
                table.ExistingAutoFilter?.Remove();
                Tables.Remove(table.Name);
            }

            // A shift of rows can move another filter to these rows, so it shows the rows after the shift.
            if (deletedFilterRows.Count > 0 && !rows)
            {
                // Don't create a row. Its cells would get the format of the columns before the columns move.
                var otherFilteredRows = GetFilteredRows();
                foreach (var (rowNumber, row) in Internals.RowsCollection)
                {
                    if (IsInRows(deletedFilterRows, rowNumber) && !IsInRows(otherFilteredRows, rowNumber))
                        row.Unhide();
                }
            }

            ((XLPrintAreas)PageSetup.PrintAreas).RemoveAll(IsLost);

            var mergedRanges = Internals.MergedRanges.GetIntersectedRanges(XLRangeAddress.FromSheetRange(this, lostArea));
            foreach (var mergedRange in mergedRanges.Where(IsLost).ToList())
                Internals.MergedRanges.Remove(mergedRange);

            bool IsLost(IXLRangeBase range)
            {
                if (!range.RangeAddress.IsValid)
                    return false;

                var area = Excel.Area.FromRangeAddress(range.RangeAddress);
                return lostArea.Contains(area.FirstPoint) && lostArea.Contains(area.LastPoint) && isFixed?.Invoke(area) != true;
            }
        }

        /// <summary>
        /// Throw if the new rows or columns of an insert do not fit in the sheet. Call it before the first change.
        /// </summary>
        /// <param name="firstNew">The first new row or column.</param>
        /// <param name="count">The number of inserted rows or columns.</param>
        /// <param name="rows">Does the insert add rows?</param>
        internal static void ThrowIfInsertDoesNotFit(Int32 firstNew, Int32 count, Boolean rows)
        {
            var maxCount = (rows ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber) - firstNew + 1;
            if (count > 0 && count <= maxCount)
                return;

            var lines = rows ? "rows" : "columns";
            throw new ArgumentOutOfRangeException(
                rows ? "numberOfRows" : "numberOfColumns",
                maxCount > 0
                    ? $"The number of {lines} to insert must be positive and no more than {maxCount}."
                    : $"The sheet has no space for new {lines} after its last {(rows ? "row" : "column")}.");
        }

        /// <summary>
        /// Get the cells that an insert moves out of the sheet.
        /// </summary>
        /// <param name="area">The insert moves this area.</param>
        /// <param name="count">The number of inserted rows or columns.</param>
        /// <param name="rows">Does the insert add rows?</param>
        internal static Area GetLostArea(Area area, Int32 count, Boolean rows)
        {
            var firstLostRow = rows ? Math.Max(area.TopRow, XLHelper.MaxRowNumber - count + 1) : area.TopRow;
            var firstLostColumn = rows ? area.LeftColumn : Math.Max(area.LeftColumn, XLHelper.MaxColumnNumber - count + 1);
            return new Area(
                firstLostRow,
                firstLostColumn,
                rows ? XLHelper.MaxRowNumber : area.BottomRow,
                rows ? area.RightColumn : XLHelper.MaxColumnNumber);
        }

        /// <summary>
        /// Remove the parts of the sheet that an insert moves out of the sheet. Find the markers of pictures that lose
        /// their cell. Call it before the ranges move.
        /// </summary>
        /// <param name="area">The insert moves this area.</param>
        /// <param name="lostArea">The cells that the insert moves out of the sheet.</param>
        /// <param name="rows">Does the insert add rows?</param>
        /// <returns>Each marker with its cell. The offset is the new offset of the marker.</returns>
        private List<(XLMarker Marker, Point Cell, System.Drawing.Point Offset)> BeforeInsertOfRange(Area area, Area lostArea, Boolean rows)
        {
            RemovePartsWithoutCells(lostArea, rows, IsFixed);

            // A merged range has more than one cell.
            var mergedRanges = Internals.MergedRanges.GetIntersectedRanges(XLRangeAddress.FromSheetRange(this, lostArea));
            foreach (var mergedRange in mergedRanges.Where(KeepsOneCell).ToList())
                Internals.MergedRanges.Remove(mergedRange);

            return GetLostMarkers(lostArea, rows);

            // An insert of rows does not move a range of full columns. An insert of columns does not move a range of full rows.
            bool IsFixed(Area rangeArea) => rows ? rangeArea.HasFullColumnHeight : rangeArea.HasFullRowWidth;

            bool KeepsOneCell(IXLRange mergedRange)
            {
                // An insert after the first cell makes the merged range larger.
                var mergedArea = Excel.Area.FromRangeAddress(mergedRange.RangeAddress);
                if (IsFixed(mergedArea))
                    return false;

                return rows
                    ? mergedArea.Width == 1 && area.TopRow <= mergedArea.TopRow && mergedArea.TopRow == lostArea.TopRow - 1
                    : mergedArea.Height == 1 && area.LeftColumn <= mergedArea.LeftColumn && mergedArea.LeftColumn == lostArea.LeftColumn - 1;
            }
        }

        /// <summary>
        /// Remove the parts of the sheet that lose all cells. Find the markers of pictures that lose their cell.
        /// </summary>
        /// <returns>Each marker with its cell. The offset is the new offset of the marker.</returns>
        private List<(XLMarker Marker, Point Cell, System.Drawing.Point Offset)> BeforeDeleteOfRange(Area deletedArea, Boolean rows)
        {
            RemovePartsWithoutCells(deletedArea, rows);
            return GetLostMarkers(deletedArea, rows);
        }

        private List<(XLMarker Marker, Point Cell, System.Drawing.Point Offset)> GetLostMarkers(Area lostArea, Boolean rows)
        {
            var markers = new List<(XLMarker, Point, System.Drawing.Point)>();
            foreach (var picture in Pictures.Cast<XLPicture>())
            {
                foreach (var marker in picture.Markers.Values.OfType<XLMarker>())
                {
                    var cell = new Point(marker.RowNumber, marker.ColumnNumber);
                    if (!lostArea.Contains(cell))
                        continue;

                    // The offset of a free-floating picture is the position in the sheet.
                    var offset = marker.Offset;
                    if (picture.Placement != XLPicturePlacement.FreeFloating)
                        offset = rows ? offset with { Y = 0 } : offset with { X = 0 };

                    markers.Add((marker, cell, offset));
                }
            }

            return markers;
        }

        /// <summary>
        /// Move the markers that lost their cell to another row or column.
        /// </summary>
        /// <param name="line">The number of the new row or column. After a delete, it is the line that replaces the deleted
        /// lines. After an insert, it is the last line of the sheet.</param>
        /// <param name="rows">Is the line a row?</param>
        /// <param name="markers">The markers with their old cells.</param>
        private void MoveMarkers(Int32 line, Boolean rows, List<(XLMarker Marker, Point Cell, System.Drawing.Point Offset)> markers)
        {
            foreach (var (marker, cell, offset) in markers)
                marker.MoveTo(rows ? Cell(line, cell.Column) : Cell(cell.Row, line), offset);
        }

        /// <summary>
        /// Move the end marker of each picture to the start marker if an insert puts the end before the start.
        /// </summary>
        /// <param name="rows">Does the insert add rows?</param>
        private void KeepOrderOfMarkers(Boolean rows)
        {
            foreach (var picture in Pictures.Cast<XLPicture>().Where(picture => picture.Placement == XLPicturePlacement.MoveAndSize))
            {
                if (picture.Markers[XLMarkerPosition.TopLeft] is not { } start || picture.Markers[XLMarkerPosition.BottomRight] is not { } end)
                    continue;

                if (rows && (end.RowNumber, end.Offset.Y).CompareTo((start.RowNumber, start.Offset.Y)) < 0)
                    end.MoveTo(Cell(start.RowNumber, end.ColumnNumber), end.Offset with { Y = start.Offset.Y });
                else if (!rows && (end.ColumnNumber, end.Offset.X).CompareTo((start.ColumnNumber, start.Offset.X)) < 0)
                    end.MoveTo(Cell(end.RowNumber, start.ColumnNumber), end.Offset with { X = start.Offset.X });
            }
        }

        /// <summary>
        /// Get the ranges in the order of the shift. No range gets the address of a range that moves after it.
        /// </summary>
        /// <param name="isDelete">Do the ranges move to the first row or column?</param>
        /// <param name="first">The first row or column of a range.</param>
        /// <param name="last">The last row or column of a range.</param>
        private List<XLRangeBase> GetRangesToShift(Boolean isDelete, Func<XLRangeAddress, Int32> first, Func<XLRangeAddress, Int32> last)
        {
            var sign = isDelete ? 1 : -1;
            return _rangeRepository
                .Concat(_rangesWithoutEntry.Select(pair => pair.Key))
                .Where(range => range.RangeAddress.IsValid)
                .OrderBy(range => first(range.RangeAddress) * sign)
                .ThenBy(range => last(range.RangeAddress) * sign)
                .ToList();
        }

        /// <summary>
        /// Get the data rows of each filter with a condition. Only these rows can be hidden by a filter.
        /// </summary>
        /// <param name="except">A filter that is not part of the result.</param>
        private List<Area> GetFilteredRows(XLAutoFilter? except = null)
        {
            var filteredRows = new List<Area>();
            if (AutoFilter != except)
                AddFilteredRows(filteredRows, AutoFilter);

            foreach (var table in Tables.Cast<XLTable>())
            {
                if (except is null || table.ExistingAutoFilter != except)
                    AddFilteredRows(filteredRows, table);
            }

            return filteredRows;
        }

        private static void AddFilteredRows(List<Area> filteredRows, XLAutoFilter filter)
        {
            if (filter is { HasCondition: true, Range.RangeAddress.IsValid: true })
                AddDataRows(filteredRows, Excel.Area.FromRangeAddress(filter.Range.RangeAddress), 1, 0);
        }

        private static void AddFilteredRows(List<Area> filteredRows, XLTable table)
        {
            if (table.CanHaveFilteredRows && table.RangeAddress.IsValid)
                AddDataRows(filteredRows, table.Area, table.ShowHeaderRow ? 1 : 0, table.ShowTotalsRow ? 1 : 0);
        }

        private static void AddDataRows(List<Area> filteredRows, Area filterArea, int headerRows, int totalsRows)
        {
            var firstRow = filterArea.TopRow + headerRows;
            var lastRow = filterArea.BottomRow - totalsRows;
            if (firstRow <= lastRow)
                filteredRows.Add(new Area(firstRow, filterArea.LeftColumn, lastRow, filterArea.RightColumn));
        }

        private static bool IsInRows(List<Area> areas, int rowNumber)
        {
            return areas.Exists(area => area.TopRow <= rowNumber && rowNumber <= area.BottomRow);
        }

        /// <summary>
        /// Does a filter with a condition have this row, but no filter has the next row?
        /// </summary>
        internal bool IsLastFilteredRow(int rowNumber)
        {
            var filteredRows = GetFilteredRows();
            return IsInRows(filteredRows, rowNumber) && !IsInRows(filteredRows, rowNumber + 1);
        }

        /// <summary>
        /// Start a change that inserts and deletes cells. A filter can leave a row in one step and get it again in the next
        /// step. Thus the change compares the rows of the filters only before the first step and after the last step.
        /// </summary>
        /// <returns>An object that ends the change when you dispose it, or <c>null</c> inside another change of the sheet.</returns>
        internal IDisposable? BeginFilterChange()
        {
            return BeginFilterChange([this]);
        }

        /// <summary>
        /// Start a change that deletes parts one by one. The result is the same as for one delete of all parts.
        /// </summary>
        /// <param name="parts">The deleted parts. They can be in more than one sheet.</param>
        /// <returns>An object that ends the change when you dispose it, or <c>null</c> inside another change of the sheets.</returns>
        internal static IDisposable? BeginFilterChange(IEnumerable<XLRangeBase> parts)
        {
            var changes = parts.Select(static part => part.Worksheet).Distinct()
                .Where(static sheet => !sheet._isFilterChange)
                .Select(static sheet => (sheet, sheet.GetHiddenFilteredRows()))
                .ToList();
            if (changes.Count == 0)
                return null;

            changes.ForEach(static change => change.sheet._isFilterChange = true);
            return new FilterChange(changes);
        }

        /// <summary>
        /// Get the hidden rows of all filters. A step of a change can move the rows, so their objects are safer than their numbers.
        /// </summary>
        private List<XLRow> GetHiddenFilteredRows()
        {
            var filteredRows = GetFilteredRows();
            return filteredRows.Count == 0
                ? []
                : Internals.RowsCollection.Values.Where(row => row.IsHidden && IsInRows(filteredRows, row.RowNumber())).ToList();
        }

        /// <summary>
        /// Show the rows that were hidden in a filter, if they are no longer below the header row of a filter.
        /// </summary>
        /// <param name="oldRows">The hidden rows of the filters before the change. The change can delete some of them.</param>
        private void ShowRowsOutsideOfFilters(List<XLRow> oldRows)
        {
            if (oldRows.Count == 0)
                return;

            var filteredRows = GetFilteredRows();
            var isRowShown = false;
            foreach (var row in oldRows)
            {
                var rowNumber = row.RowNumber();
                var isDeleted = !Internals.RowsCollection.TryGetValue(rowNumber, out var currentRow) || currentRow != row;
                if (isDeleted || !row.IsHidden || IsInRows(filteredRows, rowNumber))
                    continue;

                row.Unhide();
                isRowShown = true;
            }

            if (isRowShown)
                Workbook.CalcEngine.OnFilterChanged();
        }

        private sealed class FilterChange(List<(XLWorksheet Sheet, List<XLRow> OldRows)> changes) : IDisposable
        {
            public void Dispose()
            {
                foreach (var (sheet, oldRows) in changes)
                {
                    sheet._isFilterChange = false;
                    sheet.ShowRowsOutsideOfFilters(oldRows);
                }
            }
        }

        /// <summary>
        /// Show the hidden rows that are no longer below the header row of a filter. Else no filter can show them.
        /// </summary>
        /// <param name="oldFilteredRows">The rows of the filters before the shift.</param>
        /// <param name="deletedRows">The deleted rows, or <c>null</c> when only cells move and the rows stay.</param>
        private void ShowRowsOutsideOfFilters(List<Area> oldFilteredRows, Area? deletedRows)
        {
            if (oldFilteredRows.Count == 0)
                return;

            var filteredRows = GetFilteredRows();
            var isRowShown = false;
            foreach (var (oldRowNumber, row) in Internals.RowsCollection)
            {
                if (!row.IsHidden || !IsInRows(oldFilteredRows, oldRowNumber))
                    continue;

                // The caller moves the rows after the cells.
                var rowNumber = oldRowNumber;
                if (deletedRows is { } deleted && oldRowNumber >= deleted.TopRow)
                {
                    if (oldRowNumber <= deleted.BottomRow)
                        continue;

                    rowNumber -= deleted.Height;
                }

                if (!IsInRows(filteredRows, rowNumber))
                {
                    row.Unhide();
                    isRowShown = true;
                }
            }

            // A change with several steps can calculate a formula before the last step.
            if (isRowShown)
                Workbook.CalcEngine.OnFilterChanged();
        }

        /// <param name="range">The deleted cells. For an insert, the range gives only the first new row and the columns.</param>
        /// <param name="rowsShifted">The number of inserted rows. It is negative for deleted rows.</param>
        /// <param name="areRowsMoved">Does the caller also move the rows with their properties?</param>
        public void NotifyRangeShiftedRows(XLRange range, Int32 rowsShifted, Boolean areRowsMoved)
        {
            // This can add a range to the repository, so do it before the read of the repository.
            var area = Excel.Area.FromRangeAddress(range.RangeAddress);
            var isDelete = rowsShifted < 0;

            // An insert of sheet rows moves the hidden rows with the filter.
            var filteredRows = _isFilterChange || (!isDelete && areRowsMoved) ? [] : GetFilteredRows();
            var lostArea = isDelete ? area : GetLostArea(area, rowsShifted, rows: true);
            var markers = isDelete ? BeforeDeleteOfRange(area, rows: true) : BeforeInsertOfRange(area, lostArea, rows: true);
            var tablesWithoutTotalsRow = GetTablesWithTotalsRowIn(lostArea);
            var shift = new XLCellShift(this, area, !isDelete, IsRowShift: true);
            var changedTables = GetTablesWithChangedCells(shift);

            // Without its header row, a table gets the names from the next row.
            var tablesWithNewHeaderRow = isDelete
                ? Tables.Where<XLTable>(table => table.IsMovedBy(shift) && table.IsHeaderRowIn(area)).ToList()
                : [];
            var rangesToShift = GetRangesToShift(isDelete, address => address.FirstAddress.RowNumber, address => address.LastAddress.RowNumber);

            // The range also moves, so the shift needs a range that keeps the address.
            var shiftedRange = _rangeFactory.CreateRange(range.RangeAddress);
            WorksheetRangeShiftedRows(shiftedRange, rowsShifted);

            foreach (var storedRange in rangesToShift)
            {
                // An entire column changes only if the delete removes all its rows.
                if (!storedRange.IsEntireColumn() || (isDelete && area.HasFullColumnHeight))
                    storedRange.WorksheetRangeShiftedRows(shiftedRange, rowsShifted);
            }

            foreach (var table in tablesWithoutTotalsRow)
                table.OnLostTotalsRow();

            foreach (var table in changedTables)
                table.ReadFieldsAfterChange(shift.MovedArea);

            foreach (var table in tablesWithNewHeaderRow)
                table.ReadFieldNamesWithoutCellChange();

            MoveMarkers(isDelete ? area.TopRow : XLHelper.MaxRowNumber, rows: true, markers);
            if (!isDelete)
                KeepOrderOfMarkers(rows: true);

            ShowRowsOutsideOfFilters(filteredRows, areRowsMoved ? area : null);
        }

        public void NotifyRangeShiftedColumns(XLRange range, Int32 columnsShifted)
        {
            // This can add a range to the repository, so do it before the read of the repository.
            var area = Excel.Area.FromRangeAddress(range.RangeAddress);
            var isDelete = columnsShifted < 0;

            // A delete can remove the last condition of a filter.
            var filteredRows = _isFilterChange || !isDelete ? [] : GetFilteredRows();
            var markers = isDelete ? BeforeDeleteOfRange(area, rows: false) : BeforeInsertOfRange(area, GetLostArea(area, columnsShifted, rows: false), rows: false);
            var rangesToShift = GetRangesToShift(isDelete, address => address.FirstAddress.ColumnNumber, address => address.LastAddress.ColumnNumber);

            // The range also moves, so the shift needs a range that keeps the address.
            var shiftedRange = _rangeFactory.CreateRange(range.RangeAddress);
            WorksheetRangeShiftedColumns(shiftedRange, columnsShifted);

            foreach (var storedRange in rangesToShift)
            {
                // An entire row changes only if the delete removes all its columns.
                if (!storedRange.IsEntireRow() || (isDelete && area.HasFullRowWidth))
                    storedRange.WorksheetRangeShiftedColumns(shiftedRange, columnsShifted);
            }

            MoveMarkers(isDelete ? area.LeftColumn : XLHelper.MaxColumnNumber, rows: false, markers);
            if (!isDelete)
                KeepOrderOfMarkers(rows: false);

            foreach (var table in Tables)
                table.RenameRemovedFields();

            ShowRowsOutsideOfFilters(filteredRows, null);
        }

        /// <summary>
        /// Delete all cells of the sheet and the parts of the sheet that use them. The formulas of other sheets and the
        /// defined names keep their references to this sheet.
        /// </summary>
        /// <param name="rows">Does the caller delete all rows? If not, it deletes all columns.</param>
        internal void DeleteAllCells(Boolean rows)
        {
            Internals.CellsCollection.Clear();
            Internals.MergedRanges.RemoveAll();
            SparklineGroupsInternal.RemoveAll();

            var markers = BeforeDeleteOfRange(Excel.Area.Full, rows);
            var allCells = _rangeFactory.CreateRange(XLRangeAddress.FromSheetRange(this, Excel.Area.Full));
            if (rows)
            {
                ShiftPageBreaksRows(allCells, -XLHelper.MaxRowNumber);
                ShiftRowNumbers(allCells, -XLHelper.MaxRowNumber);
            }
            else
            {
                ShiftPageBreaksColumns(allCells, -XLHelper.MaxColumnNumber);
                ShiftColumnNumbers(allCells, -XLHelper.MaxColumnNumber);
            }

            Workbook.CalcEngine.OnClearedSheet(this);
            ((ISheetListener)Hyperlinks).OnDeleteAreaAndShiftUp(this, Excel.Area.Full);

            // A shift does not remove the rules of full rows and full columns.
            DataValidations.Delete(Excel.Area.Full);
            ConditionalFormats.RemoveAll();
            ExtensionRules.RemoveAll();

            var otherDateRanges = Workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, IXLSparklineGroup>(sheet => sheet.SparklineGroupsInternal)
                .Where(group => ReferenceEquals(group.DateRange?.Worksheet, this) && group.DateRange.RangeAddress.IsValid)
                .Select(group => (Group: group, Address: (XLRangeAddress)group.DateRange!.RangeAddress))
                .ToList();
            var ranges = GetRangesToShift(isDelete: true, address => address.FirstAddress.RowNumber, address => address.LastAddress.RowNumber);
            foreach (var range in ranges)
                range.WorksheetRangeShiftedRows(allCells, -XLHelper.MaxRowNumber);

            MoveMarkers(1, rows, markers);

            // The sparklines of other sheets keep the reference to their dates, as the formulas do.
            foreach (var (group, address) in otherDateRanges)
                group.DateRange = Range(address);
        }

        internal XLRow Row(Int32 rowNumber, Boolean pingCells)
        {
            if (rowNumber <= 0 || rowNumber > XLHelper.MaxRowNumber)
                throw new ArgumentOutOfRangeException(nameof(rowNumber), $"Row number must be between 1 and {XLHelper.MaxRowNumber}");

            if (Internals.RowsCollection.TryGetValue(rowNumber, out var row))
                return row;
            else
            {
                if (pingCells)
                {
                    // This is a new row so we're going to reference all
                    // cells in columns of this row to preserve their formatting
                    Internals.ColumnsCollection.Keys.ForEach(c => Cell(rowNumber, c).PingStyle());
                }

                row = RangeFactory.CreateRow(rowNumber);
                Internals.RowsCollection.Add(rowNumber, row);
            }

            return row;
        }

        public IXLTable Table(XLRange range, Boolean addToTables, Boolean setAutofilter = true)
        {
            return Table(range, TableNameGenerator.GetNewTableName(Workbook), addToTables, setAutofilter);
        }

        public IXLTable Table(XLRange range, String name, Boolean addToTables, Boolean setAutofilter = true)
        {
            CheckRangeNotOverlappingOtherEntities(range);

            // The load does not use this method, so a file with such a table still loads. Check the name before the insert of a data row.
            ThrowIfTableNameCannotBeUsed(name, addToTables);
            if (addToTables)
                ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(this, ClosedXML.Excel.Area.FromRangeAddress(range.RangeAddress));

            return Table(range, name, addToTables, setAutofilter, checkExcelNameRules: true);
        }

        /// <summary>
        /// Throw when a new table can't have the name.
        /// </summary>
        /// <param name="name">The name of the new table.</param>
        /// <param name="addToTables">
        /// Is the new table a table of the sheet? If not, a table on a different sheet can have the same name.
        /// </param>
        private void ThrowIfTableNameCannotBeUsed(String name, Boolean addToTables)
        {
            XLTable.ThrowIfNameIsNotValid(Workbook, name, nameof(name));
            XLTable.ThrowIfNameIsUsed(addToTables ? Workbook.WorksheetsInternal : [this], name, nameof(name));
        }

        /// <param name="range">The range of the table.</param>
        /// <param name="name">The name of the table.</param>
        /// <param name="addToTables">Is the table a table of the sheet?</param>
        /// <param name="setAutofilter">Does the table show its autofilter?</param>
        /// <param name="checkExcelNameRules">Throw if the name breaks a rule of Excel?</param>
        /// <param name="hasHeaderRow">Is the first row of the range the header row?</param>
        /// <param name="hasOwnFields">
        /// Does the caller set the fields from a file or from the source of a copy? The table then keeps the range and does not
        /// read its cells.
        /// </param>
        internal IXLTable Table(XLRange range, String name, Boolean addToTables, Boolean setAutofilter, Boolean checkExcelNameRules, Boolean hasHeaderRow = true, Boolean hasOwnFields = false)
        {
            // The other callers already checked all cells. A file can have tables whose blank cells overlap, so the load permits them.
            CheckRangeNotOverlappingOtherEntities(range, onlyCellsWithContent: true);
            XLRangeAddress rangeAddress;

            // A table with a header row needs a data row. The only row of a table without a header row is a data row. A copy
            // has the area of its source, which has only the header row after the delete of all data rows. The insert of a
            // row would move the cells below the copy.
            if (range.RowCount() == 1 && hasHeaderRow && !hasOwnFields)
            {
                rangeAddress = new XLRangeAddress(range.FirstCell().Address, range.LastCell().CellBelow().Address);
                ThrowIfDataRowCannotBeInserted(ClosedXML.Excel.Area.FromRangeAddress(range.RangeAddress));
                range.InsertRowsBelow(1);
            }
            else
                rangeAddress = range.RangeAddress;

            var rangeKey = new XLRangeKey(XLRangeType.Table, rangeAddress);
            var table = (XLTable)_rangeRepository.GetOrCreate(ref rangeKey);

            // Set the field before the table goes to the collection, because the collection writes the names of blank header cells.
            if (addToTables && !Tables.Contains(table))
                table.InitializeHeaderRow(hasHeaderRow);

            if (table.NameOrNull != name)
                table.SetName(name, checkExcelNameRules);

            if (!addToTables)
                Tables.AddUnlisted(table);

            if (addToTables && !Tables.Contains(table))
            {
                // A header is a text. The table blocks the spill of the formula, so its value would become an error. The
                // load doesn't check the name rules. It keeps the formula, because the first row can be a data row.
                if (checkExcelNameRules)
                {
                    foreach (var cell in range.FirstRow().Cells().Cast<XLCell>().Where(x => x.HasDynamicFormula))
                        cell.SetContent(cell.Value, setTableHeader: false, checkMergedRanges: false);
                }

                Tables.Add(table, readCells: !hasOwnFields);

                // A formula can use a name before the first read of the fields. A write of the header cell then needs the old
                // name. The other callers add the fields with their names after this method.
                if (!hasOwnFields)
                    table.ReadFieldNamesWithoutCellChange();
            }

            if (setAutofilter && !table.ShowAutoFilter)
                table.InitializeAutoFilter();

            return table;
        }

        /// <summary>
        /// Put the table in the repository. A table that comes back to the sheet after its removal is not there.
        /// </summary>
        internal void RememberTable(XLTable table)
        {
            var key = new XLRangeKey(XLRangeType.Table, table.RangeAddress);
            if (_rangeRepository.ContainsKey(ref key, out var storedTable) && ReferenceEquals(storedTable, table))
                return;

            // A range that has an entry and is also here would move two times.
            _rangesWithoutEntry.Remove(table);

            // The other table still moves with its cells.
            if (storedTable is not null)
                _rangesWithoutEntry.AddOrUpdate(storedTable, null);

            _rangeRepository.Remove(ref key);
            _rangeRepository.Store(ref key, table);
        }

        /// <inheritdoc cref="CheckRangeNotOverlappingTables"/>
        internal void CheckRangeNotOverlappingOtherEntities(XLRange range, bool onlyCellsWithContent = false, XLTable? resizedTable = null)
        {
            CheckRangeNotOverlappingTables(range, onlyCellsWithContent, resizedTable);

            // Check that the range doesn't overlap with any filters
            if (AutoFilter.IsEnabled && this.AutoFilter.Range?.Intersects(range) == true)
                throw new InvalidOperationException($"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} overlaps with the worksheet's autofilter.");
        }

        /// <param name="range">The range of the new table or filter.</param>
        /// <param name="onlyCellsWithContent">Ignore the blank cells after the last cell with content of a table.</param>
        /// <param name="resizedTable">The table that gets the range. The range can overlap its old range.</param>
        internal void CheckRangeNotOverlappingTables(IXLRangeBase range, bool onlyCellsWithContent = false, XLTable? resizedTable = null)
        {
            var firstOverlappingTable = Tables.FirstOrDefault<XLTable>(t => t != resizedTable && t.RangeAddress.IsValid && (onlyCellsWithContent ? t.RangeUsed() : t)?.Intersects(range) == true);
            if (firstOverlappingTable != null)
                throw new InvalidOperationException($"The range {range.RangeAddress.ToStringRelative(includeSheet: true)} is already part of table '{firstOverlappingTable.Name}'");
        }

        private IXLRange GetRangeForSort()
        {
            var range = RangeUsed() ?? throw new InvalidOperationException("The worksheet has no used cells to sort.");
            SortColumns.ForEach(e => range.SortColumns.Add(e.ElementNumber, e.SortOrder, e.IgnoreBlanks, e.MatchCase));
            SortRows.ForEach(e => range.SortRows.Add(e.ElementNumber, e.SortOrder, e.IgnoreBlanks, e.MatchCase));
            return range;
        }

        public XLPivotTable PivotTable(String name)
        {
            return (XLPivotTable)PivotTables.PivotTable(name);
        }

        public override IXLCells Cells()
        {
            return Cells(true, XLCellsUsedOptions.All);
        }

        public override XLCells Cells(Boolean usedCellsOnly)
        {
            if (usedCellsOnly)
                return Cells(true, XLCellsUsedOptions.AllContents);

            var firstCell = FirstCellUsed(XLCellsUsedOptions.All);
            var lastCell = LastCellUsed(XLCellsUsedOptions.All);

            // A worksheet without used cells has no cells between the first and the last used cell.
            if (firstCell is null || lastCell is null)
                return Cells(true, XLCellsUsedOptions.All);

            return Range(firstCell, lastCell).Cells(false, XLCellsUsedOptions.All);
        }

        public override XLCell? Cell(String cellAddressInRange)
        {
            var cell = base.Cell(cellAddressInRange);
            if (cell is not null)
                return cell;

            if (Workbook.DefinedNames.TryGetValue(cellAddressInRange, out var definedName))
            {
                if (!definedName.Ranges.Any())
                    return null;

                return definedName.Ranges.First().FirstCell().CastTo<XLCell>();
            }

            return null;
        }

        public override XLRange? Range(String rangeAddressStr)
        {
            if (XLHelper.IsValidRangeAddress(rangeAddressStr))
                return Range(new XLRangeAddress(Worksheet, rangeAddressStr));

            if (rangeAddressStr.Contains("["))
                return Table(rangeAddressStr.Substring(0, rangeAddressStr.IndexOf("["))) as XLRange;

            if (DefinedNames.TryGetValue(rangeAddressStr, out var sheetDefinedName))
                return sheetDefinedName.Ranges.First().CastTo<XLRange>();

            if (Workbook.DefinedNamesInternal.TryGetValue(rangeAddressStr, out var workbookDefinedName))
            {
                if (!workbookDefinedName.Ranges.Any())
                    return null;

                return workbookDefinedName.Ranges.First().CastTo<XLRange>();
            }

            return null;
        }

        public IXLRanges MergedRanges { get { return Internals.MergedRanges; } }

        IXLConditionalFormats IXLWorksheet.ConditionalFormats => ConditionalFormats;

        internal XLConditionalFormats ConditionalFormats { get; }

        /// <summary>
        /// The conditional formats that the file has only in the extension list of the sheet.
        /// </summary>
        internal XLExtensionRules ExtensionRules { get; }

        public IXLSparklineGroups SparklineGroups => SparklineGroupsInternal;

        public IXLRanges SelectedRanges
        {
            get
            {
                _selectedRanges.RemoveAll(r => !r.RangeAddress.IsValid);
                return _selectedRanges;
            }
        }

        IXLCell? IXLWorksheet.ActiveCell
        {
            get => ActiveCell is not null ? new XLCell(this, ActiveCell.Value) : null;
            set => ActiveCell = value is not null ? Point.FromAddress(value.Address) : null;
        }

        /// <summary>
        /// Address of active cell/cursor in the worksheet.
        /// </summary>
        internal Point? ActiveCell { get; set; }

        private XLCalcEngine CalcEngine => Workbook.CalcEngine;

        private string GetFileFormula(string expression) => FormulaTransformation.AddTableBrackets(FormulaTransformation.FixLocalNames(expression), Workbook, this);

        public XLCellValue Evaluate(String expression, string? formulaAddress = null)
        {
            IXLAddress? address = formulaAddress is not null ? XLAddress.Create(formulaAddress) : null;
            return CalcEngine.EvaluateFormula(GetFileFormula(expression), Workbook, this, address, true).ToCellValue();
        }

        public XLFormulaResult EvaluateFormula(String expression, string? formulaAddress = null)
        {
            IXLAddress? address = formulaAddress is not null ? XLAddress.Create(formulaAddress) : null;
            var result = CalcEngine.EvaluateFormulaWithoutIntersection(GetFileFormula(expression), this, address);
            return XLFormulaResult.From(result, this);
        }

        public void RecalculateAllFormulas()
        {
            Internals.CellsCollection.FormulaSlice.MarkDirty(Excel.Area.Full);
            Workbook.CalcEngine.Recalculate(Workbook, Name);
        }

        public String Author { get; set; }

        public override string ToString()
        {
            return this.Name;
        }

        IXLPictures IXLWorksheet.Pictures => Pictures;

        public Boolean IsPasswordProtected => Protection.IsPasswordProtected;

        public bool IsProtected => Protection.IsProtected;

        internal XLPictures Pictures { get; }

        public IXLPicture Picture(string pictureName)
        {
            return Pictures.Picture(pictureName);
        }

        public IXLPicture AddPicture(Stream stream)
        {
            return Pictures.Add(stream);
        }

        public IXLPicture AddPicture(Stream stream, string name)
        {
            return Pictures.Add(stream, name);
        }

        public IXLPicture AddPicture(Stream stream, XLPictureFormat format)
        {
            return Pictures.Add(stream, format);
        }

        public IXLPicture AddPicture(Stream stream, XLPictureFormat format, string name)
        {
            return Pictures.Add(stream, format, name);
        }

        public IXLPicture AddPicture(string imageFile)
        {
            return Pictures.Add(imageFile);
        }

        public IXLPicture AddPicture(string imageFile, string name)
        {
            return Pictures.Add(imageFile, name);
        }

        public override Boolean IsEntireRow()
        {
            return true;
        }

        public override Boolean IsEntireColumn()
        {
            return true;
        }

        internal IXLTable InsertTable(Point origin, IInsertDataReader reader, String? tableName, Boolean createTable, Boolean addHeadings, Boolean transpose)
        {
            // An insert can move a table out of the sheet.
            if (createTable && Tables.Any<XLTable>(t => t.RangeAddress.IsValid && t.Area.Contains(origin)))
                throw new InvalidOperationException($"This cell '{origin}' is already part of a table.");

            if (tableName is not null)
                ThrowIfTableNameCannotBeUsed(tableName, addToTables: createTable);

            var (rows, propCount) = GetInsertedRows(reader, addHeadings, transpose);
            rows = CheckInsertedTable(origin, rows, propCount, createTable);
            var range = InsertData(origin, rows, propCount);

            if (createTable)
                // Create a table and save it in the file. The checks of the area are done.
                return Table(range, tableName ?? TableNameGenerator.GetNewTableName(Workbook), addToTables: true, setAutofilter: true, checkExcelNameRules: true);
            else
                // Create a table, but keep it in memory. Saved file will contain only "raw" data and column headers
                return tableName == null ? range.AsTable() : range.AsTable(tableName);
        }

        internal XLRange InsertData(Point origin, IInsertDataReader reader, Boolean addHeadings, Boolean transpose)
        {
            var (rows, propCount) = GetInsertedRows(reader, addHeadings, transpose);
            return InsertData(origin, rows, propCount);
        }

        /// <summary>
        /// Check the area of the table of the inserted data before the insert writes a cell. The table must not overlap a
        /// different table or the filter of the sheet. A table of the file must not have cells of an array formula or a data
        /// table with more than one cell.
        /// </summary>
        /// <remarks>
        /// The source of the rows can allow only one read. The method reads the rows into a list only when a table, a filter, an
        /// array formula or a data table is below and to the right of the origin.
        /// </remarks>
        /// <returns>The rows to insert.</returns>
        private IEnumerable<IEnumerable<XLCellValue>> CheckInsertedTable(Point origin, IEnumerable<IEnumerable<XLCellValue>> rows, Int32 propCount, Boolean createTable)
        {
            var reachableArea = new ClosedXML.Excel.Area(origin, new Point(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber));
            var isAreaFree = !Tables.Any<XLTable>(table => table.RangeAddress.IsValid && table.Area.Intersects(reachableArea)) &&
                             !(AutoFilter.IsEnabled && AutoFilter.Range is { RangeAddress.IsValid: true } filterRange && ClosedXML.Excel.Area.FromRangeAddress(filterRange.RangeAddress).Intersects(reachableArea)) &&
                             !ArrayFormulaShiftCheck.HasArrayFormulaWithMoreThanOneCell(this, reachableArea);
            if (isAreaFree)
                return rows;

            // The same size as the area of InsertData. The insert pads each row to the number of properties.
            var rowList = rows.Select(static row => row.ToList()).ToList();
            var width = rowList.Aggregate(Math.Max(propCount, 1), static (max, row) => Math.Max(max, row.Count));
            var lastRow = Math.Min(origin.Row + Math.Max(rowList.Count, 1) - 1, XLHelper.MaxRowNumber);
            var lastColumn = Math.Min(origin.Column + width - 1, XLHelper.MaxColumnNumber);
            var area = new ClosedXML.Excel.Area(origin, new Point(lastRow, lastColumn));
            if (createTable)
                ArrayFormulaShiftCheck.ThrowIfTableHasArrayFormula(this, area);

            CheckRangeNotOverlappingOtherEntities(_rangeFactory.CreateRange(XLRangeAddress.FromSheetRange(this, area)));
            if (area.Height == 1 && area.BottomRow < XLHelper.MaxRowNumber)
                ThrowIfDataRowCannotBeInserted(area);

            return rowList;
        }

        /// <summary>
        /// Throw when a new table can't get a data row below its only row.
        /// </summary>
        private void ThrowIfDataRowCannotBeInserted(Area headerRow)
        {
            var newArea = new Area(headerRow.FirstPoint, new Point(headerRow.BottomRow + 1, headerRow.RightColumn));
            ArrayFormulaShiftCheck.ThrowIfInsertSplits(this, rows: true, newArea.BottomRow, 1, newArea.LeftColumn, newArea.RightColumn);
            var insert = new XLCellShift(this, newArea.SliceFromBottom(1), IsInsert: true, IsRowShift: true);
            TableOverlapCheck.ThrowIfShiftBreaksTables(this, [insert], newArea: newArea);
        }

        internal static (IEnumerable<IEnumerable<XLCellValue>> Rows, Int32 PropCount) GetInsertedRows(IInsertDataReader reader, Boolean addHeadings, Boolean transpose)
        {
            // Prepare data. Heading is basically just another row of data, so unify it.
            var rows = reader.GetRecords();

            // The count of the properties can read the first record. A transpose without headings does not use the count.
            var propCount = transpose && !addHeadings ? 0 : reader.GetPropertiesCount();
            if (addHeadings)
            {
                var headings = new XLCellValue[propCount];
                for (var i = 0; i < propCount; i++)
                    headings[i] = reader.GetPropertyName(i);

                rows = new[] { headings }.Concat(rows);
            }

            if (transpose)
            {
                // Each record is a column of the transposed data.
                var records = rows.ToList();
                return (TransposeJaggedArray(records), records.Count);
            }

            return (rows, propCount);

            // Rather memory inefficient, but the original code also materialized
            // data through Linq/required multiple enumerations.
            static List<List<XLCellValue>> TransposeJaggedArray(IEnumerable<IEnumerable<XLCellValue>> enumerable)
            {
                var destination = new List<List<XLCellValue>>();

                var sourceRow = 1;
                foreach (var row in enumerable)
                {
                    var sourceColumn = 1;
                    foreach (var sourceValue in row)
                    {
                        // The original has `sourceValue` at [sourceRow, sourceColumn]
                        var destinationRowCount = destination.Count;
                        if (sourceColumn > destinationRowCount)
                            destination.Add(new List<XLCellValue>());

                        // There can be jagged arrays and the destination can have spaces between columns.
                        var destinationRow = destination[sourceColumn - 1];
                        while (destinationRow.Count < sourceRow - 1)
                            destinationRow.Add(Blank.Value);

                        destinationRow.Add(sourceValue);
                        sourceColumn++;
                    }

                    sourceRow++;
                }

                return destination;
            }
        }

        /// <summary>
        /// Throw when the inserted values give two fields of a table the same name. The method makes a list only of the
        /// rows up to the last header row that is below and to the right of the origin.
        /// </summary>
        /// <returns>The rows to insert.</returns>
        private IEnumerable<IEnumerable<XLCellValue>> ThrowIfInsertedHeadersRepeatName(Point origin, IEnumerable<IEnumerable<XLCellValue>> rows, Int32 propCount)
        {
            var tables = Tables.Where<XLTable>(t => t.ShowHeaderRow && t.RangeAddress.IsValid && t.Area.TopRow >= origin.Row && t.Area.RightColumn >= origin.Column).ToList();
            if (tables.Count == 0)
                return rows;

            var lastHeaderRow = tables.Max(static t => t.Area.TopRow);
            var firstRows = new List<List<XLCellValue>>();
            var remainingRows = rows.GetEnumerator();
            try
            {
                while (origin.Row + firstRows.Count <= lastHeaderRow && remainingRows.MoveNext())
                    firstRows.Add(remainingRows.Current.ToList());

                foreach (var table in tables)
                {
                    var headerRow = table.Area.TopRow;
                    if (headerRow - origin.Row >= firstRows.Count)
                        continue;

                    // The insert clears the cells after the last value of a short row.
                    var values = firstRows[headerRow - origin.Row];
                    while (values.Count < propCount)
                        values.Add(Blank.Value);

                    table.ThrowIfHeaderValuesRepeatName(new Point(headerRow, origin.Column), values);
                }
            }
            catch
            {
                remainingRows.Dispose();
                throw;
            }

            return Concat(firstRows, remainingRows);

            static IEnumerable<IEnumerable<XLCellValue>> Concat(List<List<XLCellValue>> firstRows, IEnumerator<IEnumerable<XLCellValue>> remainingRows)
            {
                using (remainingRows)
                {
                    foreach (var row in firstRows)
                        yield return row;

                    while (remainingRows.MoveNext())
                        yield return remainingRows.Current;
                }
            }
        }

        internal XLRange InsertData(Point origin, IEnumerable<IEnumerable<XLCellValue>> rows, Int32 propCount)
        {
            rows = ThrowIfInsertedHeadersRepeatName(origin, rows, propCount);

            var valueSlice = Internals.CellsCollection.ValueSlice;
            var formatSlice = Internals.CellsCollection.FormatSlice;
            var formulaSlice = Internals.CellsCollection.FormulaSlice;

            // A buffer to avoid multiple enumerations of the source.
            var rowBuffer = new List<XLCellValue>();
            var maximumColumn = origin.Column;
            var rowNumber = origin.Row;
            foreach (var row in rows)
            {
                rowBuffer.AddRange(row);

                // InsertData should also clear data and if row doesn't have enough data,
                // fill in the rest. Only fill up to the props to be consistent. We can't
                // know how long any next row will be, so props are used as a source of truth
                // for which columns should be cleared.
                for (var i = rowBuffer.Count; i < propCount; ++i)
                    rowBuffer.Add(Blank.Value);

                // Each row can have different number of values, so we have to check every row.
                maximumColumn = Math.Max(origin.Column + rowBuffer.Count - 1, maximumColumn);
                if (maximumColumn > XLHelper.MaxColumnNumber || rowNumber > XLHelper.MaxRowNumber)
                    throw new ArgumentException("Data would write out of the sheet.");

                var column = origin.Column;
                for (var i = 0; i < rowBuffer.Count; ++i)
                {
                    var value = rowBuffer[i];
                    var point = new Point(rowNumber, column);
                    var modifiedStyle = GetStyleForValue(value, point);
                    if (modifiedStyle is not null)
                    {
                        if (value.IsText && value.GetText()[0] == '\'')
                            value = value.GetText().Substring(1);

                        formatSlice.Set(point, modifiedStyle);
                    }

                    // The next calculation would put the result of the formula in the cell again.
                    if (!formulaSlice.IsEmpty)
                        RemoveFormula(point);

                    valueSlice.SetCellValue(point, value);
                    column++;
                }

                rowBuffer.Clear();
                rowNumber++;
            }

            // If there is no row, rowNumber is kept at origin instead of last row + 1 .
            var lastRow = Math.Max(rowNumber - 1, origin.Row);
            var insertedArea = new Area(origin, new Point(lastRow, maximumColumn));

            // If inserted area affected a table, we must fix headings and totals, because these values
            // are duplicated. Basically the table values are the truth and cells are a reflection of the
            // truth, but here we inserted shadow first.
            foreach (var table in Tables)
                table.RefreshFieldsFromCells(insertedArea);

            // Invalidate only once, not for every cell.
            Workbook.CalcEngine.MarkDirty(Worksheet, insertedArea);

            // Return area that contains all inserted cells, no matter how jagged were data.
            return Range(
                insertedArea.FirstPoint.Row,
                insertedArea.FirstPoint.Column,
                insertedArea.LastPoint.Row,
                insertedArea.LastPoint.Column);

            void RemoveFormula(Point point)
            {
                RemoveFormulaOfRange(point);
                if (formulaSlice.Get(point) is null)
                {
                    formulaSlice.Spills.ReleaseCell(point);
                    return;
                }

                formulaSlice.Set(point, null);
                valueSlice.SetShareString(point, true);
            }
        }

        /// <summary>
        /// Remove the array formula or the data table that has the cell in its range. Such a formula writes its results
        /// to all cells of the range, so remove it from all of them. The cells keep the values of the last calculation.
        /// </summary>
        /// <param name="point">The cell.</param>
        /// <param name="replacement">The new formula of the cell. If the calculation engine can't read it, the method throws
        /// before the first change.</param>
        /// <returns>The range of the removed formula.</returns>
        internal Area? RemoveFormulaOfRange(Point point, XLCellFormula? replacement = null)
        {
            var formulaSlice = Internals.CellsCollection.FormulaSlice;
            var formula = formulaSlice.Get(point) is { Type: FormulaType.Array } arrayFormula ? arrayFormula : formulaSlice.GetDataTable(point);
            if (formula is null)
                return null;

            if (replacement is not null)
                Workbook.CalcEngine.ThrowIfNotAddable(replacement);

            var area = formula.Range;
            foreach (var formulaPoint in area)
            {
                if (!ReferenceEquals(formulaSlice.Get(formulaPoint), formula))
                    continue;

                formulaSlice.Set(formulaPoint, null);
                Internals.CellsCollection.ValueSlice.SetShareString(formulaPoint, true);
            }

            // The other cells of the range can allow a spill that they blocked before.
            Workbook.CalcEngine.MarkDirty(Worksheet, area);
            return area;
        }

        /// <summary>
        /// Get cell or null, if cell doesn't exist.
        /// </summary>
        internal XLCell? GetCell(Point point)
        {
            return Worksheet.Internals.CellsCollection.GetUsedCell(point);
        }

        public XLRange GetOrCreateRange(XLRangeAddress rangeAddress)
        {
            var rangeKey = new XLRangeKey(XLRangeType.Range, rangeAddress);
            var range = _rangeRepository.GetOrCreate(ref rangeKey);

            return (XLRange)range;
        }

        /// <summary>
        /// Get a range row from the shared repository or create a new one.
        /// </summary>
        /// <param name="address">Address of range row.</param>
        /// <returns>Range row with the specified address.</returns>
        public XLRangeRow RangeRow(XLRangeAddress address)
        {
            var rangeKey = new XLRangeKey(XLRangeType.RangeRow, address);
            var rangeRow = (XLRangeRow)_rangeRepository.GetOrCreate(ref rangeKey);
            return rangeRow;
        }

        /// <summary>
        /// Get a range column from the shared repository or create a new one.
        /// </summary>
        /// <param name="address">Address of range column.</param>
        /// <returns>Range column with the specified address.</returns>
        public XLRangeColumn RangeColumn(XLRangeAddress address)
        {
            var rangeKey = new XLRangeKey(XLRangeType.RangeColumn, address);
            var rangeColumn = (XLRangeColumn)_rangeRepository.GetOrCreate(ref rangeKey);
            return rangeColumn;
        }

        internal XLTableColumn TableColumn(XLTable table, XLRangeAddress address)
        {
            var rangeKey = new XLRangeKey(XLRangeType.TableColumn, address);
            var tableColumn = (XLTableColumn)_rangeRepository.GetOrCreate(ref rangeKey);
            tableColumn.Table = table;
            return tableColumn;
        }

        protected override void OnRangeAddressChanged(XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
        }

        /// <summary>
        /// Update the repository and the indices after a change of the address of a range.
        /// </summary>
        internal void RelocateRange(XLRangeBase range, XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            MoveEntry(range, oldAddress, newAddress, isPreferred: false);

            foreach (var rangeIndex in _rangeIndices)
            {
                if (rangeIndex.MatchesType(range.RangeType))
                    rangeIndex.Relocate(range, oldAddress);
            }
        }

        /// <summary>
        /// Keep the old area for the parts of the sheet that use a range, after a change of the address of the range.
        /// </summary>
        /// <param name="range">The changed range. It already has the new address.</param>
        /// <param name="oldAddress">The old address of the range.</param>
        /// <param name="collections">The collections of this sheet that had an area with the old address before the change.</param>
        internal void KeepArea(XLRange range, XLRangeAddress oldAddress, IReadOnlyList<XLRanges> collections)
        {
            var oldRange = Range(oldAddress);
            foreach (var ranges in collections)
                ranges.Add(oldRange);

            ((XLPrintAreas)PageSetup.PrintAreas).Replace(range, oldRange);

            if (ReferenceEquals(AutoFilter.Range, range))
                AutoFilter.Range = oldRange;

            foreach (var picture in Pictures.Cast<XLPicture>())
            {
                foreach (var marker in picture.Markers.Values)
                    marker?.ReplaceRange(range, oldRange);
            }

            // The date range can be on another sheet than the sparklines.
            foreach (var sheet in Workbook.WorksheetsInternal)
            {
                foreach (var sparklineGroup in sheet.SparklineGroupsInternal)
                {
                    if (ReferenceEquals(sparklineGroup.DateRange, range))
                        sparklineGroup.DateRange = oldRange;
                }
            }
        }

        /// <summary>
        /// Shift a range again that has a valid address after an insert moved it out of the sheet.
        /// </summary>
        internal void RestoreRange(XLRangeBase range)
        {
            _rangesWithoutEntry.AddOrUpdate(range, null);
        }

        /// <summary>
        /// Update the repository after a change of the address of a table.
        /// </summary>
        internal void RelocateTable(XLTable table, XLRangeAddress oldAddress, XLRangeAddress newAddress)
        {
            // A table can be equal to a different table with the same address, so compare the references.
            var isInSheet = Enumerable.Any<XLTable>(Tables, sheetTable => ReferenceEquals(sheetTable, table));
            MoveEntry(table, oldAddress, newAddress, isInSheet);
        }

        /// <summary>
        /// Remove the entry of the table from the repository. Else a new table at the same address gets this table.
        /// </summary>
        internal void ForgetTable(XLTable table)
        {
            var key = new XLRangeKey(XLRangeType.Table, table.RangeAddress);
            if (RemoveEntry(ref key, table))
                _rangesWithoutEntry.AddOrUpdate(table, null);
        }

        /// <param name="range">The range with the new address.</param>
        /// <param name="oldAddress">The address of the entry.</param>
        /// <param name="newAddress">The new address of the range.</param>
        /// <param name="isPreferred">Does the range get the entry of a different range with the same address?</param>
        private void MoveEntry(XLRangeBase range, XLRangeAddress oldAddress, XLRangeAddress newAddress, Boolean isPreferred)
        {
            var oldKey = new XLRangeKey(range.RangeType, oldAddress);
            if (!RemoveEntry(ref oldKey, range) || !newAddress.IsValid)
                return;

            var newKey = new XLRangeKey(range.RangeType, newAddress);
            var rangeWithoutEntry = range;
            if (isPreferred && _rangeRepository.ContainsKey(ref newKey, out var otherRange))
            {
                _rangeRepository.Remove(ref newKey);
                rangeWithoutEntry = otherRange!;
            }

            if (!ReferenceEquals(_rangeRepository.Store(ref newKey, range), range) || !ReferenceEquals(rangeWithoutEntry, range))
                _rangesWithoutEntry.AddOrUpdate(rangeWithoutEntry, null);
        }

        /// <returns>True, if the entry was an entry of the range.</returns>
        private Boolean RemoveEntry(ref XLRangeKey key, XLRangeBase range)
        {
            if (!_rangeRepository.ContainsKey(ref key, out var storedRange) || !ReferenceEquals(storedRange, range))
                return false;

            _rangeRepository.Remove(ref key);
            return true;
        }

        /// <summary>
        /// Delete rows and move the rows below them up. The caller moves the cells.
        /// </summary>
        internal void DeleteRows(int firstRow, int numberOfRows)
        {
            Internals.RowsCollection.DeleteRows(firstRow, numberOfRows);

            // The other comments keep the row above them.
            Internals.CellsCollection.LimitRowOffsetsOfComments(firstRow);
        }

        /// <summary>
        /// Get the actual style for a point in the sheet.
        /// </summary>
        internal XLCellFormatValue GetStyleValue(Point point)
        {
            // TODO Styles: This is basically a duplication of Hierarchy.Resolve(). Investigate deduplication.
            var cellFormat = Internals.CellsCollection.FormatSlice.GetFormat(point);
            if (cellFormat is not null)
                return cellFormat;

            // TODO Styles: Ensure all cross points are set at this time (=load+change). Taking from row/col should only be done if no cross is there.
            // If the slice doesn't contain any value, determine values by inheriting.
            // Cells that lie on an intersection of a XLColumn and a XLRow have their
            // style set when column/row is created to avoid problems with correct which
            // style has precedence. I.e. set column blue, set row red => cell is red.
            // Swap order the the cell is blue.
            return GetInheritedFormat(point);
        }

        internal XLCellFormatValue GetInheritedFormat(Point point)
        {
            if (Internals.RowsCollection.TryGetValue(point.Row, out var row) && row.FormatValue is not null)
                return row.FormatValue;

            if (Internals.ColumnsCollection.GetFormat(point.Column) is { } columnFormat)
                return columnFormat;

            var sheetFormat = FormatValue;
            if (sheetFormat is not null)
                return sheetFormat;

            return Workbook.Styles.DefaultCellFormat;
        }

        /// <summary>
        /// Get a style that should be used for a <paramref name="value"/>,
        /// if the value is set to the <paramref name="point"/>.
        /// </summary>
        internal XLCellFormatValue? GetStyleForValue(XLCellValue value, Point point)
        {
            // Because StyleValue property retrieves value from a slice,
            // access it only if necessary. This happens during ever cell
            // of modification and thus is performance critical.
            switch (value.Type)
            {
                case XLDataType.DateTime:
                    {
                        var onlyDatePart = value.GetUnifiedNumber() % 1 == 0;
                        var currentFormat = GetStyleValue(point);
                        if (currentFormat.NumberFormat.IsGeneralFormat())
                        {
                            var numberFormatId = onlyDatePart
                                ? XLPredefinedFormat.DateTime.DayMonthYear4WithSlashes
                                : XLPredefinedFormat.DateTime.MonthDayYear4WithDashesHour24Minutes;
                            var dateTimeNumberFormat = XLPredefinedFormat.FormatCodes[(int)numberFormatId];
                            return Workbook.Styles.GetModifiedFormat(currentFormat, dateTimeNumberFormat);
                        }
                    }
                    break;

                case XLDataType.TimeSpan:
                    {
                        var currentFormat = GetStyleValue(point);
                        if (currentFormat.NumberFormat.IsGeneralFormat())
                        {
                            var durationNumberFormat = XLPredefinedFormat.FormatCodes[(int)XLPredefinedFormat.DateTime.Hour12MinutesSeconds];
                            return Workbook.Styles.GetModifiedFormat(currentFormat, durationNumberFormat);
                        }
                    }
                    break;

                case XLDataType.Text:
                    {
                        var text = value.GetText();
                        var startsWithQuote = text.Length > 0 && text[0] == '\'';
                        var containsNewLine = text.Contains('\n');
                        if (!startsWithQuote && !containsNewLine)
                            break;

                        var currentFormat = GetStyleValue(point);
                        if (startsWithQuote && !currentFormat.IncludeQuotePrefix)
                        {
                            currentFormat = Workbook.Styles.GetRegisteredCellFormat(currentFormat, format => format with { IncludeQuotePrefix = true });
                        }

                        if (containsNewLine && !currentFormat.Alignment.WrapText)
                        {
                            currentFormat = Workbook.Styles.GetModifiedFormat(currentFormat, alignment => alignment with { WrapText = true });
                        }

                        return currentFormat;
                    }
            }

            return null;
        }
    }
}
