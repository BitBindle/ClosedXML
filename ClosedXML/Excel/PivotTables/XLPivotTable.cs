using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;

namespace ClosedXML.Excel
{
    [DebuggerDisplay("{Name}")]
    internal class XLPivotTable : IXLPivotTable
    {
        private readonly XLWorksheet _worksheet;
        private String _name = String.Empty;
        private XLPivotTableTheme _theme;
        private String? _customStyleName;
        private String? _title;
        private String? _description;

        /// <summary>
        /// List of all fields in the pivot table, roughly represents <c>pivotTableDefinition.
        /// pivotFields</c>. Contains info about each field, mostly page/axis info (data field can
        /// reference same field multiple times, so it mostly stores data in data fields).
        /// </summary>
        private readonly List<XLPivotTableField> _fields = new();
        private readonly List<XLPivotFormat> _formats = new();
        private readonly List<XLPivotConditionalFormat> _conditionalFormats = new();
        private XLPivotCache _cache;
        private int _filterFieldsPageWrap;
        private bool _filteredItemsInSubtotals;
        private bool _showGrandTotalsRows = true;
        private bool _showGrandTotalsColumns = true;
        private XLFilterAreaOrder _filterAreaOrder = XLFilterAreaOrder.DownThenOver;
        private String? _errorValueReplacement;
        private bool _outline = true;
        private bool _outlineData = false;
        private bool _compact = true;
        private bool _compactData = true;

        internal XLPivotTable(XLWorksheet worksheet, XLPivotCache cache)
        {
            _worksheet = worksheet;
            Filters = new XLPivotTableFilters(this);
            RowAxis = new XLPivotTableAxis(this, XLPivotAxis.AxisRow);
            ColumnAxis = new XLPivotTableAxis(this, XLPivotAxis.AxisCol);
            DataFields = new XLPivotDataFields(this);
            OtherContent = new XLPivotTableOtherContent(this);
            Theme = XLPivotTableTheme.PivotStyleLight16;
            _cache = cache;

            SetExcelDefaults();
        }

        IXLPivotCache IXLPivotTable.PivotCache { get => PivotCache; set => PivotCache = (XLPivotCache)value; }

        public IXLCell TargetCell
        {
            get
            {
                var targetPoint = new Point(GetTopRowWithFilters(), Area.LeftColumn);
                return _worksheet.Internals.CellsCollection.GetCell(targetPoint);
            }
            set
            {
                var filterRows = Filters.GetSizeWithGap().Height;
                var valuePoint = ((XLCell)value).Point;
                var tableCorner = valuePoint.ShiftRow(filterRows);
                MoveTo(Area.At(tableCorner), GetAreaWithFilters(), []);
            }
        }

        public XLPivotCache PivotCache
        {
            get => _cache;
            set
            {
                var newCache = _worksheet.Workbook.PivotCachesInternal.GetOrCopy(value);
                _worksheet.Workbook.SlicerPivotTables.Synchronize(_worksheet.Workbook);
                var oldFields = _cache.GetFields();
                _cache = newCache;
                UpdateCacheFields(oldFields, []);
            }
        }

        public IXLPivotFields ReportFilters => Filters;

        public IXLPivotFields ColumnLabels => ColumnAxis;

        public IXLPivotFields RowLabels => RowAxis;

        public IXLPivotValues Values => DataFields;

        public IEnumerable<IXLPivotField> ImplementedFields
        {
            get
            {
                foreach (var pf in ReportFilters)
                    yield return pf;

                foreach (var pf in RowLabels)
                    yield return pf;

                foreach (var pf in ColumnLabels)
                    yield return pf;
            }
        }

        /// <summary>
        /// Table theme this pivot table will use.
        /// </summary>
        public XLPivotTableTheme Theme
        {
            get => _theme;
            set
            {
                _theme = value;
                _customStyleName = null;
            }
        }

        /// <summary>
        /// The name of a custom pivot table style of the workbook. If the name is set, the
        /// <see cref="Theme"/> is <see cref="XLPivotTableTheme.None"/>.
        /// </summary>
        internal String? CustomStyleName
        {
            get => _customStyleName;
            set
            {
                _customStyleName = value;
                if (value is not null)
                    _theme = XLPivotTableTheme.None;
            }
        }

        /// <summary>
        /// All fields reflected in the pivot cache.
        /// Order of fields is same as for in the <see cref="PivotCache"/>.
        /// </summary>
        internal IReadOnlyList<XLPivotTableField> PivotFields => _fields;

        internal XLPivotTableFilters Filters { get; }

        internal XLPivotTableAxis RowAxis { get; }

        internal XLPivotTableAxis ColumnAxis { get; }

        internal XLPivotDataFields DataFields { get; }

        /// <summary>
        /// The content of a loaded pivot table that ClosedXML has no model for.
        /// </summary>
        internal XLPivotTableOtherContent OtherContent { get; }

        internal IReadOnlyList<XLPivotFormat> Formats => _formats;

        internal IReadOnlyList<XLPivotConditionalFormat> ConditionalFormats => _conditionalFormats;

        public IXLPivotTable CopyTo(IXLCell targetCell)
        {
            return CopyTo(targetCell, PivotCache);
        }

        /// <summary>
        /// Copy the pivot table to the <paramref name="targetCell"/>.
        /// </summary>
        /// <param name="targetCell">The first cell of the copy, including its filters.</param>
        /// <param name="targetCache">
        /// The cache for the copy. It has the same fields as <see cref="PivotCache"/>. If it belongs to
        /// another workbook than the target cell, the copy of the pivot table uses a copy of the cache.
        /// </param>
        internal IXLPivotTable CopyTo(IXLCell targetCell, XLPivotCache targetCache)
        {
            var addressComparer = new XLAddressComparer(ignoreFixed: true);
            if (targetCell.Worksheet == Worksheet && addressComparer.Equals(targetCell.Address, TargetCell.Address))
                throw new InvalidOperationException("Cannot copy pivot table to the target cell.");

            var targetSheet = targetCell.Worksheet;

            var pivotTableName = this.Name;

            int i = 0;
            var pivotTableNames = targetSheet.PivotTables.Select(pvt => pvt.Name).ToList();
            while (!XLHelper.ValidateName("pivot table", pivotTableName, "", pivotTableNames, out _))
            {
                i++;
                pivotTableName = Name + i.ToInvariantString();
            }

            var newPivotTable = (XLPivotTable)targetSheet.PivotTables.Add(pivotTableName, targetCell, targetCache);

            newPivotTable.RelId = null;

            static void CopyPivotField(IXLPivotField originalPivotField, IXLPivotField newPivotField)
            {
                // The 'data' field has no properties except its name.
                if (originalPivotField.SourceName == XLConstants.PivotTable.ValuesSentinalLabel)
                    return;
                newPivotField
                    .SetSort(originalPivotField.SortType)
                    .SetSubtotalCaption(originalPivotField.SubtotalCaption)
                    .SetIncludeNewItemsInFilter(originalPivotField.IncludeNewItemsInFilter)
                    .SetRepeatItemLabels(originalPivotField.RepeatItemLabels)
                    .SetInsertBlankLines(originalPivotField.InsertBlankLines)
                    .SetShowBlankItems(originalPivotField.ShowBlankItems)
                    .SetInsertPageBreaks(originalPivotField.InsertPageBreaks)
                    .SetCollapsed(originalPivotField.Collapsed);

                if (originalPivotField.SubtotalsAtTop.HasValue)
                    newPivotField.SetSubtotalsAtTop(originalPivotField.SubtotalsAtTop.Value);

                newPivotField.AddSelectedValues(originalPivotField.SelectedValues);
            }

            newPivotTable.FilterAreaOrder = FilterAreaOrder;
            newPivotTable.FilterFieldsPageWrap = FilterFieldsPageWrap;
            foreach (var rf in ReportFilters)
                CopyPivotField(rf, newPivotTable.ReportFilters.Add(rf.SourceName, rf.CustomName));

            foreach (var cl in ColumnLabels)
                CopyPivotField(cl, newPivotTable.ColumnLabels.Add(cl.SourceName, cl.CustomName));

            foreach (var rl in RowLabels)
                CopyPivotField(rl, newPivotTable.RowLabels.Add(rl.SourceName, rl.CustomName));

            foreach (var dataField in DataFields)
            {
                var pivotValue = (XLPivotDataField)newPivotTable.Values.Add(dataField.SourceName, dataField.CustomName)
                    .SetSummaryFormula(dataField.SummaryFormula)
                    .SetCalculation(dataField.Calculation)
                    .SetCalculationItem(dataField.CalculationItem)
                    .SetBaseFieldName(dataField.BaseFieldName);

                // Excel writes a base item also for a calculation that does not use it. The previous and next base items have no value.
                var usesBaseItem = dataField.Calculation is XLPivotCalculation.DifferenceFrom or XLPivotCalculation.PercentageOf or XLPivotCalculation.PercentageDifferenceFrom;
                if (usesBaseItem && dataField.BaseFieldItem?.GetValue() is { } baseItemValue)
                    pivotValue.SetBaseItemValue(baseItemValue);

                // The number format id is -1 for no format or a custom format. The id setter rejects -1.
                pivotValue.NumberFormatValue = dataField.NumberFormatValue;
                pivotValue.NumberFormatIdWithoutFormat = dataField.NumberFormatIdWithoutFormat;
                pivotValue.Extensions = dataField.Extensions;
            }

            CopyOtherContentOfFields(newPivotTable);
            OtherContent.CopyTo(newPivotTable);

            newPivotTable.LoadAlternativeText(Title, Description);
            newPivotTable.ColumnHeaderCaption = ColumnHeaderCaption;
            newPivotTable.RowHeaderCaption = RowHeaderCaption;
            newPivotTable.MergeAndCenterWithLabels = MergeAndCenterWithLabels;
            newPivotTable.RowLabelIndent = RowLabelIndent;
            newPivotTable.ErrorValueReplacement = ErrorValueReplacement;
            newPivotTable.ShowError = ShowError;
            newPivotTable.ShowMissing = ShowMissing;
            newPivotTable.MissingCaption = MissingCaption;
            newPivotTable.AutofitColumns = AutofitColumns;
            newPivotTable.PreserveCellFormatting = PreserveCellFormatting;
            newPivotTable.ShowGrandTotalsColumns = ShowGrandTotalsColumns;
            newPivotTable.ShowGrandTotalsRows = ShowGrandTotalsRows;
            newPivotTable.FilteredItemsInSubtotals = FilteredItemsInSubtotals;
            newPivotTable.AllowMultipleFilters = AllowMultipleFilters;
            newPivotTable.UseCustomListsForSorting = UseCustomListsForSorting;
            newPivotTable.ShowExpandCollapseButtons = ShowExpandCollapseButtons;
            newPivotTable.ShowContextualTooltips = ShowContextualTooltips;
            newPivotTable.ShowPropertiesInTooltips = ShowPropertiesInTooltips;
            newPivotTable.DisplayCaptionsAndDropdowns = DisplayCaptionsAndDropdowns;
            newPivotTable.ClassicPivotTableLayout = ClassicPivotTableLayout;
            newPivotTable.ShowValuesRow = ShowValuesRow;
            newPivotTable.ShowEmptyItemsOnColumns = ShowEmptyItemsOnColumns;
            newPivotTable.ShowEmptyItemsOnRows = ShowEmptyItemsOnRows;
            newPivotTable.DisplayItemLabels = DisplayItemLabels;
            newPivotTable.SortFieldsAtoZ = SortFieldsAtoZ;
            newPivotTable.PrintExpandCollapsedButtons = PrintExpandCollapsedButtons;
            newPivotTable.RepeatRowLabels = RepeatRowLabels;
            newPivotTable.PrintTitles = PrintTitles;
            newPivotTable.EnableShowDetails = EnableShowDetails;
            newPivotTable.EnableCellEditing = EnableCellEditing;
            newPivotTable.ShowRowHeaders = ShowRowHeaders;
            newPivotTable.ShowColumnHeaders = ShowColumnHeaders;
            newPivotTable.ShowRowStripes = ShowRowStripes;
            newPivotTable.ShowColumnStripes = ShowColumnStripes;
            newPivotTable.ShowLastColumn = ShowLastColumn;
            newPivotTable.Theme = Theme;

            // Another workbook can have no pivot style with the custom style name.
            var targetWorkbook = (XLWorkbook)targetSheet.Workbook;
            if (CustomStyleName is not null &&
                (targetWorkbook == Worksheet.Workbook || targetWorkbook.Styles.PivotStyles.ContainsKey(CustomStyleName)))
            {
                newPivotTable.CustomStyleName = CustomStyleName;
            }

            // TODO: Copy Styleformats

            return newPivotTable;
        }

        private void CopyOtherContentOfFields(XLPivotTable target)
        {
            for (var fieldIndex = 0; fieldIndex < _fields.Count; ++fieldIndex)
            {
                target._fields[fieldIndex].Extensions = _fields[fieldIndex].Extensions;
                if (_fields[fieldIndex].SavedAutoSortScope?.CopyTo(target) is { } scope)
                    target.SetAutoSortScope(fieldIndex, scope);
            }
        }

        /// <summary>
        /// Set the <see cref="XLPivotTableField.AutoSortScope"/> of a field.
        /// </summary>
        internal void SetAutoSortScope(int fieldIndex, XLPivotTableElement scope)
        {
            // An item of a different field is on the other axis, so the field can't change its axis.
            if (scope.HasFieldReference)
                scope.KeepOnlyWithField(fieldIndex);

            _fields[fieldIndex].AutoSortScope = scope;
        }

        public String Name
        {
            get { return _name; }
            set
            {
                if (_name == value) return;

                var oldname = _name ?? string.Empty;

                if (!XLHelper.ValidateName("pivot table", value, oldname, _worksheet.PivotTables.Select<XLPivotTable, string>(pvt => pvt.Name), out var message))
                    throw new ArgumentException(message, nameof(value));

                _name = value;

                if (!String.IsNullOrWhiteSpace(oldname))
                    _worksheet.PivotTables.Rename(oldname, this);
            }
        }

        /// <summary>
        /// The <see cref="Name"/> from a file. Excel accepts names that the setter of <see cref="Name"/> refuses, e.g. a name
        /// that starts with a digit.
        /// </summary>
        internal String LoadedName
        {
            init => _name = value;
        }

        public IXLPivotTable SetName(String value)
        {
            Name = value; return this;
        }

        /// <summary>
        /// The title of the alternative text. Excel shows it in the options of the pivot table.
        /// </summary>
        public String? Title
        {
            get => _title;
            set => _title = CheckAlternativeText(value);
        }

        public IXLPivotTable SetTitle(String? value)
        {
            Title = value; return this;
        }

        /// <summary>
        /// The description of the alternative text.
        /// </summary>
        public String? Description
        {
            get => _description;
            set => _description = CheckAlternativeText(value);
        }

        /// <summary>
        /// Set the <see cref="Title"/> and the <see cref="Description"/> from a file. A file can have a longer text than the setters
        /// accept.
        /// </summary>
        internal void LoadAlternativeText(String? title, String? description)
        {
            _title = title;
            _description = description;
        }

        private static String? CheckAlternativeText(String? value)
        {
            // See [MS-XLSX] CT_PivotTableDefinition, the attributes altText and altTextSummary.
            const int maxLength = 2000;
            if (value?.Length > maxLength)
                throw new ArgumentOutOfRangeException(nameof(value), $"The alternative text of a pivot table can't have more than {maxLength} characters.");

            return value;
        }

        public IXLPivotTable SetDescription(String? value)
        {
            Description = value; return this;
        }

        public IXLPivotTable SetColumnHeaderCaption(String? value)
        {
            ColumnHeaderCaption = value;
            return this;
        }

        public IXLPivotTable SetRowHeaderCaption(String? value)
        {
            RowHeaderCaption = value;
            return this;
        }

        public IXLPivotTable SetMergeAndCenterWithLabels()
        {
            MergeAndCenterWithLabels = true; return this;
        }

        public IXLPivotTable SetMergeAndCenterWithLabels(Boolean value)
        {
            MergeAndCenterWithLabels = value; return this;
        }

        public IXLPivotTable SetRowLabelIndent(Int32 value)
        {
            RowLabelIndent = value; return this;
        }

        public IXLPivotTable SetFilterAreaOrder(XLFilterAreaOrder value)
        {
            FilterAreaOrder = value; return this;
        }

        public IXLPivotTable SetFilterFieldsPageWrap(Int32 value)
        {
            FilterFieldsPageWrap = value; return this;
        }

        public IXLPivotTable SetErrorValueReplacement(String? value)
        {
            ErrorValueReplacement = value; return this;
        }

        public String EmptyCellReplacement
        {
            get
            {
                if (ShowMissing)
                    return MissingCaption;

                return string.Empty;
            }
            set
            {
                if (string.IsNullOrEmpty(value))
                {
                    ShowMissing = false;
                    MissingCaption = string.Empty;
                }
                else
                {
                    ShowMissing = true;
                    MissingCaption = value;
                }
            }
        }

        public IXLPivotTable SetEmptyCellReplacement(String value)
        {
            EmptyCellReplacement = value; return this;
        }

        public IXLPivotTable SetAutofitColumns()
        {
            AutofitColumns = true; return this;
        }

        public IXLPivotTable SetAutofitColumns(Boolean value)
        {
            AutofitColumns = value; return this;
        }

        public IXLPivotTable SetPreserveCellFormatting()
        {
            PreserveCellFormatting = true; return this;
        }

        public IXLPivotTable SetPreserveCellFormatting(Boolean value)
        {
            PreserveCellFormatting = value; return this;
        }

        public IXLPivotTable SetShowGrandTotalsRows()
        {
            ShowGrandTotalsRows = true; return this;
        }

        public IXLPivotTable SetShowGrandTotalsRows(Boolean value)
        {
            ShowGrandTotalsRows = value; return this;
        }

        public IXLPivotTable SetShowGrandTotalsColumns()
        {
            ShowGrandTotalsColumns = true; return this;
        }

        public IXLPivotTable SetShowGrandTotalsColumns(Boolean value)
        {
            ShowGrandTotalsColumns = value; return this;
        }

        public IXLPivotTable SetFilteredItemsInSubtotals()
        {
            FilteredItemsInSubtotals = true; return this;
        }

        public IXLPivotTable SetFilteredItemsInSubtotals(Boolean value)
        {
            FilteredItemsInSubtotals = value; return this;
        }

        public IXLPivotTable SetAllowMultipleFilters()
        {
            AllowMultipleFilters = true; return this;
        }

        public IXLPivotTable SetAllowMultipleFilters(Boolean value)
        {
            AllowMultipleFilters = value; return this;
        }

        public IXLPivotTable SetUseCustomListsForSorting()
        {
            UseCustomListsForSorting = true; return this;
        }

        public IXLPivotTable SetUseCustomListsForSorting(Boolean value)
        {
            UseCustomListsForSorting = value; return this;
        }

        public IXLPivotTable SetShowExpandCollapseButtons()
        {
            ShowExpandCollapseButtons = true; return this;
        }

        public IXLPivotTable SetShowExpandCollapseButtons(Boolean value)
        {
            ShowExpandCollapseButtons = value; return this;
        }

        public IXLPivotTable SetShowContextualTooltips()
        {
            ShowContextualTooltips = true; return this;
        }

        public IXLPivotTable SetShowContextualTooltips(Boolean value)
        {
            ShowContextualTooltips = value; return this;
        }

        public IXLPivotTable SetShowPropertiesInTooltips()
        {
            ShowPropertiesInTooltips = true; return this;
        }

        public IXLPivotTable SetShowPropertiesInTooltips(Boolean value)
        {
            ShowPropertiesInTooltips = value; return this;
        }

        public IXLPivotTable SetDisplayCaptionsAndDropdowns()
        {
            DisplayCaptionsAndDropdowns = true; return this;
        }

        public IXLPivotTable SetDisplayCaptionsAndDropdowns(Boolean value)
        {
            DisplayCaptionsAndDropdowns = value; return this;
        }

        public IXLPivotTable SetClassicPivotTableLayout()
        {
            ClassicPivotTableLayout = true; return this;
        }

        public IXLPivotTable SetClassicPivotTableLayout(Boolean value)
        {
            ClassicPivotTableLayout = value; return this;
        }

        public Boolean ShowValuesRow { get; set; }

        public IXLPivotTable SetShowValuesRow()
        {
            ShowValuesRow = true; return this;
        }

        public IXLPivotTable SetShowValuesRow(Boolean value)
        {
            ShowValuesRow = value; return this;
        }

        public IXLPivotTable SetShowEmptyItemsOnRows()
        {
            ShowEmptyItemsOnRows = true; return this;
        }

        public IXLPivotTable SetShowEmptyItemsOnRows(Boolean value)
        {
            ShowEmptyItemsOnRows = value; return this;
        }

        public IXLPivotTable SetShowEmptyItemsOnColumns()
        {
            ShowEmptyItemsOnColumns = true; return this;
        }

        public IXLPivotTable SetShowEmptyItemsOnColumns(Boolean value)
        {
            ShowEmptyItemsOnColumns = value; return this;
        }

        public IXLPivotTable SetDisplayItemLabels()
        {
            DisplayItemLabels = true; return this;
        }

        public IXLPivotTable SetDisplayItemLabels(Boolean value)
        {
            DisplayItemLabels = value; return this;
        }

        public IXLPivotTable SetSortFieldsAtoZ()
        {
            SortFieldsAtoZ = true; return this;
        }

        public IXLPivotTable SetSortFieldsAtoZ(Boolean value)
        {
            SortFieldsAtoZ = value; return this;
        }

        public IXLPivotTable SetPrintExpandCollapsedButtons()
        {
            PrintExpandCollapsedButtons = true; return this;
        }

        public IXLPivotTable SetPrintExpandCollapsedButtons(Boolean value)
        {
            PrintExpandCollapsedButtons = value; return this;
        }

        public IXLPivotTable SetRepeatRowLabels()
        {
            RepeatRowLabels = true; return this;
        }

        public IXLPivotTable SetRepeatRowLabels(Boolean value)
        {
            RepeatRowLabels = value; return this;
        }

        public IXLPivotTable SetPrintTitles()
        {
            PrintTitles = true; return this;
        }

        public IXLPivotTable SetPrintTitles(Boolean value)
        {
            PrintTitles = value; return this;
        }

        public IXLPivotTable SetEnableShowDetails()
        {
            EnableShowDetails = true; return this;
        }

        public IXLPivotTable SetEnableShowDetails(Boolean value)
        {
            EnableShowDetails = value; return this;
        }


        public Boolean EnableCellEditing { get; set; }

        public IXLPivotTable SetEnableCellEditing()
        {
            EnableCellEditing = true; return this;
        }

        public IXLPivotTable SetEnableCellEditing(Boolean value)
        {
            EnableCellEditing = value; return this;
        }

        public Boolean ShowRowHeaders { get; set; }

        public IXLPivotTable SetShowRowHeaders()
        {
            ShowRowHeaders = true; return this;
        }

        public IXLPivotTable SetShowRowHeaders(Boolean value)
        {
            ShowRowHeaders = value; return this;
        }

        public Boolean ShowColumnHeaders { get; set; }

        public IXLPivotTable SetShowColumnHeaders()
        {
            ShowColumnHeaders = true; return this;
        }

        public IXLPivotTable SetShowColumnHeaders(Boolean value)
        {
            ShowColumnHeaders = value; return this;
        }

        public Boolean ShowRowStripes { get; set; }

        public IXLPivotTable SetShowRowStripes()
        {
            ShowRowStripes = true; return this;
        }

        public IXLPivotTable SetShowRowStripes(Boolean value)
        {
            ShowRowStripes = value; return this;
        }

        public Boolean ShowColumnStripes { get; set; }

        public IXLPivotTable SetShowColumnStripes()
        {
            ShowColumnStripes = true; return this;
        }

        public IXLPivotTable SetShowColumnStripes(Boolean value)
        {
            ShowColumnStripes = value; return this;
        }

        /// <summary>
        /// Part of the pivot table style.
        /// </summary>
        internal Boolean ShowLastColumn { get; set; } = false;

        public XLPivotSubtotals Subtotals { get; set; }

        public IXLPivotTable SetSubtotals(XLPivotSubtotals value)
        {
            Subtotals = value; return this;
        }

        public XLPivotLayout Layout
        {
            set
            {
                switch (value)
                {
                    case XLPivotLayout.Compact:
                        _compact = _compactData = true;
                        _outline = _outlineData = false;
                        break;
                    case XLPivotLayout.Outline:
                        _compact = _compactData = false;
                        _outline = _outlineData = true;
                        break;
                    case XLPivotLayout.Tabular:
                        _compact = _compactData = false;
                        _outline = _outlineData = false;
                        break;
                    default:
                        throw new UnreachableException();
                }

                // It is necessary to set layout for each pivot field, even ones that are not displayed on an axis. Without it, the tabular layout
                // doesn't display headers for axis fields and only display one "Column labels" button instead.
                PivotFields.ForEach(f => f.SetLayout(value));
            }
        }

        public IXLPivotTable SetLayout(XLPivotLayout value)
        {
            Layout = value; return this;
        }

        public Boolean InsertBlankLines
        {
            set { ImplementedFields.ForEach(f => f.SetInsertBlankLines(value)); }
        }

        public IXLPivotTable SetInsertBlankLines()
        {
            InsertBlankLines = true; return this;
        }

        public IXLPivotTable SetInsertBlankLines(Boolean value)
        {
            InsertBlankLines = value; return this;
        }

        internal String? RelId { get; set; }
        internal String? CacheDefinitionRelId { get; set; }

        private void SetExcelDefaults()
        {
            ShowMissing = true;
            MissingCaption = string.Empty;
            ShowColumnHeaders = true;
            ShowRowHeaders = true;

            // source http://www.datypic.com/sc/ooxml/e-ssml_pivotTableDefinition.html
            DisplayItemLabels = true;	//	Show Item Names
            ShowExpandCollapseButtons = true;	//	Show Expand Collapse
            PrintExpandCollapsedButtons = false;	//	Print Drill Indicators
            ShowPropertiesInTooltips = true;	//	Show Member Property ToolTips
            ShowContextualTooltips = true;	//	Show ToolTips on Data
            EnableShowDetails = true;	//	Enable Drill Down
            PreserveCellFormatting = true;	//	Preserve Formatting
            AutofitColumns = false;	//	Auto Formatting
            FilterAreaOrder = XLFilterAreaOrder.DownThenOver;	//	Page Over Then Down
            FilteredItemsInSubtotals = false;	//	Subtotal Hidden Items
            ShowGrandTotalsRows = true;	//	Row Grand Totals
            ShowGrandTotalsColumns = true;	//	Grand Totals On Columns
            PrintTitles = false;	//	Field Print Titles
            RepeatRowLabels = false;	//	Item Print Titles
            MergeAndCenterWithLabels = false;	//	Merge Titles
            RowLabelIndent = 1;	//	Indentation for Compact Axis
            ShowEmptyItemsOnRows = false;	//	Show Empty Row
            ShowEmptyItemsOnColumns = false;	//	Show Empty Column
            DisplayCaptionsAndDropdowns = true;	//	Show Field Headers
            ClassicPivotTableLayout = false;	//	Enable Drop Zones
            AllowMultipleFilters = true;	//	Multiple Field Filters
            SortFieldsAtoZ = false;	//	Default Sort Order
            UseCustomListsForSorting = true; //	Custom List AutoSort
        }

        public IXLWorksheet Worksheet => _worksheet;

        public IXLPivotTableStyleFormats StyleFormats => new XLPivotTableStyleFormats(this);

        public IEnumerable<IXLPivotStyleFormat> AllStyleFormats
        {
            get
            {
                foreach (var styleFormat in this.StyleFormats.RowGrandTotalFormats)
                    yield return styleFormat;

                foreach (var styleFormat in this.StyleFormats.ColumnGrandTotalFormats)
                    yield return styleFormat;

                // TODO: Skipped for now, until I implement stubs
                //foreach (var pivotField in ImplementedFields)
                //{
                //    yield return pivotField.StyleFormats.Subtotal;
                //    yield return pivotField.StyleFormats.Header;
                //    yield return pivotField.StyleFormats.Label;
                //    yield return pivotField.StyleFormats.DataValuesFormat;
                //}
            }
        }
        internal void AddField(XLPivotTableField field)
        {
            _fields.Add(field);
        }

        internal void AddFormat(XLPivotFormat pivotFormat)
        {
            _formats.Add(pivotFormat);
        }

        internal void AddConditionalFormat(XLPivotConditionalFormat conditionalFormat)
        {
            _conditionalFormats.Add(conditionalFormat);
        }

        /// <summary>
        /// Update the indexes in the <see cref="Formats"/> and the <see cref="ConditionalFormats"/> after a change of the pivot table.
        /// A format is gone, if one of its objects is gone, because Excel repairs a file with a wrong index.
        /// </summary>
        internal void UpdateFormatIndexes(XLPivotIndexMap map)
        {
            _formats.RemoveAll(format => !format.PivotArea.TryUpdateIndexes(map));
            _conditionalFormats.RemoveAll(format => !format.TryUpdateIndexes(map));
        }

        /// <summary>
        /// Update the indexes of the items after a change of the items of a field.
        /// </summary>
        /// <param name="field">The field with the new items.</param>
        /// <param name="oldItems">The items before the change.</param>
        internal void OnItemsMoved(XLPivotTableField field, IReadOnlyList<XLPivotFieldItem> oldItems)
        {
            var fieldIndex = _fields.IndexOf(field);
            if (fieldIndex < 0)
                return;

            var newIndexes = new Dictionary<XLPivotFieldItem, int>();
            for (var i = 0; i < field.Items.Count; ++i)
                newIndexes[field.Items[i]] = i;

            UpdateFormatIndexes(new XLPivotIndexMap { Item = (index, item) => index == fieldIndex ? GetNewIndex(item) : item });
            foreach (var pageField in Filters.Fields)
            {
                if (pageField.Field == fieldIndex && pageField.ItemIndex is { } selectedItem)
                    pageField.ItemIndex = GetNewIndex(selectedItem);
            }

            foreach (var dataField in DataFields)
            {
                if (dataField.BaseField == fieldIndex)
                    dataField.UpdateBaseItem(GetNewIndex);
            }

            RowAxis.OnItemsMoved(fieldIndex);
            ColumnAxis.OnItemsMoved(fieldIndex);

            int? GetNewIndex(int oldIndex)
            {
                if (oldIndex < 0 || oldIndex >= oldItems.Count)
                    return oldIndex;

                return newIndexes.TryGetValue(oldItems[oldIndex], out var newIndex) ? newIndex : null;
            }
        }

        #region location

        /// <summary>
        /// Area of a pivot table. Area doesn't include page fields, they are above the area with
        /// one empty row between area and filters.
        /// </summary>
        internal Area Area { get; set; } = new(1, 1, 1, 1);

        /// <summary>
        /// First row of pivot table header, relative to the <see cref="Area"/>.
        /// </summary>
        internal uint FirstHeaderRow { get; set; }

        /// <summary>
        /// First row of pivot table data area, relative to the <see cref="Area"/>.
        /// </summary>
        internal uint FirstDataRow { get; set; }

        /// <summary>
        /// First column of pivot table data area, relative to the <see cref="Area"/>.
        /// </summary>
        internal uint FirstDataCol { get; set; }

        /// <summary>
        /// The cells of the sheet that have the pivot table of the file. They follow an insert or a delete of cells. The
        /// <see cref="Area"/> keeps its size, so it can become different from these cells.
        /// </summary>
        internal XLAreaList CellsOfFile { get; set; } = XLAreaList.Empty;

        #endregion

        #region Attributes of PivotTableDefinition in same order as XSD

        /// <summary>
        /// Determines the whether 'data' field is on <see cref="RowAxis"/> (<c>true</c>) or
        /// <see cref="ColumnAxis"/>(<c>false</c>).
        /// </summary>
        internal bool DataOnRows { get; set; } = false;

        /// <summary>
        /// Determines the default 'data' field position, when it is automatically added to row/column fields.
        /// 0 = first (e.g. before all column/row fields), 1 = second (i.e. after first row/column field) and so on.
        /// &gt; number of fields or <c>null</c> indicates the last position.
        /// </summary>
        internal int? DataPosition { get; set; }

        /// <summary>
        /// <para>
        /// An identification of legacy table auto-format to apply to the pivot table. The
        /// <c>Apply*Formats</c> properties specifies which parts of auto-format to apply. If
        /// <c>null</c> or <see cref="AutofitColumns"/> is not <c>true</c>, legacy auto-format is
        /// not applied.
        /// </para>
        /// <para>
        /// The value must be less than 21 or greater than 4096 and less than or equal to 4117. See
        /// ISO-29500 Annex G.3 for how auto formats look like.
        /// </para>
        /// </summary>
        internal uint? AutoFormatId { get; init; }

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format number format properties.
        /// </summary>
        internal bool ApplyNumberFormats { get; init; } = false;

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format border properties.
        /// </summary>
        internal bool ApplyBorderFormats { get; init; } = false;

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format font properties.
        /// </summary>
        internal bool ApplyFontFormats { get; init; } = false;

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format pattern properties.
        /// </summary>
        internal bool ApplyPatternFormats { get; init; } = false;

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format alignment properties.
        /// </summary>
        internal bool ApplyAlignmentFormats { get; init; } = false;

        /// <summary>
        /// If auto-format should be applied (<see cref="AutofitColumns"/> and <see cref="AutoFormatId"/>
        /// are set), apply legacy auto-format width/height properties.
        /// </summary>
        internal bool ApplyWidthHeightFormats { get; init; } = false;

        /// <summary>
        /// Initial text of 'data' field. This is doesn't do anything, Excel always displays
        /// dynamically a text 'Values', translated to current culture.
        /// </summary>
        internal string DataCaption { get; set; } = "Values";

        internal string? GrandTotalCaption { get; init; }

        /// <summary>
        /// Text to display when in cells that contain error.
        /// </summary>
        public String? ErrorValueReplacement
        {
            get => _errorValueReplacement;
            set
            {
                // Excel shows the replacement only when the flag is set.
                _errorValueReplacement = value;
                ShowError = value is not null;
            }
        }

        /// <summary>
        /// Flag indicating if <see cref="ErrorValueReplacement"/> should be shown when cell contain an error.
        /// </summary>
        internal bool ShowError { get; set; } = false;

        /// <summary>
        /// Test to display for missing items, when <see cref="ShowMissing"/> is <c>true</c>.
        /// </summary>
        internal string MissingCaption { get; set; } = string.Empty;

        /// <summary>
        /// Flag indicating if <see cref="MissingCaption"/> should be shown when cell has no value.
        /// </summary>
        /// <remarks>Doesn't seem to work in Excel.</remarks>
        internal bool ShowMissing { get; set; } = true;

        /// <summary>
        /// Name of style to apply to <see cref="XLPivotPageField"/> items headers in <see cref="XLPivotAxis.AxisPage"/>.
        /// </summary>
        internal string? PageStyle { get; init; }

        /// <remarks>Doesn't seem to work in Excel.</remarks>
        internal string? PivotTableStyleName { get; init; }

        /// <summary>
        /// Name of a style to apply to the cells left blank when a pivot table shrinks during a refresh operation.
        /// </summary>
        internal string? VacatedStyle { get; init; }

        internal string? Tag { get; init; }

        /// <summary>
        /// Version of the application that last updated the pivot table. Application-dependent.
        /// </summary>
        internal byte UpdatedVersion { get; init; }

        /// <summary>
        /// Minimum version of the application required to update the pivot table. Application-dependent.
        /// </summary>
        internal byte MinRefreshableVersion { get; init; }

        /// <remarks>OLAP related.</remarks>
        internal bool AsteriskTotals { get; init; } = false;

        /// <summary>
        /// <para>
        /// Should field items be displayed on the axis despite pivot table not having any value
        /// field? <c>true</c> will display items even without data field, <c>false</c> won't.
        /// </para>
        /// <para>
        /// Example: There is an empty pivot table with no value fields. Add field 'Name'
        /// to row fields. Should names be displayed on row despite not having any value field?
        /// </para>
        /// </summary>
        /// <remarks>Also called ShowItems</remarks>
        public bool DisplayItemLabels { get; set; } = true;

        /// <summary>
        /// Flag indicating if user is allowed to edit cells in data area.
        /// </summary>
        internal bool EditData { get; init; } = false;

        /// <summary>
        /// Flag indicating if UI to modify the fields of pivot table is disabled. In Excel, the
        /// whole field area is hidden.
        /// </summary>
        internal bool DisableFieldList { get; init; } = false;

        /// <remarks>OLAP only.</remarks>
        internal bool ShowCalculatedMembers { get; init; } = true;

        /// <remarks>OLAP only.</remarks>
        internal bool VisualTotals { get; init; } = true;

        /// <summary>
        /// A flag indicating whether a page field that has selected multiple items (but not
        /// necessarily all) display "(multiple items)" instead of "All"? If value is <c>false</c>.
        /// page fields will display "All" regardless of whether only item subset is selected or
        /// all items are selected.
        /// </summary>
        internal bool ShowMultipleLabel { get; init; } = true;

        /// <summary>
        /// Doesn't seem to do anything. Should hide drop down filters.
        /// </summary>
        internal bool ShowDataDropDown { get; init; } = true;

        /// <summary>
        /// A flag indicating whether UI should display collapse/expand (drill) buttons in pivot
        /// table axes.
        /// </summary>
        /// <remarks>Also called ShowDrill.</remarks>
        public Boolean ShowExpandCollapseButtons { get; set; } = true;

        /// <summary>
        /// A flag indicating whether collapse/expand (drill) buttons in pivot table axes should
        /// be printed.
        /// </summary>
        /// <remarks>Also called PrintDrill.</remarks>
        public Boolean PrintExpandCollapsedButtons { get; set; } = false;

        /// <remarks>OLAP only. Also called ShowMemberPropertyTips.</remarks>
        public Boolean ShowPropertiesInTooltips { get; set; }

        /// <summary>
        /// A flag indicating whether UI should display a tooltip on data items of pivot table. The
        /// tooltip contain info about value field name, row/col items used to aggregate the value
        /// ect. Note that this tooltip generally hides cell notes, because mouseover displays data
        /// tool tip, rather than the note.
        /// </summary>
        /// <remarks>Also called ShowDataTips.</remarks>
        public Boolean ShowContextualTooltips { get; set; }

        /// <summary>
        /// A flag indicating whether UI should provide a mechanism to edit the pivot table. If the
        /// value is <c>false</c>, Excel provides ability to refresh data through context menu, but
        /// ribbon or other options to manipulate field or pivot table settings are not present.
        /// </summary>
        /// <remarks>Also called enableWizard.</remarks>
        internal bool EnableEditingMechanism { get; set; } = true;

        /// <remarks>Likely OLAP only. Do not confuse with collapse/expand buttons.</remarks>
        public Boolean EnableShowDetails { get; set; } = true;

        /// <summary>
        /// A flag indicating whether the user is prevented from displaying PivotField properties.
        /// Not very consistent in Excel, e.g. can't display field properties through context menu
        /// of a pivot table, but can display properties menu through context menu in editing wizard.
        /// </summary>
        internal bool EnableFieldProperties { get; init; } = true;

        /// <summary>
        /// A flag that indicates whether the formatting applied by the user to the pivot table
        /// cells is preserved on refresh. 
        /// </summary>
        /// <remarks>Once again, ISO-29500 is buggy and says the opposite. Also called <em>
        /// PreserveFormatting</em></remarks>
        public Boolean PreserveCellFormatting { get; set; } = true;

        /// <summary>
        /// A flag that indicates whether legacy auto formatting has been applied to the PivotTable
        /// view.
        /// </summary>
        /// <remarks>Also called UseAutoFormatting.</remarks>
        public Boolean AutofitColumns { get; set; } = false;

        /// <inheritdoc />
        /// <remarks>Also called PageWrap.</remarks>
        public Int32 FilterFieldsPageWrap
        {
            get => _filterFieldsPageWrap;
            set
            {
                if (value < 0)
                    throw new ArgumentOutOfRangeException();

                ChangeFilterLayout(() => _filterFieldsPageWrap = value);
            }
        }

        /// <inheritdoc />
        /// <remarks>Also called <em>PageOverThenDown</em>.</remarks>
        public XLFilterAreaOrder FilterAreaOrder
        {
            get => _filterAreaOrder;
            set => ChangeFilterLayout(() => _filterAreaOrder = value);
        }

        /// <summary>
        /// A flag that indicates whether hidden pivot items should be included in subtotal
        /// calculated values. If <c>true</c>, data for hidden items are included in subtotals
        /// calculated values. If <c>false</c>, hidden values are not included in subtotal
        /// calculations.
        /// </summary>
        /// <remarks>Also called <em>SubtotalHiddenItems</em>. OLAP only. Option in Excel is grayed
        ///     out and does nothing. The option is un-grayed out when pivot cache is part of data
        ///     model.</remarks>
        public bool FilteredItemsInSubtotals
        {
            get => _filteredItemsInSubtotals;
            set
            {
                if (_filteredItemsInSubtotals == value)
                    return;

                _filteredItemsInSubtotals = value;
                RemoveAxisItems();
            }
        }

        /// <summary>
        /// A flag indicating whether grand totals should be displayed for the PivotTable rows.
        /// </summary>
        /// <remarks>Also called <em>RowGrandTotals</em>.</remarks>
        public Boolean ShowGrandTotalsRows
        {
            get => _showGrandTotalsRows;
            set
            {
                if (_showGrandTotalsRows == value)
                    return;

                _showGrandTotalsRows = value;
                RemoveAxisItems();
            }
        }

        /// <summary>
        /// A flag indicating whether grand totals should be displayed for the PivotTable columns.
        /// </summary>
        /// <remarks>Also called <em>ColumnGrandTotals</em>.</remarks>
        public Boolean ShowGrandTotalsColumns
        {
            get => _showGrandTotalsColumns;
            set
            {
                if (_showGrandTotalsColumns == value)
                    return;

                _showGrandTotalsColumns = value;
                RemoveAxisItems();
            }
        }

        /// <summary>
        /// A flag indicating whether when a field name should be printed on all pages.
        /// </summary>
        /// <remarks>Also called <em>FieldPrintTitles</em>.</remarks>
        public Boolean PrintTitles { get; set; } = false;

        /// <summary>
        /// A flag indicating whether whether PivotItem names should be repeated at the top of each
        /// printed page (e.g. if axis item spans multiple pages, it will be repeated an all pages).
        /// </summary>
        /// <remarks>Also called <em>ItemPrintTitles</em>.</remarks>
        public Boolean RepeatRowLabels { get; set; } = false;

        /// <summary>
        /// A flag indicating whether row or column titles that span multiple cells should be
        /// merged into a single cell. Useful only in in tabular layout, titles in other layouts
        /// don't span across multiple cells.
        /// </summary>
        /// <remarks>Also called <em>MergeItem</em>.</remarks>
        public Boolean MergeAndCenterWithLabels { get; set; } = false;

        /// <summary>
        /// A flag indicating whether UI for the pivot table should display large text in field
        /// drop zones when there are no fields in the data region (e.g. <em>Drop Value Fields
        /// Here</em>). Only works in legacy layout mode (i.e. <see cref="ClassicPivotTableLayout"/>
        /// is <c>true</c>).
        /// </summary>
        internal bool ShowDropZones { get; init; } = true;

        /// <summary>
        /// Specifies the version of the application that created the pivot cache. Application-dependent.
        /// </summary>
        /// <remarks>Also called <em>CreatedVersion</em>.</remarks>
        internal byte PivotCacheCreatedVersion { get; init; } = 0;

        /// <summary>
        /// A row indentation increment for row axis when pivot table is in compact layout. Units
        /// are characters.
        /// </summary>
        /// <remarks>Also called <em>Indent</em>.</remarks>
        public Int32 RowLabelIndent { get; set; } = 1;

        /// <summary>
        /// A flag indicating whether to include empty rows in the pivot table (i.e. row axis items
        /// are blank and data items are blank).
        /// </summary>
        /// <remarks>Also called <em>ShowEmptyRow</em>.</remarks>
        public Boolean ShowEmptyItemsOnRows { get; set; } = false;

        /// <summary>
        /// A flag indicating whether to include empty columns in the table (i.e. column axis items
        /// are blank and data items are blank).
        /// </summary>
        /// <remarks>Also called <em>ShowEmptyColumn</em>.</remarks>
        public Boolean ShowEmptyItemsOnColumns { get; set; }

        /// <summary>
        /// A flag indicating whether to show field names on axis. The axis items are still
        /// displayed, only field names are not. The dropdowns next to the axis field names
        /// are also displayed/hidden based on the flag.
        /// </summary>
        /// <remarks>Also called <em>ShowHeaders</em>.</remarks>
        public Boolean DisplayCaptionsAndDropdowns { get; set; } = true;

        /// <summary>
        /// A flag indicating whether new fields should have their
        /// <see cref="XLPivotTableField.Compact"/> flag set to <c>true</c>. By new, it means field
        /// added to page, axes or data fields, not a new field from cache.
        /// </summary>
        internal bool Compact
        {
            get => _compact;
            init => _compact = value;
        }

        /// <summary>
        /// A flag indicating whether new fields should have their
        /// <see cref="XLPivotTableField.Outline"/> flag set to <c>true</c>. By new, it means field
        /// added to page, axes or data fields, not a new field from cache.
        /// </summary>
        internal bool Outline
        {
            get => _outline;
            init => _outline = value;
        }

        /// <summary>
        /// <para>
        /// A flag that indicates whether 'data'/-2 fields in the PivotTable should be displayed in
        /// outline next column of the sheet. This is basically an equivalent of
        /// <see cref="XLPivotTableField.Outline"/> property for the 'data' fields, because 'data'
        /// field is implicit.
        /// </para>
        /// <para>
        /// When <c>true</c>, the labels from the next field (as ordered by
        /// <see cref="XLPivotTableAxis.Fields"/> for row or column) are displayed in the next
        /// column. Has no effect if 'data' field is last field.
        /// </para>
        /// </summary>
        /// <remarks>Doesn't seem to do much in column axis, only in row axis. Also, Excel
        ///     sometimes seems to favor <see cref="Outline"/> flag instead (likely some less used
        ///     paths in the Excel code).</remarks>
        internal bool OutlineData
        {
            get => _outlineData;
            init => _outlineData = value;
        }

        /// <summary>
        /// <para>
        /// A flag that indicates whether 'data'/-2 fields in the PivotTable should be displayed in
        /// compact mode (=same column of the sheet). This is basically an equivalent of
        /// <see cref="XLPivotTableField.Compact"/> property for the 'data' fields, because 'data'
        /// field is implicit.
        /// </para>
        /// <para>
        /// When <c>true</c>, the labels from the next field (as ordered by
        /// <see cref="XLPivotTableAxis.Fields"/> for row or column) are displayed in the same
        /// column (one row below). Has no effect if 'data' field is last field.
        /// </para>
        /// </summary>
        /// <remarks>Doesn't seem to do much in column axis, only in row axis. Also, Excel
        ///     sometimes seems to favor <see cref="Compact"/> flag instead (likely some less used
        ///     paths in the Excel code).</remarks>
        internal bool CompactData
        {
            get => _compactData;
            init => _compactData = value;
        }

        /// <summary>
        /// A flag that indicates whether data fields in the pivot table are published and
        /// available for viewing in a server rendering environment.
        /// </summary>
        /// <remarks>No idea what this does. Likely flag for other components that display table
        ///     on a web page.</remarks>
        internal bool Published { get; init; } = false;

        /// <summary>
        /// A flag that indicates whether to apply the classic layout. Classic layout displays the
        /// grid zones in UI where user can drop fields (unless disabled through
        /// <see cref="ShowDropZones"/>).
        /// </summary>
        /// <remarks>Also called <em>GridDropZones</em>.</remarks>
        public Boolean ClassicPivotTableLayout { get; set; } = false;

        /// <summary>
        /// Likely a flag whether immersive reader should be turned off. Not sure if immersive
        /// reader was ever used outside Word, though Excel for Web added some support in 2023.
        /// </summary>
        internal bool StopImmersiveUi { get; init; } = true;

        /// <summary>
        /// <para>
        /// A flag indicating whether field can have at most most one filter type used. This flag
        /// doesn't allow multiple filters of same type, only multiple different filter types.
        /// </para>
        /// <para>
        /// If false, field can have at most one filter, if user tries to set multiple, previous
        /// one is cleared.
        /// </para>
        /// </summary>
        /// <remarks>Also called <em>multipleFieldFilters</em>.</remarks>
        public Boolean AllowMultipleFilters { get; set; } = true;

        /// <summary>
        /// Specifies the next pivot chart formatting identifier to use on the pivot table. First
        /// actually used identifier should be 1. The format is used in <c>/chartSpace/pivotSource/
        /// fmtId/@val</c>.
        /// </summary>
        internal uint ChartFormat { get; init; } = 0;

        /// <summary>
        /// The text that will be displayed in row header in compact mode. It is next to drop down
        /// (if enabled) of a label/values filter for fields (if
        /// <see cref="DisplayCaptionsAndDropdowns"/> is set to <c>true</c>). Use localized text
        /// <em>Row labels</em> if property is not specified.
        /// </summary>
        public String? RowHeaderCaption { get; set; } = null;

        /// <summary>
        /// The text that will be displayed in column header in compact mode. It is next to drop down
        /// (if enabled) of a label/values filter for fields (if
        /// <see cref="DisplayCaptionsAndDropdowns"/> is set to <c>true</c>). Use localized text
        /// <em>Column labels</em> if property is not specified.
        /// </summary>
        public String? ColumnHeaderCaption { get; set; } = null;

        /// <summary>
        /// A flag that controls how are fields sorted in the field list UI. <c>true</c> will
        /// display fields sorted alphabetically, <c>false</c> will display fields in the order
        /// fields appear in <see cref="XLPivotCache"/>. OLAP data sources always use alphabetical
        /// sorting.
        /// </summary>
        /// <remarks>Also called <em>fieldListSortAscending</em>.</remarks>
        public Boolean SortFieldsAtoZ { get; set; } = false;

        /// <summary>
        /// A flag indicating whether MDX sub-queries are supported by OLAP data provider of this
        /// pivot table.
        /// </summary>
        internal bool MdxSubQueries { get; init; } = false;

        /// <summary>
        /// A flag that indicates whether custom lists are used for sorting items of fields, both
        /// initially when the PivotField is initialized and the PivotItems are ordered by their
        /// captions, and later when the user applies a sort.
        /// </summary>
        /// <remarks>Also called <em>customSortList</em>.</remarks>
        public Boolean UseCustomListsForSorting { get; set; }

        #endregion

        /// <summary>
        /// Add field to a specific axis (page/row/col). Only modified <see cref="PivotFields"/>, doesn't modify
        /// additional info in <see cref="RowAxis"/>, <see cref="ColumnAxis"/> or <see cref="Filters"/>.
        /// </summary>
        internal FieldIndex AddFieldToAxis(string sourceName, string? customName, XLPivotAxis axis)
        {
            // Only slices axes can be added through this method.
            Debug.Assert(axis is XLPivotAxis.AxisCol or XLPivotAxis.AxisRow or XLPivotAxis.AxisPage);
            if (sourceName == XLConstants.PivotTable.ValuesSentinalLabel)
            {
                if (axis != XLPivotAxis.AxisRow && axis != XLPivotAxis.AxisCol)
                    throw new ArgumentException("Data field can be used only on row or column axis.", nameof(sourceName));

                if (RowAxis.ContainsDataField || ColumnAxis.ContainsDataField)
                {
                    // ClosedXML adds the field itself when there are several values, so an add moves the field.
                    if (DataFields.Count < 2)
                        throw new ArgumentException("Data field is already used.", nameof(sourceName));

                    RowAxis.RemoveDataField();
                    ColumnAxis.RemoveDataField();
                }

                var isRowAxis = axis == XLPivotAxis.AxisRow;

                DataOnRows = isRowAxis;
                DataPosition = isRowAxis ? RowAxis.Fields.Count : ColumnAxis.Fields.Count;
                DataCaption = "Values"; // Custom captions don't do anything.
                return FieldIndex.DataField;
            }

            if (!_cache.TryGetFieldIndex(sourceName, out var fieldIndex))
                throw new InvalidOperationException($"Field '{sourceName}' not found in pivot cache.");

            // Excel doesn't allow a calculated field on an axis. A field with groups on an axis needs
            // items for the group items of the field, and ClosedXML doesn't read the group items.
            if (!_cache.GetFieldValues(fieldIndex).SupportsItems)
                throw new InvalidOperationException($"ClosedXML can't add the calculated field or the field with groups '{sourceName}' to an axis.");

            // Check actual fields.
            // A field without a custom name has a null name, so only a custom name can be used.
            var customNameUsed = customName is not null && _fields.Any(f => XLHelper.NameComparer.Equals(f.Name, customName));
            if (customNameUsed)
                throw new InvalidOperationException($"Custom name '{customName}' is already used.");

            // The file has only one axis for a field.
            if (IsFieldUsedOnAxis(fieldIndex))
                throw new ArgumentException($"Field '{sourceName}' is already used on an axis.", nameof(sourceName));

            var field = _fields[fieldIndex];
            field.Name = customName;
            field.Axis = axis;

            // If it is an axis, all possible values to field items, because they should be referenced in items.
            // Page field must have default item, otherwise Excel asks for repair.
            field.SynchronizeItems(_cache.GetFieldSharedItems(fieldIndex).Count);

            return fieldIndex;
        }

        /// <summary>
        /// Add the 'data' field to the column labels, when the pivot table has several values and the field
        /// is not on an axis. Otherwise, Excel requires a repair.
        /// </summary>
        internal void EnsureDataFieldOnAxis()
        {
            if (DataFields.Count > 1 && !RowAxis.ContainsDataField && !ColumnAxis.ContainsDataField)
                ColumnLabels.Add(XLConstants.PivotTable.ValuesSentinalLabel);
        }

        /// <summary>
        /// Remove the properties of a field on an axis. The method must run before the removal of the field from the
        /// <paramref name="axis"/>.
        /// </summary>
        internal void RemoveFieldFromAxis(FieldIndex index, XLPivotAxis axis, int position)
        {
            // The field can go to a different axis later, but a format applies only to the old axis.
            UpdateFormatIndexes(new XLPivotIndexMap
            {
                Field = oldField => oldField == index ? null : oldField,
                AxisPosition = (oldAxis, oldPosition) =>
                    oldAxis != axis || oldPosition < position ? oldPosition : oldPosition == position ? null : oldPosition - 1,
            });

            if (index.IsDataField)
            {
                DataOnRows = false;
                DataPosition = null;
                DataCaption = "Values";
            }
            else
            {
                // The field can also have a value in the data area, thus keep its data field flag.
                _fields[index].RemoveFromAxis();
            }
        }

        internal bool TryGetSourceNameFieldIndex(String sourceName, out FieldIndex index)
        {
            if (XLHelper.NameComparer.Equals(sourceName, XLConstants.PivotTable.ValuesSentinalLabel))
            {
                index = FieldIndex.DataField;
                return true;
            }

            if (PivotCache.TryGetFieldIndex(sourceName, out var fldIndex))
            {
                index = fldIndex;
                return true;
            }

            index = default;
            return false;
        }

        internal bool TryGetCustomNameFieldIndex(String customName, out FieldIndex index)
        {
            var comparer = XLHelper.NameComparer;
            if (comparer.Equals(customName, XLConstants.PivotTable.ValuesSentinalLabel))
            {
                index = FieldIndex.DataField;
                return true;
            }

            var allFields = PivotFields;
            for (var i = 0; i < allFields.Count; ++i)
            {
                if (comparer.Equals(customName, allFields[i].Name))
                {
                    index = i;
                    return true;
                }
            }

            index = default;
            return false;
        }

        /// <summary>
        /// Get the move of the pivot table for an insert above it that moves all its cells. Excel doesn't allow an
        /// insert that moves only a part of a pivot table, thus the pivot table stays at its place then.
        /// </summary>
        internal (int Rows, int Columns) GetOffsetOfInsertAbove(Area insertedArea)
        {
            var area = GetAreaWithFilters();
            var isMoved = insertedArea.LeftColumn <= area.LeftColumn &&
                          insertedArea.RightColumn >= area.RightColumn &&
                          insertedArea.TopRow <= area.TopRow &&
                          area.BottomRow + insertedArea.Height <= XLHelper.MaxRowNumber;
            return (isMoved ? insertedArea.Height : 0, 0);
        }

        /// <inheritdoc cref="GetOffsetOfInsertAbove"/>
        internal (int Rows, int Columns) GetOffsetOfInsertBefore(Area insertedArea)
        {
            var area = GetAreaWithFilters();
            var isMoved = insertedArea.TopRow <= area.TopRow &&
                          insertedArea.BottomRow >= area.BottomRow &&
                          insertedArea.LeftColumn <= area.LeftColumn &&
                          area.RightColumn + insertedArea.Width <= XLHelper.MaxColumnNumber;
            return (0, isMoved ? insertedArea.Width : 0);
        }

        /// <summary>
        /// Get the move of the pivot table by the number of deleted columns before it. The delete doesn't change the
        /// size of the pivot table, because Excel sets the size when it refreshes the pivot table.
        /// </summary>
        internal (int Rows, int Columns) GetOffsetOfDeleteBefore(Area deletedArea)
        {
            var area = GetAreaWithFilters();
            var isMoved = deletedArea.TopRow <= area.TopRow &&
                          deletedArea.BottomRow >= area.BottomRow &&
                          deletedArea.LeftColumn < area.LeftColumn;
            var deletedBefore = Math.Min(deletedArea.RightColumn, area.LeftColumn - 1) - deletedArea.LeftColumn + 1;
            return (0, isMoved ? -deletedBefore : 0);
        }

        /// <summary>
        /// Get the move of the pivot table by the number of deleted rows above it. The delete doesn't change the
        /// size of the pivot table, because Excel sets the size when it refreshes the pivot table.
        /// </summary>
        internal (int Rows, int Columns) GetOffsetOfDeleteAbove(Area deletedArea)
        {
            var area = GetAreaWithFilters();
            var isMoved = deletedArea.LeftColumn <= area.LeftColumn &&
                          deletedArea.RightColumn >= area.RightColumn &&
                          deletedArea.TopRow < area.TopRow;
            var deletedAbove = Math.Min(deletedArea.BottomRow, area.TopRow - 1) - deletedArea.TopRow + 1;
            return (isMoved ? -deletedAbove : 0, 0);
        }

        /// <param name="rows">The number of rows of the move.</param>
        /// <param name="columns">The number of columns of the move.</param>
        /// <param name="shift">
        /// The insert or the delete that moves the cells of the sheet. The formulas of the conditional formats can refer to
        /// cells outside the pivot table.
        /// </param>
        /// <param name="movedFormats">The formats that already have their new formula. The method adds its formats.</param>
        internal void Move(int rows, int columns, XLAreaShift shift, HashSet<XLConditionalFormat> movedFormats)
        {
            CellsOfFile = shift.ShiftExistingCells(CellsOfFile);

            // The filters move with the pivot table.
            var movedArea = GetAreaWithFilters();
            Area = Area.ShiftRows(rows).ShiftColumns(columns);

            // An insert or a delete in the pivot table moves only a part of the cells, so the axis items have wrong positions.
            if (CellsOfFile.Count != 1 || CellsOfFile[0] != Area)
                RemoveAxisItems();

            MoveConditionalFormats(movedArea, rows, columns, shift, movedFormats);
        }

        /// <summary>
        /// Move the conditional formats with the pivot table. They are not in the conditional formats of the sheet.
        /// </summary>
        /// <param name="movedArea">The cells before the move. A reference to them moves also.</param>
        /// <param name="rows">The number of rows of the move.</param>
        /// <param name="columns">The number of columns of the move.</param>
        /// <param name="shift">The insert or the delete, or null if only the pivot table moves.</param>
        /// <param name="movedFormats">The formats that already have their new formula. The method adds its formats.</param>
        private void MoveConditionalFormats(Area movedArea, int rows, int columns, XLAreaShift? shift, HashSet<XLConditionalFormat> movedFormats)
        {
            // A formula is relative to the first cell of the areas, so adjust it before the areas.
            var formats = _conditionalFormats.Select(cf => cf.Format).Concat(GetExtensionRules()).Where(movedFormats.Add).ToList();
            foreach (var format in formats)
            {
                var origin = format.Areas[0].FirstPoint;
                var areas = format.Areas.Select(area => area.ShiftRowsAndClip(rows)?.ShiftColumnsAndClip(columns) ?? area).ToList();
                var refMod = new MovedAreaRefModVisitor(new SheetArea(_worksheet.Name, movedArea), rows, columns, shift, origin, areas[0].FirstPoint);
                format.ModifyFormulas(_worksheet.Name, origin, refMod);
                format.Areas = new XLAreaList(areas);
            }
        }

        /// <summary>
        /// Get the conditional formats of the pivot table in the extension list of the sheet. The ids connect them to the pivot table.
        /// </summary>
        private List<XLConditionalFormat> GetExtensionRules()
        {
            var rules = _worksheet.ExtensionRules.PivotTableFormats;
            if (rules.Count == 0)
                return [];

            var ids = GetExtensionRuleIds().ToHashSet(StringComparer.OrdinalIgnoreCase);
            return rules.Where(rule => ids.Contains(rule.ExtensionRuleId)).ToList();
        }

        /// <summary>
        /// Get the ids that a rule in the extension list can have. A data bar has a rule in the sheet and an extension with the id of
        /// the rule.
        /// </summary>
        private IEnumerable<string?> GetExtensionRuleIds()
        {
            return OtherContent.ConditionalFormats2010.Select(format => format.GetAttribute("id"))
                .Concat(_conditionalFormats.Select(cf => cf.Format.Id.WrapInBraces()));
        }

        /// <summary>
        /// Remove the conditional formats of the deleted pivot table from the extension list of the sheet. A format stays if it is also
        /// a format of a different pivot table.
        /// </summary>
        internal void RemoveExtensionRules()
        {
            var rules = GetExtensionRules();
            if (rules.Count == 0)
                return;

            var otherIds = _worksheet.PivotTables.Where<XLPivotTable>(other => other != this)
                .SelectMany(other => other.GetExtensionRuleIds())
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var rule in rules)
            {
                if (!otherIds.Contains(rule.ExtensionRuleId))
                    _worksheet.ExtensionRules.PivotTableFormats.Remove(rule);
            }
        }

        /// <summary>
        /// Get the first row of the filters, or of the pivot table without filters. A file can have an area
        /// without enough rows for the filters above it. The filters then start in the first row.
        /// </summary>
        private int GetTopRowWithFilters() => GetTopRowWithFilters(Area);

        private int GetTopRowWithFilters(Area area)
        {
            return Math.Max(area.TopRow - Filters.GetSizeWithGap().Height, XLHelper.MinRowNumber);
        }

        /// <summary>
        /// Get the area that the pivot table and its filters have after a move.
        /// </summary>
        internal Area GetAreaWithFilters(int movedRows = 0, int movedColumns = 0)
        {
            var area = Area.ShiftRows(movedRows).ShiftColumns(movedColumns);

            // A filter has a column for the name and a column for the value. One blank column is between two filters.
            var filterColumns = Filters.GetSize().Width * 3 - 1;
            var rightColumn = Math.Min(area.LeftColumn + filterColumns - 1, XLHelper.MaxColumnNumber);
            return new Area(GetTopRowWithFilters(area), area.LeftColumn, area.BottomRow, Math.Max(rightColumn, area.RightColumn));
        }

        /// <summary>
        /// Change the order or the page wrap of the filters. The first cell of the filters stays the same, thus
        /// the pivot table moves when the filters need a different number of rows.
        /// </summary>
        private void ChangeFilterLayout(Action change)
        {
            var topRow = GetTopRowWithFilters();
            var oldHeight = Filters.GetSizeWithGap().Height;
            change();
            var newHeight = Filters.GetSizeWithGap().Height;
            if (newHeight != oldHeight)
                MoveTo(Area.ShiftRows(topRow + newHeight - Area.TopRow));
        }

        /// <summary>
        /// Move the pivot table to a different area of the sheet. Excel fills the cells of the new area.
        /// </summary>
        internal void MoveTo(Area area) => MoveTo(area, Area, []);

        /// <param name="area">The new area of the pivot table without the filters.</param>
        /// <param name="movedArea">The cells before the move. The filters are a part of them only if they also move.</param>
        /// <param name="movedFormats">The conditional formats that already moved. The method adds its formats.</param>
        private void MoveTo(Area area, Area movedArea, HashSet<XLConditionalFormat> movedFormats)
        {
            if (area == Area)
                return;

            ClearCells();
            var (rows, columns) = (area.TopRow - Area.TopRow, area.LeftColumn - Area.LeftColumn);
            Area = area;
            MoveConditionalFormats(movedArea, rows, columns, shift: null, movedFormats);
        }

        /// <summary>
        /// Clear the cells that Excel filled. The cells of a new pivot table can have only values of the user, so they stay.
        /// </summary>
        internal void ClearCells()
        {
            ClearCells(_worksheet);
            CellsOfFile = XLAreaList.Empty;
            RemoveAxisItems();
        }

        /// <summary>
        /// Remove the items of both axes after a change of the pivot table. The items describe the cells that Excel filled, and Excel
        /// makes them again when it refreshes the pivot table. Without them, <c>GETPIVOTDATA</c> does not use the old cells.
        /// </summary>
        internal void RemoveAxisItems()
        {
            if (RowAxis.Items.Count == 0 && ColumnAxis.Items.Count == 0)
                return;

            RowAxis.ClearItems();
            ColumnAxis.ClearItems();
            _worksheet.Workbook.CalcEngine.MarkDirty(_worksheet, Area);
        }

        /// <summary>
        /// Clear the cells that Excel filled in a sheet.
        /// </summary>
        /// <param name="sheet">The sheet of the pivot table, or a copy of the sheet.</param>
        internal void ClearCells(XLWorksheet sheet)
        {
            if (CellsOfFile.Count == 0)
                return;

            // A file can have a part of an array formula in the area.
            using (ArrayFormulaShiftCheck.SuspendChecks(sheet))
            {
                foreach (var area in CellsOfFile)
                    sheet.Range(area).Clear(XLClearOptions.All);
            }
        }

        /// <summary>
        /// Refresh cache fields after cache has changed.
        /// </summary>
        /// <param name="oldCacheFields">The names and the values of the fields before the change.</param>
        /// <param name="movedFormats">The conditional formats that already moved with a different pivot table. The method adds its formats.</param>
        internal void UpdateCacheFields(IReadOnlyList<(string Name, XLPivotCacheValues Values)> oldCacheFields, HashSet<XLConditionalFormat> movedFormats)
        {
            var oldFieldNames = oldCacheFields.Select(static field => field.Name).ToList();
            var refresh = new XLPivotTableRefresh(this, oldCacheFields);

            // Should be better, but at least refresh fields. A lot of attributes are not
            // kept/initialized from the table. We can't just reuse original objects, because
            // all indices are wrong. Make a copy and then re-set the original properties that
            // are saved before GC takes them.
            var newNames = new HashSet<string>(PivotCache.FieldNames, XLHelper.NameComparer);

            // Source and custom name might not be valid at this point, so keep them.
            var keptDataFields = new List<(string SourceName, XLPivotDataField Field)>();
            foreach (var dataField in DataFields)
            {
                var oldSourceName = oldFieldNames[dataField.Field];
                dataField.OnRemoved(oldSourceName);
                if (newNames.Contains(oldSourceName))
                {
                    keptDataFields.Add((oldSourceName, dataField));
                }
            }

            var includeValuesField = keptDataFields.Count > 1;
            var keptFilterSourceNames = GetKeptNames(Filters.Fields.Select(x => (FieldIndex)x.Field).ToList(), oldFieldNames, newNames, includeValuesField);
            var keptRowSourceNames = GetKeptNames(RowAxis.Fields, oldFieldNames, newNames, includeValuesField);
            var keptColumnSourceNames = GetKeptNames(ColumnAxis.Fields, oldFieldNames, newNames, includeValuesField);

            // The removal of the filters moves the pivot table, and the add moves it back. The cells of the sheet must stay.
            var oldArea = Area;
            var oldCells = CellsOfFile;
            CellsOfFile = XLAreaList.Empty;

            // The formats need the fields of the new cache, so the removal of the old fields must not remove them. The conditional
            // formats move one time at the end, because an area at the edge of the sheet loses cells in a move.
            var oldFormats = _formats.ToArray();
            var oldConditionalFormats = _conditionalFormats.ToArray();
            _formats.Clear();
            _conditionalFormats.Clear();
            var extensionRules = _worksheet.ExtensionRules.PivotTableFormats;
            var oldExtensionRules = extensionRules.ToArray();
            extensionRules.Clear();

            Filters.Clear();
            RowAxis.Clear();
            ColumnAxis.Clear();
            DataFields.Clear();

            _fields.Clear();
            OtherContent.OnCacheFieldsChanged();
            foreach (var fieldName in PivotCache.FieldNames)
            {
                var field = new XLPivotTableField(this)
                {
                    Compact = Compact,
                    Outline = Outline,
                };
                _fields.Add(field);
            }

            foreach (var filterName in keptFilterSourceNames)
                Filters.Add(filterName, filterName);

            foreach (var rowName in keptRowSourceNames)
                RowAxis.AddField(rowName, rowName);

            foreach (var columnName in keptColumnSourceNames)
                ColumnAxis.AddField(columnName, columnName);

            foreach (var (sourceName, dataField) in keptDataFields)
            {
                PivotCache.TryGetFieldIndex(sourceName, out var fieldIndex);
                dataField.OnCacheFieldsChanged(fieldIndex);
                DataFields.AddFieldAndUpdateAxes(dataField);
            }

            // The filters go with the old fields. Only the fields of the slicers and the timelines get their filter again.
            _worksheet.Workbook.SlicerPivotTables.ApplyFilters(this);

            _formats.AddRange(oldFormats);
            _conditionalFormats.AddRange(oldConditionalFormats);
            extensionRules.AddRange(oldExtensionRules);

            CellsOfFile = oldCells;
            var newArea = Area;
            Area = oldArea;
            MoveTo(newArea, oldArea, movedFormats);
            UpdateFormatIndexes(refresh.CreateIndexMap());

            static List<string> GetKeptNames(
                IReadOnlyList<FieldIndex> fieldIndexes,
                IReadOnlyList<string> oldNames,
                HashSet<string> newNames,
                bool includeDataField)
            {
                var result = new List<string>();
                foreach (var fieldIndex in fieldIndexes)
                {
                    if (fieldIndex.IsDataField)
                    {
                        if (includeDataField)
                            result.Add(XLConstants.PivotTable.ValuesSentinalLabel);

                        continue;
                    }

                    var oldName = oldNames[fieldIndex];
                    if (newNames.Contains(oldName))
                        result.Add(oldName);
                }

                return result;
            }
        }

        /// <summary>
        /// Is field used by any axis (row, column, filter), but not data.
        /// </summary>
        internal bool IsFieldUsedOnAxis(FieldIndex fieldIndex)
        {
            if (fieldIndex.IsDataField)
                return DataPosition is not null;

            return RowAxis.Fields.Contains(fieldIndex) ||
                   ColumnAxis.Fields.Contains(fieldIndex) ||
                   Filters.Contains(fieldIndex);
        }

        /// <summary>
        /// Get the shared items of a field that its filter hides. A filter also hides a shared item without an item, unless the field
        /// includes new items in the filter.
        /// </summary>
        /// <returns>The indexes of the shared items.</returns>
        internal HashSet<int> GetHiddenSharedItems(int fieldIndex)
        {
            var sharedItems = Enumerable.Range(0, PivotCache.GetFieldValues(fieldIndex).SharedCount);
            if (GetSingleSelectedItem(fieldIndex) is { } selectedSharedItem)
                return sharedItems.Where(sharedItem => sharedItem != selectedSharedItem).ToHashSet();

            var field = _fields[fieldIndex];
            var hiddenItems = field.Items.Where(static item => item.Hidden).Select(static item => item.ItemIndex).OfType<int>().ToHashSet();
            if (!HidesNewSharedItems(fieldIndex))
                return hiddenItems;

            var itemIndexes = field.Items.Select(static item => item.ItemIndex).OfType<int>().ToHashSet();
            hiddenItems.UnionWith(sharedItems.Where(sharedItem => !itemIndexes.Contains(sharedItem)));
            return hiddenItems;
        }

        /// <summary>
        /// Does the filter of a field hide a shared item that gets its item later?
        /// </summary>
        internal bool HidesNewSharedItems(int fieldIndex)
        {
            if (GetSingleSelectedItem(fieldIndex) is not null)
                return true;

            var field = _fields[fieldIndex];
            var hasFilter = field.Items.Any(static item => item.Hidden && item.ItemIndex is not null) ||
                            (field.MultipleItemSelectionAllowed && Filters.Fields.Any(filter => filter.Field == fieldIndex));
            return hasFilter && !field.IncludeNewItemsInFilter && field.Items.Any(static item => item.ItemIndex is not null);
        }

        /// <summary>
        /// Get the shared item of a report filter with a single selected value.
        /// </summary>
        private int? GetSingleSelectedItem(int fieldIndex)
        {
            var field = _fields[fieldIndex];
            var selectedItem = field.MultipleItemSelectionAllowed ? null : Filters.Fields.FirstOrDefault(filter => filter.Field == fieldIndex)?.ItemIndex;
            return selectedItem is >= 0 and var position && position < field.Items.Count ? field.Items[position].ItemIndex : null;
        }

        /// <summary>
        /// Add the items for the new shared items of a field. A field without an axis can have no items. The filter of the field selects
        /// the same values as before.
        /// </summary>
        internal void AddMissingItems(int fieldIndex)
        {
            // A file can have a pivot table with fewer fields than its cache.
            if (fieldIndex >= _fields.Count)
                return;

            var field = _fields[fieldIndex];
            if (field.Axis is null && field.Items.Count == 0)
                return;

            var hiddenItems = GetHiddenSharedItems(fieldIndex);
            field.SynchronizeItems(PivotCache.GetFieldValues(fieldIndex).SharedCount);

            // The filter with a single selected value hides no item.
            if (field.MultipleItemSelectionAllowed || Filters.Fields.All(filter => filter.Field != fieldIndex || filter.ItemIndex is null))
                SetHiddenItems(field, hiddenItems);
        }

        /// <summary>
        /// Filter a field by its items. The field can be on an axis or not.
        /// </summary>
        /// <param name="fieldIndex">The index of the field.</param>
        /// <param name="sharedItems">The indexes of the shared items to hide. At least one other shared item must stay visible.</param>
        internal void HideSharedItems(int fieldIndex, IReadOnlySet<int> sharedItems)
        {
            var field = _fields[fieldIndex];
            var sharedCount = PivotCache.GetFieldValues(fieldIndex).SharedCount;
            field.SynchronizeItems(sharedCount);
            if (Filters.Fields.FirstOrDefault(filter => filter.Field == fieldIndex) is { } pageField)
            {
                // The filter shows the name of a single selected value. It has the position of the item, and it hides no item.
                if (sharedCount - sharedItems.Count == 1)
                {
                    field.MultipleItemSelectionAllowed = false;
                    SetHiddenItems(field, new HashSet<int>());
                    pageField.ItemIndex = field.Items.TakeWhile(item => item.ItemIndex is not { } sharedItem || sharedItems.Contains(sharedItem)).Count();
                    return;
                }

                field.MultipleItemSelectionAllowed = true;
                pageField.ItemIndex = null;
            }

            SetHiddenItems(field, sharedItems);
        }

        private static void SetHiddenItems(XLPivotTableField field, IReadOnlySet<int> sharedItems)
        {
            foreach (var item in field.Items)
                item.Hidden = item.ItemIndex is { } sharedItem && sharedItems.Contains(sharedItem);
        }

        internal int GetFieldIndex(XLPivotTableField field)
        {
            var index = _fields.IndexOf(field);
            if (index < 0)
                throw new ArgumentException($"Unable to find field '{field.Name}'.");
            return index;
        }
    }
}
