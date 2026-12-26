using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// Fluent API for filter fields of a <see cref="XLPivotTable"/>. This class shouldn't contain any
/// state, only logic to change state per API.
/// </summary>
internal class XLPivotTablePageField : IXLPivotField
{
    private readonly XLPivotTable _pivotTable;
    private readonly XLPivotFieldLink _link;

    internal XLPivotTablePageField(XLPivotTable pivotTable, XLPivotPageField filterField)
    {
        _pivotTable = pivotTable;
        _link = new XLPivotFieldLink(pivotTable, filterField.Field);
    }

    public string SourceName => _link.SourceName;

    public string? CustomName
    {
        get => GetField().Name;
        set => GetField().Name = value;
    }

    public string SubtotalCaption
    {
        get => GetField().SubtotalCaption;
        set => GetField().SubtotalCaption = value;
    }

    public IReadOnlyCollection<XLSubtotalFunction> Subtotals => GetField().Subtotals;

    public bool IncludeNewItemsInFilter
    {
        get => GetField().IncludeNewItemsInFilter;
        set => GetField().IncludeNewItemsInFilter = value;
    }

    public bool Outline
    {
        get => GetField().Outline;
        set => GetField().Outline = value;
    }

    public bool Compact
    {
        get => GetField().Compact;
        set => GetField().Compact = value;
    }

    public bool? SubtotalsAtTop
    {
        get => GetField().SubtotalTop;
        set => GetField().SubtotalTop = value ?? true;
    }

    public bool RepeatItemLabels
    {
        get => GetField().RepeatItemLabels;
        set => GetField().RepeatItemLabels = value;
    }

    public bool InsertBlankLines
    {
        get => GetField().InsertBlankRow;
        set => GetField().InsertBlankRow = value;
    }

    public bool ShowBlankItems
    {
        get => GetField().ShowAll;
        set => GetField().ShowAll = value;
    }

    public bool InsertPageBreaks
    {
        get => GetField().InsertPageBreak;
        set => GetField().InsertPageBreak = value;
    }

    public bool Collapsed
    {
        get => GetField().Collapsed;
        set => GetField().Collapsed = value;
    }

    public XLPivotSortType SortType
    {
        get => GetField().SortType;
        set => GetField().SortType = value;
    }

    public IXLPivotField SetCustomName(string? value)
    {
        CustomName = value;
        return this;
    }

    public IXLPivotField SetSubtotalCaption(string value)
    {
        SubtotalCaption = value;
        return this;
    }

    public IXLPivotField AddSubtotal(XLSubtotalFunction value)
    {
        GetField().AddSubtotal(value);
        return this;
    }

    public IXLPivotField SetIncludeNewItemsInFilter(bool value)
    {
        IncludeNewItemsInFilter = value;
        return this;
    }

    public IXLPivotField SetLayout(XLPivotLayout value)
    {
        GetField().SetLayout(value);
        return this;
    }

    public IXLPivotField SetSubtotalsAtTop(bool value)
    {
        SubtotalsAtTop = value;
        return this;
    }

    public IXLPivotField SetRepeatItemLabels(bool value)
    {
        RepeatItemLabels = value;
        return this;
    }

    public IXLPivotField SetInsertBlankLines(bool value)
    {
        InsertBlankLines = value;
        return this;
    }

    public IXLPivotField SetShowBlankItems(bool value)
    {
        ShowBlankItems = value;
        return this;
    }

    public IXLPivotField SetInsertPageBreaks(bool value)
    {
        InsertPageBreaks = value;
        return this;
    }

    public IXLPivotField SetCollapsed(bool value)
    {
        Collapsed = value;
        return this;
    }

    public IXLPivotField SetSort(XLPivotSortType value)
    {
        SortType = value;
        return this;
    }

    public IReadOnlyList<XLCellValue> SelectedValues
    {
        get
        {
            if (!TryGetFilterField(out var filterField))
                return [];

            // The page field holds a single selected item. The items of the pivot field are not hidden then.
            if (TryGetSingleSelectedItem(filterField, out var singleItem))
            {
                var singleValue = singleItem.GetValue();
                if (singleValue is not null)
                    return new[] { singleValue.Value };
            }

            var shownItems = GetField().Items.Where(i => !i.Hidden);
            var selectedValues = new List<XLCellValue>();
            foreach (var selectedItem in shownItems)
            {
                var selectedValue = selectedItem.GetValue();
                if (selectedValue is not null)
                    selectedValues.Add(selectedValue.Value);
            }

            return selectedValues;
        }
    }

    public IXLPivotField AddSelectedValue(XLCellValue value)
    {
        // Try to keep the original behavior of ClosedXML - it always allows multiple selected items for added values.
        // But it's complete kludge with no sane semantic that will be nuked ASAP.
        var pivotField = GetField();
        if (!TryGetFilterField(out var filterField))
            throw new InvalidOperationException($"The field '{SourceName}' is not in the filters of the pivot table.");

        // The selected values are a filter of the field. The other filters can stay only if the pivot table allows several ones.
        if (!_pivotTable.AllowMultipleFilters)
            _pivotTable.OtherContent.RemoveFilters(filterField.Field);

        _pivotTable.RemoveAxisItems();

        var nothingSelected = filterField.ItemIndex is null && !pivotField.MultipleItemSelectionAllowed;
        if (nothingSelected)
        {
            var fieldItem = pivotField.GetOrAddItem(value);
            filterField.ItemIndex = pivotField.IndexOfItem(fieldItem);
            return this;
        }

        var oneItemSelected = filterField.ItemIndex is not null && !pivotField.MultipleItemSelectionAllowed;
        if (oneItemSelected)
        {
            // Get the single item before the switch, because the single item exists only without multiple selection.
            var selectedItem = TryGetSingleSelectedItem(filterField, out var singleItem) ? singleItem : null;

            // Switch to multiple
            pivotField.MultipleItemSelectionAllowed = true;
            foreach (var item in pivotField.Items.Where(x => x.ItemType == XLPivotItemType.Data))
                item.Hidden = true;

            if (selectedItem is not null)
                selectedItem.Hidden = false;

            filterField.ItemIndex = null;
            var fieldItem = pivotField.GetOrAddItem(value);
            fieldItem.Hidden = false;
            return this;
        }
        else
        {
            // Add another item to selected item filters.
            var fieldItem = pivotField.GetOrAddItem(value);
            fieldItem.Hidden = false;
            return this;
        }
    }

    public IXLPivotField AddSelectedValues(IEnumerable<XLCellValue> values)
    {
        foreach (var value in values)
            AddSelectedValue(value);

        return this;
    }

    public IXLPivotFieldStyleFormats StyleFormats => throw new NotImplementedException("Styles for filter fields are not yet implemented.");
    public bool IsOnRowAxis => false;
    public bool IsOnColumnAxis => false;
    public bool IsInFilterList => true;
    public int Offset => _link.Index;

    private XLPivotTableField GetField()
    {
        return _pivotTable.PivotFields[_link.Index];
    }

    /// <summary>
    /// Get the current filter of the field. A refresh of the cache makes a new one.
    /// </summary>
    private bool TryGetFilterField([NotNullWhen(true)] out XLPivotPageField? filterField)
    {
        int fieldIndex = _link.Index;
        filterField = _pivotTable.Filters.Fields.FirstOrDefault(field => field.Field == fieldIndex);
        return filterField is not null;
    }

    /// <summary>
    /// Gets the item of the page field, if the filter has exactly one selected item.
    /// </summary>
    /// <remarks>
    /// ECMA-376 defines <c>pageField@item</c> as an index into the items of the pivot field.
    /// It is not an index into the shared items of the cache field.
    /// </remarks>
    private bool TryGetSingleSelectedItem(XLPivotPageField filterField, [NotNullWhen(true)] out XLPivotFieldItem? item)
    {
        var pivotField = GetField();
        var itemIndex = filterField.ItemIndex;
        if (pivotField.MultipleItemSelectionAllowed || itemIndex is null || itemIndex < 0 || itemIndex >= pivotField.Items.Count)
        {
            item = null;
            return false;
        }

        item = pivotField.Items[itemIndex.Value];
        return true;
    }
}
