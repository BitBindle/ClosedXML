using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// The content of a pivot table that ClosedXML has no model for. A save without a change writes it back. After a change, each
/// element has its own rule. See also <see cref="XLPivotTableElement"/> for the references of the elements,
/// <see cref="XLPivotTableField.AutoSortScope"/>, <see cref="XLPivotTableField.Extensions"/> and
/// <see cref="XLPivotDataField.Extensions"/>.
/// </summary>
/// <remarks>
/// A refresh of the cache and a new cache make new fields and items, so an element that refers to one of them is gone. A data field
/// stays, if the new cache has its field. The date filter of a timeline also stays.
/// </remarks>
internal sealed class XLPivotTableOtherContent
{
    private readonly XLPivotTable _pivotTable;
    private readonly List<XLPivotTableElement> _filters = new();

    internal XLPivotTableOtherContent(XLPivotTable pivotTable)
    {
        _pivotTable = pivotTable;
    }

    /// <summary>
    /// The items of <c>chartFormats</c>. An item connects a pivot area with a format in a pivot chart. The ids of the chart and of
    /// the format are in the part of the chart. A save doesn't change this part. A copy of the pivot table has no chart, so it
    /// gets no items.
    /// </summary>
    internal List<XLPivotTableElement> ChartFormats { get; } = new();

    /// <summary>
    /// The element <c>pivotHierarchies</c>. It has one item for each hierarchy in the cache, so it stays only with the same cache.
    /// </summary>
    internal XLPivotTableElement? PivotHierarchies { get; set; }

    /// <summary>
    /// The element <c>rowHierarchiesUsage</c>. It has the hierarchies on the rows, so it is gone after a change of the fields on
    /// the rows.
    /// </summary>
    internal XLPivotTableElement? RowHierarchiesUsage { get; set; }

    /// <summary>
    /// The element <c>colHierarchiesUsage</c>. It has the same rule for the columns as <see cref="RowHierarchiesUsage"/>.
    /// </summary>
    internal XLPivotTableElement? ColumnHierarchiesUsage { get; set; }

    /// <summary>
    /// The attributes of <c>x14:pivotTableDefinition</c> without a property of <see cref="XLPivotTable"/>. They have no
    /// references.
    /// </summary>
    internal IReadOnlyList<XAttribute> Attributes2010 { get; set; } = [];

    /// <summary>
    /// The items of <c>x14:pivotEdits</c>. An item has a changed value of OLAP data and its pivot area. The file format allows the
    /// items only if <see cref="XLPivotTable.EnableCellEditing"/> is true. The values belong to the cache, so a new cache and a
    /// copy don't have them.
    /// </summary>
    internal List<XLPivotTableElement> PivotEdits2010 { get; } = new();

    /// <summary>
    /// The items of <c>x14:pivotChanges</c>. They have the same rule as <see cref="PivotEdits2010"/>, but they have no pivot area.
    /// </summary>
    internal List<XLPivotTableElement> PivotChanges2010 { get; } = new();

    /// <summary>
    /// The items of <c>x14:conditionalFormats</c>. An item needs a rule with the same id and the same priority in the extension
    /// list of the sheet. If the sheet doesn't have the rule, the save doesn't write the item. A copy of the pivot table has no
    /// conditional formats, so it gets no items.
    /// </summary>
    internal List<XLPivotTableElement> ConditionalFormats2010 { get; } = new();

    /// <summary>
    /// The other extensions, for example <c>xpdl:pivotTableDefinition16</c> with the default settings of new fields. They have no
    /// references to the fields.
    /// </summary>
    internal List<XElement> Extensions { get; } = new();

    /// <summary>
    /// The extensions <c>x15:pivotTableData</c> and <c>x15:pivotTableServerFormats</c>. They have the values and the formats of the
    /// cells. They are gone after a change of the data fields, or of the fields on the rows or the columns. A new cache and a
    /// copy don't have them.
    /// </summary>
    internal List<XLPivotTableElement> CellExtensions { get; } = new();

    /// <summary>
    /// Add an item of <c>filters</c>: a label filter, a date filter or a value filter. A filter stays as long as its field stays on
    /// its axis. A value filter also needs its data field.
    /// </summary>
    internal void AddFilter(XLPivotTableElement filter) => _filters.Add(filter);

    /// <summary>
    /// Get the filters that still apply.
    /// </summary>
    internal List<XElement> GetFilters()
    {
        RemoveFilters(static filter => filter.GetXml() is null);
        return _filters.Select(static filter => filter.GetXml()!).ToList();
    }

    /// <summary>
    /// Get copies of the filters of a field that do not use the values of a data field. These are the label filters and the date
    /// filters.
    /// </summary>
    internal List<XElement> GetFiltersWithoutDataField(int fieldIndex)
    {
        return _filters
            .Where(filter => filter.FilterField == fieldIndex && !filter.IsMeasureFilter)
            .Select(static filter => filter.GetXml())
            .OfType<XElement>()
            .Select(static xml => new XElement(xml))
            .ToList();
    }

    /// <summary>
    /// Remove the filters of a field. The method is for a pivot table that allows only one filter for each field.
    /// </summary>
    internal void RemoveFilters(int fieldIndex) => RemoveFilters(filter => filter.FilterField == fieldIndex);

    /// <summary>
    /// Remove the content that belongs to the old fields of the cache.
    /// </summary>
    internal void OnCacheFieldsChanged()
    {
        _filters.Clear();
        PivotHierarchies = null;
        RowHierarchiesUsage = null;
        ColumnHierarchiesUsage = null;
        PivotEdits2010.Clear();
        PivotChanges2010.Clear();
        CellExtensions.Clear();
    }

    /// <summary>
    /// Copy the content to a copy of the pivot table. The copy already has its fields and its data fields.
    /// </summary>
    internal void CopyTo(XLPivotTable target)
    {
        var content = target.OtherContent;
        foreach (var filter in _filters)
        {
            if (filter.CopyTo(target) is not { } copy)
                continue;

            content._filters.Add(copy);
            if (copy is { IsMeasureFilter: true, FilterField: { } field })
                target.PivotFields[field].MeasureFilter = _pivotTable.PivotFields[field].MeasureFilter;
        }

        // The cache in a different workbook is a copy without the hierarchies.
        if (target.PivotCache == _pivotTable.PivotCache)
        {
            content.PivotHierarchies = PivotHierarchies?.CopyTo(target);
            content.RowHierarchiesUsage = RowHierarchiesUsage?.CopyTo(target)?.KeepOnlyWithFieldsOf(target.RowAxis);
            content.ColumnHierarchiesUsage = ColumnHierarchiesUsage?.CopyTo(target)?.KeepOnlyWithFieldsOf(target.ColumnAxis);
        }

        content.Attributes2010 = Attributes2010;
        content.Extensions.AddRange(Extensions);
    }

    private void RemoveFilters(Predicate<XLPivotTableElement> match)
    {
        var removedFilters = _filters.FindAll(match);
        foreach (var filter in removedFilters)
        {
            _filters.Remove(filter);

            // The flag of the field needs a filter by the values of a data field.
            if (filter is { IsMeasureFilter: true, FilterField: >= 0 and var field } &&
                field < _pivotTable.PivotFields.Count &&
                !_filters.Exists(other => other.IsMeasureFilter && other.FilterField == field))
            {
                _pivotTable.PivotFields[field].MeasureFilter = false;
            }
        }
    }
}
