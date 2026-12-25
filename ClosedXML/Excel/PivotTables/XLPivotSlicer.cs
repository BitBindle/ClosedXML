using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Cells;

namespace ClosedXML.Excel;

/// <summary>
/// The state of a slicer cache or a timeline cache that filters a field of pivot tables on worksheets. The state refers to the
/// objects of the workbook and not to the indexes and the ids of the file. The filter of the field in each pivot table has the same
/// items as the slicer.
/// </summary>
internal sealed class XLPivotSlicer
{
    /// <summary>
    /// The values and the hidden items of the field in each pivot table at the time when the slicer and the filter of the pivot table
    /// last agreed.
    /// </summary>
    private readonly Dictionary<XLPivotTable, (XLPivotCacheValues Values, HashSet<int> HiddenItems)> _filters = new();

    private bool _includeNewItems;

    /// <param name="fieldName">The name of the field.</param>
    /// <param name="pivotTables">The pivot tables of the slicer. They use the same cache, and the cache has the field.</param>
    /// <param name="unselectedItems">The shared items that the slicer does not select. Null for a timeline.</param>
    /// <param name="hasOwnCache">Does the timeline refer to a pivot cache that its pivot tables do not use?</param>
    internal XLPivotSlicer(string fieldName, IReadOnlyList<XLPivotTable> pivotTables, HashSet<int>? unselectedItems, bool hasOwnCache)
    {
        FieldName = fieldName;
        PivotTables = pivotTables;
        HasOwnCache = hasOwnCache;
        IsTimeline = unselectedItems is null;
        UnselectedItems = unselectedItems ?? [];
        Cache = pivotTables[0].PivotCache;
        Cache.TryGetFieldIndex(fieldName, out var fieldIndex);
        Values = Cache.GetFieldValues(fieldIndex);
        if (!IsTimeline)
        {
            foreach (var pivotTable in pivotTables)
                _filters[pivotTable] = (Values, pivotTable.GetHiddenSharedItems(fieldIndex));
        }
    }

    internal string FieldName { get; }

    /// <summary>
    /// The pivot tables at the load, in the order of the file.
    /// </summary>
    internal IReadOnlyList<XLPivotTable> PivotTables { get; }

    /// <summary>
    /// Does the timeline refer to a pivot cache that its pivot tables do not use? The timeline of a data model has such a cache.
    /// </summary>
    internal bool HasOwnCache { get; }

    internal bool IsTimeline { get; }

    /// <summary>
    /// The cache of the pivot tables.
    /// </summary>
    internal XLPivotCache Cache { get; private set; }

    /// <summary>
    /// The values of the field. Their shared items are the items of the slicer.
    /// </summary>
    internal XLPivotCacheValues Values { get; private set; }

    /// <summary>
    /// The indexes of the shared items that the slicer does not select. If the set is empty, the slicer does not filter the pivot
    /// tables.
    /// </summary>
    internal IReadOnlySet<int> UnselectedItems { get; private set; }

    /// <summary>
    /// Has the slicer a different cache than at the load? The value stays <c>true</c>, because a save can fail.
    /// </summary>
    internal bool HasNewCache { get; private set; }

    /// <summary>
    /// Has the field different values or a different filter than at the load? The value stays <c>true</c>, because a save can fail.
    /// </summary>
    internal bool HasNewValues { get; private set; }

    /// <summary>
    /// Does the cache of the pivot table have the field? ClosedXML can't make the items of a slicer from a field with groups.
    /// </summary>
    internal bool HasField(XLPivotTable pivotTable)
    {
        return pivotTable.PivotCache.TryGetFieldIndex(FieldName, out var fieldIndex) &&
               fieldIndex < pivotTable.PivotFields.Count &&
               (IsTimeline || pivotTable.PivotCache.GetFieldValues(fieldIndex) is var values && (values == Values || values.SupportsItems));
    }

    /// <summary>
    /// Take the cache, the items and the selection from the pivot tables. A slicer and its pivot tables must have the same cache. Thus
    /// the slicer keeps its cache as long as one of its pivot tables uses it. Then it takes the cache of the first pivot table.
    /// </summary>
    /// <param name="pivotTables">The pivot tables that the workbook still has. Their fields must be the fields of their cache.</param>
    internal void Synchronize(IEnumerable<XLPivotTable> pivotTables)
    {
        var connected = pivotTables.Where(HasField).ToList();
        if (HasOwnCache || connected.Count == 0)
            return;

        if (!connected.Exists(pivotTable => pivotTable.PivotCache == Cache))
        {
            Cache = connected[0].PivotCache;
            HasNewCache = true;
        }

        Cache.TryGetFieldIndex(FieldName, out var fieldIndex);
        var values = Cache.GetFieldValues(fieldIndex);
        if (IsTimeline)
        {
            HasNewValues |= values != Values;
            Values = values;
            return;
        }

        if (!values.SupportsItems)
            return;

        connected.RemoveAll(pivotTable => pivotTable.PivotCache != Cache);
        _includeNewItems = connected[0].PivotFields[fieldIndex].IncludeNewItemsInFilter;
        var hiddenItems = connected.Select(pivotTable => pivotTable.GetHiddenSharedItems(fieldIndex)).ToList();

        // The user can change the filter of only one pivot table. The slicer has one selection, so it takes the new one.
        var changed = Enumerable.Range(0, connected.Count).FirstOrDefault(i => !hiddenItems[i].SetEquals(_filters[connected[i]].HiddenItems), -1);
        if (changed < 0 && values == Values)
            return;

        Values = values;
        UnselectedItems = hiddenItems[Math.Max(changed, 0)];
        HasNewValues = true;
        for (var i = 0; i < connected.Count; ++i)
            _filters[connected[i]] = (values, hiddenItems[i]);
    }

    /// <summary>
    /// Filter the field of a pivot table by the selection of the slicer. The pivot table must have the fields of its new cache. If the
    /// slicer has a different cache and another pivot table of the slicer already uses the new cache, take the filter of that pivot
    /// table. Then the pivot tables agree.
    /// </summary>
    /// <param name="pivotTable">The pivot table with new fields.</param>
    /// <param name="pivotTables">The pivot tables of the slicer that the workbook still has.</param>
    internal void ApplyTo(XLPivotTable pivotTable, IEnumerable<XLPivotTable> pivotTables)
    {
        if (IsTimeline || !pivotTable.PivotCache.TryGetFieldIndex(FieldName, out var fieldIndex))
            return;

        var values = pivotTable.PivotCache.GetFieldValues(fieldIndex);
        if (!values.SupportsItems)
            return;

        if (values.SharedCount == 0)
            values.AddSharedItemsOfRecords();

        var other = values == Values ? null : pivotTables.FirstOrDefault(other => other != pivotTable && other.PivotCache == pivotTable.PivotCache && _filters[other].Values == values);
        var unselectedItems = other?.GetHiddenSharedItems(fieldIndex) ?? GetUnselectedItems(values);
        pivotTable.PivotFields[fieldIndex].IncludeNewItemsInFilter = _includeNewItems;
        if (unselectedItems.Count > 0)
            pivotTable.HideSharedItems(fieldIndex, unselectedItems);

        _filters[pivotTable] = (values, unselectedItems);
    }

    /// <summary>
    /// Find the values of the selection in the shared items of a different cache. As in a filter of Excel, a new value is selected if
    /// nothing is filtered or if the field includes new items in the filter. At least one item must be selected. If all selected
    /// values are gone, the filter is gone too.
    /// </summary>
    private HashSet<int> GetUnselectedItems(XLPivotCacheValues values)
    {
        if (UnselectedItems.Count == 0 || !Values.SupportsItems)
            return [];

        // A file can have two shared items with the same value. The value is selected if one of them is selected.
        var selection = new Dictionary<XLCellValue, bool>(XLCellValueComparer.OrdinalIgnoreCase);
        var oldIndex = 0;
        foreach (var value in Values.SharedItems.GetCellValues())
            selection[value] = !UnselectedItems.Contains(oldIndex++) || selection.GetValueOrDefault(value);

        var result = new HashSet<int>();
        var index = 0;
        foreach (var value in values.SharedItems.GetCellValues())
        {
            if (!selection.GetValueOrDefault(value, _includeNewItems))
                result.Add(index);

            index++;
        }

        return result.Count < values.SharedCount ? result : [];
    }
}
