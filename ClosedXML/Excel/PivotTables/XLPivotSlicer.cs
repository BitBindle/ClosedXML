using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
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
    /// The filters of the field in each pivot table. <c>Own</c> is the filter that the pivot table had. <c>Next</c> is the filter for
    /// its next fields. They are different if the user changed the filter of only one pivot table. Then <c>Next</c> is the selection of
    /// the slicer. A pivot table keeps its filters here while its cache does not have the field. A timeline has no filters of items.
    /// </summary>
    private readonly Dictionary<XLPivotTable, (Filter Own, Filter Next)> _filters;

    /// <summary>
    /// The date filters that the field of a timeline had in each pivot table.
    /// </summary>
    private readonly Dictionary<XLPivotTable, List<XElement>> _dateFilters;

    private int _sharedCount;
    private bool _includeNewItems;

    /// <param name="fieldName">The name of the field.</param>
    /// <param name="pivotTables">The pivot tables of the slicer. They use the same cache, and the cache has the field.</param>
    /// <param name="unselectedItems">The shared items that the slicer does not select. Null for a timeline.</param>
    /// <param name="hasOwnCache">Does the timeline refer to a pivot cache that its pivot tables do not use?</param>
    internal XLPivotSlicer(string fieldName, IReadOnlyList<XLPivotTable> pivotTables, HashSet<int>? unselectedItems, bool hasOwnCache)
    {
        _filters = new Dictionary<XLPivotTable, (Filter Own, Filter Next)>();
        _dateFilters = new Dictionary<XLPivotTable, List<XElement>>();
        FieldName = fieldName;
        PivotTables = pivotTables;
        HasOwnCache = hasOwnCache;
        IsTimeline = unselectedItems is null;
        Cache = pivotTables[0].PivotCache;
        Cache.TryGetFieldIndex(fieldName, out var fieldIndex);
        Values = Cache.GetFieldValues(fieldIndex);
        _sharedCount = Values.SharedCount;

        // A file can have an item without a shared item.
        UnselectedItems = unselectedItems?.Where(item => item >= 0 && item < _sharedCount).ToHashSet() ?? [];
        if (!IsTimeline)
        {
            _includeNewItems = pivotTables[0].PivotFields[fieldIndex].IncludeNewItemsInFilter;
            foreach (var pivotTable in pivotTables)
                _filters[pivotTable] = (CreateFilter(pivotTable, fieldIndex), CreateFilter());
        }
    }

    private XLPivotSlicer(XLPivotSlicer original)
    {
        _filters = new Dictionary<XLPivotTable, (Filter Own, Filter Next)>(original._filters);
        _dateFilters = new Dictionary<XLPivotTable, List<XElement>>(original._dateFilters);
        _sharedCount = original._sharedCount;
        _includeNewItems = original._includeNewItems;
        FieldName = original.FieldName;
        PivotTables = original.PivotTables;
        HasOwnCache = original.HasOwnCache;
        IsTimeline = original.IsTimeline;
        Cache = original.Cache;
        Values = original.Values;
        UnselectedItems = original.UnselectedItems;
        HasNewCache = original.HasNewCache;
        HasNewValues = original.HasNewValues;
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
    /// Has the slicer a different cache than at the load? The value stays <c>true</c>, so the next save writes the cache again.
    /// </summary>
    internal bool HasNewCache { get; private set; }

    /// <summary>
    /// Has the field different values or a different filter than at the load? The value stays <c>true</c>, so the next save writes
    /// the items again.
    /// </summary>
    internal bool HasNewValues { get; private set; }

    /// <summary>
    /// Create a copy for the changes of a save.
    /// </summary>
    internal XLPivotSlicer Copy() => new(this);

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
        if (IsTimeline)
        {
            foreach (var pivotTable in connected)
                _dateFilters[pivotTable] = pivotTable.OtherContent.GetFiltersWithoutDataField(GetFieldIndex(pivotTable.PivotCache));
        }

        if (HasOwnCache || connected.Count == 0)
            return;

        if (!connected.Exists(pivotTable => pivotTable.PivotCache == Cache))
        {
            Cache = connected[0].PivotCache;
            HasNewCache = true;
        }

        var fieldIndex = GetFieldIndex(Cache);
        var values = Cache.GetFieldValues(fieldIndex);
        if (IsTimeline)
        {
            HasNewValues |= values != Values;
            Values = values;
            return;
        }

        // A pivot table with a different cache has its own filter.
        foreach (var pivotTable in connected.Where(pivotTable => pivotTable.PivotCache != Cache))
            SetOwnFilter(pivotTable, GetFieldIndex(pivotTable.PivotCache));

        if (values.SupportsItems)
            SynchronizeItems(connected.Where(pivotTable => pivotTable.PivotCache == Cache).ToList(), fieldIndex, values);
    }

    /// <param name="pivotTables">The pivot tables with the cache of the slicer.</param>
    /// <param name="fieldIndex">The index of the field in the cache.</param>
    /// <param name="values">The values of the field.</param>
    private void SynchronizeItems(List<XLPivotTable> pivotTables, int fieldIndex, XLPivotCacheValues values)
    {
        // The user can change the filter of only one pivot table. The slicer has one selection, so it takes the new one.
        var filters = pivotTables.Select(pivotTable => CreateFilter(pivotTable, fieldIndex)).ToList();
        var changed = Enumerable.Range(0, filters.Count).FirstOrDefault(i => filters[i].IsDifferentFrom(_filters[pivotTables[i]].Own), -1);
        var changedNewItems = Enumerable.Range(0, filters.Count).FirstOrDefault(i => filters[i].IncludeNewItems != _filters[pivotTables[i]].Own.IncludeNewItems, -1);
        if (changed >= 0 || changedNewItems >= 0 || values != Values)
            _includeNewItems = filters[changed >= 0 ? changed : Math.Max(changedNewItems, 0)].IncludeNewItems;

        if (changed >= 0 || values != Values)
        {
            UnselectedItems = filters[Math.Max(changed, 0)].UnselectedItems;
            HasNewValues = true;
        }
        else if (values.SharedCount != _sharedCount)
        {
            // A pivot table can add shared items to the field. No pivot table of the slicer has a new filter.
            UnselectedItems = UnselectedItems.Concat(filters[0].UnselectedItems.Where(item => item >= _sharedCount)).ToHashSet();
            HasNewValues = true;
        }

        Values = values;
        _sharedCount = values.SharedCount;
        var selection = CreateFilter();
        for (var i = 0; i < pivotTables.Count; ++i)
            _filters[pivotTables[i]] = (filters[i], selection);
    }

    /// <summary>
    /// Filter the new field of a pivot table. The pivot table must have the fields of its new cache. The filter is:
    /// <list type="bullet">
    ///   <item>The selection of the slicer, if the pivot table uses the cache of the slicer.</item>
    ///   <item>The filter of a different pivot table of the slicer that already has the new values of the field.</item>
    ///   <item>The last filter of the pivot table in all other cases.</item>
    /// </list>
    /// A refresh updates one pivot table after the other. A different pivot table can still have its old fields, so the method reads
    /// only <see cref="_filters"/> and not the fields of a different pivot table.
    /// </summary>
    /// <param name="pivotTable">The pivot table with new fields.</param>
    /// <param name="pivotTables">The pivot tables of the slicer that the workbook still has.</param>
    internal void ApplyTo(XLPivotTable pivotTable, IEnumerable<XLPivotTable> pivotTables)
    {
        var cache = pivotTable.PivotCache;
        if (!cache.TryGetFieldIndex(FieldName, out var fieldIndex))
            return;

        if (IsTimeline)
        {
            ApplyDateFilters(pivotTable, fieldIndex);
            return;
        }

        var values = cache.GetFieldValues(fieldIndex);
        if (!values.SupportsItems)
            return;

        cache.AddSharedItemsOfRecords(fieldIndex);
        var filter = _filters[pivotTable].Next;
        if (cache == Cache)
            filter = CreateFilter();
        else if (cache != filter.Cache)
            filter = pivotTables.Where(other => other.PivotCache == cache).Select(other => _filters[other].Next).FirstOrDefault(other => other.Values == values) ?? filter;

        var unselectedItems = GetUnselectedItems(filter, values);
        pivotTable.PivotFields[fieldIndex].IncludeNewItemsInFilter = filter.IncludeNewItems;
        if (unselectedItems.Count > 0)
            pivotTable.HideSharedItems(fieldIndex, unselectedItems);

        SetOwnFilter(pivotTable, fieldIndex);
    }

    private void ApplyDateFilters(XLPivotTable pivotTable, int fieldIndex)
    {
        // Two timelines can have the same field. The pivot table has the filter only one time.
        if (!_dateFilters.TryGetValue(pivotTable, out var dateFilters) || pivotTable.OtherContent.GetFiltersWithoutDataField(fieldIndex).Count > 0)
            return;

        foreach (var dateFilter in dateFilters)
        {
            var xml = new XElement(dateFilter);
            xml.SetAttributeValue("fld", fieldIndex);
            pivotTable.OtherContent.AddFilter(new XLPivotTableElement(xml, pivotTable));
        }
    }

    /// <summary>
    /// Find the values of a filter in the shared items of a different field. As in a filter of Excel, a new value is selected if
    /// nothing is filtered or if the field includes new items in the filter. At least one item must be selected. If all selected
    /// values are gone, the filter is gone too.
    /// </summary>
    private static HashSet<int> GetUnselectedItems(Filter filter, XLPivotCacheValues values)
    {
        if (filter.UnselectedItems.Count == 0 || !filter.Values.SupportsItems)
            return [];

        if (filter.Values == values && filter.SharedCount == values.SharedCount)
            return filter.UnselectedItems.Count < values.SharedCount ? filter.UnselectedItems.ToHashSet() : [];

        // A file can have two shared items with the same value. The value is selected if one of them is selected.
        var selection = new Dictionary<XLCellValue, bool>(XLCellValueComparer.OrdinalIgnoreCase);
        var oldIndex = 0;
        foreach (var value in filter.Values.SharedItems.GetCellValues().Take(filter.SharedCount))
            selection[value] = !filter.UnselectedItems.Contains(oldIndex++) || selection.GetValueOrDefault(value);

        var result = new HashSet<int>();
        var index = 0;
        foreach (var value in values.SharedItems.GetCellValues())
        {
            if (!selection.GetValueOrDefault(value, filter.IncludeNewItems))
                result.Add(index);

            index++;
        }

        return result.Count < values.SharedCount ? result : [];
    }

    private int GetFieldIndex(XLPivotCache cache)
    {
        cache.TryGetFieldIndex(FieldName, out var fieldIndex);
        return fieldIndex;
    }

    private void SetOwnFilter(XLPivotTable pivotTable, int fieldIndex)
    {
        var filter = CreateFilter(pivotTable, fieldIndex);
        _filters[pivotTable] = (filter, filter);
    }

    /// <summary>
    /// Get the selection of the slicer.
    /// </summary>
    private Filter CreateFilter() => new(Cache, Values, _sharedCount, UnselectedItems, _includeNewItems);

    /// <summary>
    /// Get the filter of a pivot table. The pivot table must have the fields of its cache.
    /// </summary>
    private static Filter CreateFilter(XLPivotTable pivotTable, int fieldIndex)
    {
        var cache = pivotTable.PivotCache;
        var values = cache.GetFieldValues(fieldIndex);
        return new Filter(cache, values, values.SharedCount, pivotTable.GetHiddenSharedItems(fieldIndex), pivotTable.PivotFields[fieldIndex].IncludeNewItemsInFilter)
        {
            HidesNewSharedItems = pivotTable.HidesNewSharedItems(fieldIndex)
        };
    }

    /// <param name="Cache">The cache of the pivot table.</param>
    /// <param name="Values">The values of the field.</param>
    /// <param name="SharedCount">The number of the shared items. The field can get more shared items later.</param>
    /// <param name="UnselectedItems">The shared items that the filter hides.</param>
    /// <param name="IncludeNewItems">Does the filter include new items?</param>
    private sealed record Filter(XLPivotCache Cache, XLPivotCacheValues Values, int SharedCount, IReadOnlySet<int> UnselectedItems, bool IncludeNewItems)
    {
        /// <summary>
        /// Does the filter of the pivot table hide a shared item that the field gets later?
        /// </summary>
        internal bool HidesNewSharedItems { get; init; }

        /// <summary>
        /// Did the user change the filter since the old one? A new shared item is a change only if the old filter gives it a different
        /// state.
        /// </summary>
        internal bool IsDifferentFrom(Filter old)
        {
            if (Values != old.Values)
                return false;

            var newItems = old.HidesNewSharedItems ? Enumerable.Range(old.SharedCount, SharedCount - old.SharedCount) : [];
            return !UnselectedItems.SetEquals(old.UnselectedItems.Concat(newItems));
        }
    }
}
