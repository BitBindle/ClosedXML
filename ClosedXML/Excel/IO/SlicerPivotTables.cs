using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using static ClosedXML.Excel.XLWorkbook;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The pivot tables that the slicer caches and the timeline caches of the source package refer to. A reference has the id of
    /// a sheet and the name of a pivot table. A name can change its meaning: the user can delete or rename a pivot table, and a
    /// failed save can write only some parts. Thus the workbook keeps the pivot table of each reference from the load on. For the
    /// same reason, it keeps the pivot cache and the selected values of each slicer in <see cref="XLPivotSlicer"/>.
    /// </summary>
    internal sealed class SlicerPivotTables
    {
        /// <summary>
        /// The pivot tables of the references. The name in the key is the name in the reference.
        /// </summary>
        private readonly Dictionary<Key, Link> _links;

        /// <summary>
        /// The slicers and the timelines of the cache parts. The key is the relationship id of the part. A cache part is not in the
        /// dictionary, if its field is unknown. Examples are the part of a table column and the part of an OLAP hierarchy.
        /// </summary>
        private readonly Dictionary<string, XLPivotSlicer> _slicers;

        internal SlicerPivotTables()
            : this(new Dictionary<Key, Link>(), new Dictionary<string, XLPivotSlicer>())
        {
        }

        private SlicerPivotTables(Dictionary<Key, Link> links, Dictionary<string, XLPivotSlicer> slicers)
        {
            _links = links;
            _slicers = slicers;
        }

        /// <summary>
        /// Find the pivot tables of the references in a loaded package. A reference to a pivot table that is not on a worksheet
        /// gets no link, for example a reference to the pivot table of a chart of the data model.
        /// </summary>
        internal static SlicerPivotTables Load(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            var result = new SlicerPivotTables();
            var cacheParts = workbookPart.GetPartsOfType<SlicerCachePart>().Concat<OpenXmlPart>(workbookPart.GetPartsOfType<TimeLineCachePart>()).Distinct().ToList();
            if (cacheParts.Count == 0)
                return result;

            var pivotTables = new Dictionary<(uint, string), XLPivotTable>();
            foreach (var sheet in workbook.WorksheetsInternal)
            {
                foreach (var pivotTable in sheet.PivotTables)
                    pivotTables.TryAdd((sheet.SheetId, pivotTable.Name.ToUpperInvariant()), pivotTable);
            }

            foreach (var cachePart in cacheParts)
            {
                var cacheRelId = GetCacheRelId(workbookPart, cachePart);
                var (fieldName, references, state) = ReadCache(cachePart);
                var linkedPivotTables = new List<XLPivotTable>();
                foreach (var reference in references)
                {
                    if (GetKey(cacheRelId, reference) is { } key && pivotTables.TryGetValue((key.SheetId, key.Name), out var pivotTable))
                    {
                        result._links[key] = new Link(pivotTable, pivotTable.Name, pivotTable.PivotCache);
                        linkedPivotTables.Add(pivotTable);
                    }
                }

                if (fieldName is not null && CreateSlicer(workbookPart, workbook, fieldName, linkedPivotTables, state) is { } slicer)
                    result._slicers.Add(cacheRelId, slicer);
            }

            return result;
        }

        /// <summary>
        /// Get the relationship id of a cache part. The workbook part can have two relationships to one part. Then the method always
        /// gets the same one.
        /// </summary>
        internal static string GetCacheRelId(WorkbookPart workbookPart, OpenXmlPart cachePart)
        {
            return TableSlicerWriter.GetRelationshipIds(workbookPart, cachePart).Min(StringComparer.Ordinal)!;
        }

        /// <summary>
        /// Create the state of a slicer or a timeline.
        /// </summary>
        /// <returns>The state, or null if the cache part does not follow the rules for a field of a pivot cache.</returns>
        private static XLPivotSlicer? CreateSlicer(WorkbookPart workbookPart, XLWorkbook workbook, string fieldName, List<XLPivotTable> pivotTables, OpenXmlElement? state)
        {
            if (pivotTables.Count == 0)
                return null;

            var cache = pivotTables[0].PivotCache;
            if (!cache.TryGetFieldIndex(fieldName, out var fieldIndex) || pivotTables.Exists(pivotTable => pivotTable.PivotCache != cache || fieldIndex >= pivotTable.PivotFields.Count))
                return null;

            if (state is X15.TimelineState timeline)
            {
                var ids = workbook.PivotCachesInternal
                    .Where<XLPivotCache>(pivotCache => timeline.PivotCacheId is { HasValue: true, Value: var id } && GetPart(workbookPart, pivotCache)?.PivotCacheDefinition is { } definition && PivotCachesWithoutWorksheet.GetPivotCacheId(definition) == id)
                    .ToList();
                return new XLPivotSlicer(fieldName, pivotTables, null, ids.Count > 0 && !ids.Contains(cache));
            }

            if (state?.GetFirstChild<X14.TabularSlicerCache>() is not { } slicer)
                return null;

            var unselectedItems = slicer.Descendants<X14.TabularSlicerCacheItem>()
                .Where(item => item.IsSelected is not { HasValue: true, Value: true })
                .Select(item => item.Atom is { HasValue: true, Value: <= int.MaxValue and var index } ? (int)index : -1)
                .ToHashSet();
            return new XLPivotSlicer(fieldName, pivotTables, unselectedItems, false);
        }

        /// <summary>
        /// Take the changes of the pivot tables into the slicers: a new cache, new values of the field and a new filter. Call it before
        /// a change of the fields of a cache and before a save. A second call has no effect.
        /// </summary>
        internal void Synchronize(XLWorkbook workbook)
        {
            if (_slicers.Count == 0)
                return;

            var pivotTables = GetPivotTables(workbook);
            foreach (var (cacheRelId, slicer) in _slicers)
                slicer.Synchronize(GetLinkedPivotTables(cacheRelId, slicer, pivotTables));
        }

        /// <summary>
        /// Get the pivot tables that the slicer still filters, in the order of the file.
        /// </summary>
        private IEnumerable<XLPivotTable> GetLinkedPivotTables(string cacheRelId, XLPivotSlicer slicer, HashSet<XLPivotTable> usedPivotTables)
        {
            return slicer.PivotTables.Where(pivotTable => usedPivotTables.Contains(pivotTable) && IsLinked(cacheRelId, pivotTable));
        }

        /// <summary>
        /// Filter the new fields of a pivot table by the selections of its slicers.
        /// </summary>
        internal void ApplyFilters(XLPivotTable pivotTable)
        {
            var slicers = GetSlicers(pivotTable).ToList();
            if (slicers.Count == 0)
                return;

            var pivotTables = GetPivotTables(pivotTable.Worksheet.Workbook);
            foreach (var (cacheRelId, slicer) in slicers)
                slicer.ApplyTo(pivotTable, GetLinkedPivotTables(cacheRelId, slicer, pivotTables));
        }

        /// <summary>
        /// Get the pivot tables on the worksheets.
        /// </summary>
        internal static HashSet<XLPivotTable> GetPivotTables(XLWorkbook workbook)
        {
            return workbook.WorksheetsInternal.SelectMany<XLWorksheet, XLPivotTable>(sheet => sheet.PivotTables).ToHashSet();
        }

        private IEnumerable<KeyValuePair<string, XLPivotSlicer>> GetSlicers(XLPivotTable pivotTable)
        {
            return _slicers.Where(slicer => IsLinked(slicer.Key, pivotTable));
        }

        private bool IsLinked(string cacheRelId, XLPivotTable pivotTable)
        {
            return _links.Any(link => link.Key.CacheRelId == cacheRelId && link.Value.PivotTable == pivotTable);
        }

        /// <summary>
        /// Create a copy for the changes of a save. The package of a failed save can be a copy of the source, and then the
        /// workbook must keep the old links and the old slicers.
        /// </summary>
        internal SlicerPivotTables Copy() => new(new Dictionary<Key, Link>(_links), _slicers.ToDictionary(slicer => slicer.Key, slicer => slicer.Value.Copy()));

        /// <summary>
        /// Forget the references and the caches that the save deleted.
        /// </summary>
        internal SlicerPivotTables OnSaved(IReadOnlySet<string> deletedCacheRelIds)
        {
            foreach (var (key, link) in _links)
            {
                if (link.DeletedReference is not null || deletedCacheRelIds.Contains(key.CacheRelId))
                    _links.Remove(key);
            }

            foreach (var cacheRelId in deletedCacheRelIds)
                _slicers.Remove(cacheRelId);

            return this;
        }

        /// <summary>
        /// Get the state after a failed save in place. The source has the references of this copy. The slicers keep the state from before
        /// the save, so that the next save has the same result as without the failed save.
        /// </summary>
        internal SlicerPivotTables OnFailedSave(SlicerPivotTables original)
        {
            foreach (var (cacheRelId, slicer) in original._slicers)
                slicer.OnFailedSave(_slicers[cacheRelId]);

            return new SlicerPivotTables(_links, original._slicers);
        }

        /// <summary>
        /// Delete the references to the deleted pivot tables, and write the new names to the other references. Also delete the
        /// references to the pivot tables that the slicer can't filter, because they have a different cache or no longer have the field.
        /// If no reference would remain, the method changes nothing, so that a save after a failed save has the same result.
        /// </summary>
        /// <param name="cacheRelId">The relationship id of the cache part.</param>
        /// <param name="cacheDefinition">The root element of the cache part.</param>
        /// <param name="usedPivotTables">The pivot tables of the workbook.</param>
        /// <param name="workbookPart">The workbook part of the package.</param>
        /// <param name="context">The context of the save.</param>
        /// <returns>
        /// <c>false</c> if the workbook has none of the pivot tables. The value is <c>true</c> for a cache that never had a
        /// reference, for example the cache of a table column.
        /// </returns>
        internal bool UpdateReferences(string cacheRelId, OpenXmlElement? cacheDefinition, IReadOnlySet<XLPivotTable> usedPivotTables, WorkbookPart workbookPart, SaveContext context)
        {
            RestoreDeletedReferences(cacheRelId, cacheDefinition);
            var slicer = _slicers.GetValueOrDefault(cacheRelId);
            var links = new List<(OpenXmlElement Reference, Key Key, Link Link, bool IsConnected)>();
            foreach (var reference in GetReferences(cacheDefinition))
            {
                // A reference without a link stays, because the user can't delete its pivot table.
                if (GetKey(cacheRelId, reference) is { } key && _links.TryGetValue(key, out var link))
                    links.Add((reference, key, link, usedPivotTables.Contains(link.PivotTable) && IsConnected(link, slicer)));
            }

            var deletedLinks = links.Where(link => !link.IsConnected).ToList();
            if (deletedLinks.Count > 0 && deletedLinks.Count == cacheDefinition!.Descendants().Count(IsReference))
                return false;

            // Two pivot tables can exchange their names, so delete all old keys before the add of a new key.
            links.ForEach(link => _links.Remove(link.Key));
            foreach (var (reference, _, link, isConnected) in links)
            {
                if (!isConnected)
                {
                    var list = reference.Parent;
                    reference.Remove();
                    if (list is { HasChildren: false })
                        list.Remove();

                    continue;
                }

                var name = link.PivotTable.Name;
                if (name != link.Name)
                    SetName(reference, XmlEncoder.EncodeString(name, escapeLineFeed: true));

                if (GetKey(cacheRelId, reference) is { } key)
                    _links[key] = link with { Name = name };
            }

            foreach (var (reference, key, link, _) in deletedLinks)
                _links.TryAdd(key, link with { DeletedReference = reference });

            if (slicer is not null && deletedLinks.Count < links.Count)
                WriteState(cacheDefinition!, slicer, workbookPart, context);

            return true;
        }

        /// <summary>
        /// Add the references again that a failed save in place deleted. The pivot table can again have the cache of the slicer.
        /// </summary>
        private void RestoreDeletedReferences(string cacheRelId, OpenXmlElement? cacheDefinition)
        {
            var deletedLinks = _links.Where(link => link.Key.CacheRelId == cacheRelId && link.Value.DeletedReference is not null).ToList();
            if (cacheDefinition is null || deletedLinks.Count == 0)
                return;

            var keys = GetReferences(cacheDefinition).Select(reference => GetKey(cacheRelId, reference)).ToHashSet();
            var list = cacheDefinition.ChildElements.FirstOrDefault(static element => element is X14.SlicerCachePivotTables or X15.TimelineCachePivotTables);
            foreach (var (key, link) in deletedLinks)
            {
                _links[key] = link with { DeletedReference = null };
                if (keys.Contains(key))
                    continue;

                list ??= cacheDefinition.PrependChild<OpenXmlElement>(cacheDefinition is X14.SlicerCacheDefinition ? new X14.SlicerCachePivotTables() : new X15.TimelineCachePivotTables());
                list.AppendChild(link.DeletedReference!.CloneNode(true));
            }
        }

        /// <summary>
        /// Can the slicer filter the pivot table? The slicer and the timeline of a field must have the cache of their pivot tables. The
        /// slicers and the timelines of a data model have their own cache. It must have the same source as the caches of their pivot
        /// tables.
        /// </summary>
        private static bool IsConnected(Link link, XLPivotSlicer? slicer)
        {
            var cache = link.PivotTable.PivotCache;
            if (slicer is not null && !slicer.HasField(link.PivotTable))
                return false;

            return slicer is { HasOwnCache: false } ? cache == slicer.Cache : cache == link.LoadedCache || cache.Source.Equals(link.LoadedCache.Source);
        }

        /// <summary>
        /// Write the changes of the pivot tables to the slicer cache or the timeline cache.
        /// </summary>
        private static void WriteState(OpenXmlElement cacheDefinition, XLPivotSlicer slicer, WorkbookPart workbookPart, SaveContext context)
        {
            if (!slicer.HasNewCache && !slicer.HasNewValues)
                return;

            // The new field can have the same name in a different case.
            slicer.Cache.TryGetFieldIndex(slicer.FieldName, out var fieldIndex);
            var sourceName = XmlEncoder.EncodeString(slicer.Cache.FieldNames[fieldIndex], escapeLineFeed: true);
            if (cacheDefinition is X15.TimelineCacheDefinition timelineCache)
            {
                timelineCache.SourceName = sourceName;
                if (slicer.HasNewCache)
                    timelineCache.TimelineState!.PivotCacheId = GetPivotCacheId(slicer.Cache, workbookPart, context);

                return;
            }

            var slicerCache = (X14.SlicerCacheDefinition)cacheDefinition;
            var tabular = slicerCache.SlicerCacheData!.TabularSlicerCache!;
            slicerCache.SourceName = sourceName;
            if (slicer.HasNewCache)
                tabular.PivotCacheId = GetPivotCacheId(slicer.Cache, workbookPart, context);

            if (slicer.HasNewValues)
                tabular.TabularSlicerCacheItems = CreateItems(slicer, tabular);
        }

        /// <summary>
        /// Create an item for each shared item of the field. The attributes of the slicer cache specify the order of the items.
        /// </summary>
        /// <returns>The items, or null if the field has no values. The file format does not allow an empty list.</returns>
        private static X14.TabularSlicerCacheItems? CreateItems(XLPivotSlicer slicer, X14.TabularSlicerCache tabular)
        {
            var sharedItems = slicer.Values.SharedItems;
            if (sharedItems.Count == 0)
                return null;

            // Only the attribute 'u' of a shared item says that no record has the value.
            var crossFilter = tabular.CrossFilter is { HasValue: true, Value: var crossFilterValue } ? crossFilterValue : X14.SlicerCacheCrossFilterValues.ShowItemsWithDataAtTop;
            var hasNoData = Enumerable.Range(0, sharedItems.Count)
                .Select(index => crossFilter != X14.SlicerCacheCrossFilterValues.None &&
                                 sharedItems.GetElement(index)?.GetAttributes().Any(static attribute => attribute is { LocalName: "u", Value: "1" or "true" }) == true)
                .ToArray();
            var isDescending = tabular.SortOrder is { HasValue: true, Value: var sortOrder } && sortOrder == X14.TabularSlicerCacheSortOrderValues.Descending;
            var comparer = new XLCellValueSortComparer(new XLSortElement(1, isDescending ? XLSortOrder.Descending : XLSortOrder.Ascending, true, false));
            var items = sharedItems.GetCellValues()
                .Select((value, index) => (Value: value, Index: index))
                .OrderBy(item => crossFilter == X14.SlicerCacheCrossFilterValues.ShowItemsWithDataAtTop && hasNoData[item.Index])
                .ThenBy(item => item.Value, comparer)
                .Select(item => new X14.TabularSlicerCacheItem
                {
                    Atom = (uint)item.Index,
                    IsSelected = slicer.UnselectedItems.Contains(item.Index) ? null : true,
                    NonDisplay = hasNoData[item.Index] ? true : null
                });
            return new X14.TabularSlicerCacheItems(items) { Count = (uint)sharedItems.Count };
        }

        /// <summary>
        /// Get the id in the extension list of the pivot cache. A cache without a slicer can have no id or the id 0. Then it gets a new
        /// one, and the save of the cache writes it.
        /// </summary>
        private static uint GetPivotCacheId(XLPivotCache cache, WorkbookPart workbookPart, SaveContext context)
        {
            if (context.PivotCacheIds.TryGetValue(cache, out var newId))
                return newId;

            if (GetPart(workbookPart, cache)?.PivotCacheDefinition is { } definition && PivotCachesWithoutWorksheet.GetPivotCacheId(definition) is > 0 and var id)
                return id;

            var usedIds = PivotCachesWithoutWorksheet.GetPivotCacheIds(workbookPart);
            usedIds.UnionWith(context.PivotCacheIds.Values);
            newId = 1;
            while (usedIds.Contains(newId))
                newId++;

            context.PivotCacheIds.Add(cache, newId);
            return newId;
        }

        private static PivotTableCacheDefinitionPart? GetPart(WorkbookPart workbookPart, XLPivotCache cache)
        {
            return cache.WorkbookCacheRelId is { } relId && workbookPart.TryGetPartById(relId, out var part) ? part as PivotTableCacheDefinitionPart : null;
        }

        /// <summary>
        /// Read the same references as <see cref="GetReferences(OpenXmlElement?)"/>. If the cache has references, also read the items
        /// of the slicer or the state of the timeline.
        /// </summary>
        private static (string? SourceName, List<OpenXmlElement> References, OpenXmlElement? State) ReadCache(OpenXmlPart cachePart)
        {
            using var reader = new OpenXmlPartReader(cachePart);
            if (!reader.Read())
                return (null, [], null);

            var sourceName = XStringConvert.Decode(reader.Attributes.FirstOrDefault(attribute => attribute.LocalName == "sourceName").Value);
            var references = new List<OpenXmlElement>();
            OpenXmlElement? state = null;
            for (var hasElement = reader.ReadFirstChild(); hasElement && state is null; hasElement = reader.ReadNextSibling())
            {
                if (reader.ElementType == typeof(X14.SlicerCachePivotTables) || reader.ElementType == typeof(X15.TimelineCachePivotTables))
                    references.AddRange(GetReferencesOfList(reader.LoadCurrentElement()!));
                else if (references.Count > 0 && (reader.ElementType == typeof(X14.SlicerCacheData) || reader.ElementType == typeof(X15.TimelineState)))
                    state = reader.LoadCurrentElement();
            }

            return (sourceName, references, state);
        }

        /// <summary>
        /// Get the references that can have a pivot table of a worksheet. The extension list of a slicer cache can have a second
        /// list. It has only the pivot tables that are not on a worksheet, and their sheet ids have no meaning.
        /// </summary>
        private static List<OpenXmlElement> GetReferences(OpenXmlElement? cacheDefinition)
        {
            return cacheDefinition?.ChildElements.SelectMany(GetReferencesOfList).ToList() ?? [];
        }

        private static List<OpenXmlElement> GetReferencesOfList(OpenXmlElement list)
        {
            return list is X14.SlicerCachePivotTables or X15.TimelineCachePivotTables ? list.ChildElements.Where(IsReference).ToList() : [];
        }

        private static bool IsReference(OpenXmlElement element) => element is X14.SlicerCachePivotTable or X15.TimelineCachePivotTable;

        private static Key? GetKey(string cacheRelId, OpenXmlElement reference)
        {
            var (sheetId, name) = reference switch
            {
                X14.SlicerCachePivotTable slicerReference => (slicerReference.TabId, slicerReference.Name?.Value),
                X15.TimelineCachePivotTable timelineReference => (timelineReference.TabId, timelineReference.Name?.Value),
                _ => (null, null)
            };

            // An invalid number in a file has no value.
            return sheetId is { HasValue: true, Value: var id } && XStringConvert.Decode(name) is { } text ? new Key(cacheRelId, id, text.ToUpperInvariant()) : null;
        }

        private static void SetName(OpenXmlElement reference, string name)
        {
            if (reference is X14.SlicerCachePivotTable slicerReference)
                slicerReference.Name = name;
            else
                ((X15.TimelineCachePivotTable)reference).Name = name;
        }

        /// <param name="PivotTable">The pivot table of the reference.</param>
        /// <param name="Name">The name of the pivot table at the time when the reference got its name.</param>
        /// <param name="LoadedCache">The cache of the pivot table at the load.</param>
        private sealed record Link(XLPivotTable PivotTable, string Name, XLPivotCache LoadedCache)
        {
            /// <summary>
            /// The reference, if a save deleted it. A successful save deletes the link too.
            /// </summary>
            internal OpenXmlElement? DeletedReference { get; init; }
        }

        /// <param name="CacheRelId">The relationship id of the cache part.</param>
        /// <param name="SheetId">The id of the sheet in the reference.</param>
        /// <param name="Name">The name in the reference in upper case.</param>
        private readonly record struct Key(string CacheRelId, uint SheetId, string Name);
    }
}
