using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static ClosedXML.Excel.XLWorkbook;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The pivot caches of a package that something outside of the worksheets uses. The workbook does not have these users, so a
    /// save must keep the parts of the caches and their ids. The users are:
    /// <list type="bullet">
    ///   <item>The list <c>x14:pivotCaches</c> in the extension list of the workbook. It has the caches of OLAP slicers.</item>
    ///   <item>The list <c>x15:timelineCachePivotCaches</c>. It has the caches of timelines.</item>
    ///   <item>The list <c>x15:pivotCaches</c>. It has the caches of pivot tables that are not on a worksheet.</item>
    ///   <item>The pivot tables that are not on a worksheet. Their parts belong to the workbook part.</item>
    ///   <item>The slicer caches and the timeline caches. They have the <c>pivotCacheId</c> from the extension list of the
    ///     pivot cache.</item>
    /// </list>
    /// </summary>
    internal sealed class PivotCachesWithoutWorksheet
    {
        private readonly HashSet<OpenXmlPart> _parts;
        private readonly Dictionary<OpenXmlPart, uint> _requiredCacheIds;
        private readonly HashSet<uint> _reservedCacheIds;
        private readonly HashSet<uint> _usedCacheIds;

        private PivotCachesWithoutWorksheet(HashSet<OpenXmlPart> parts, Dictionary<OpenXmlPart, uint> requiredCacheIds, HashSet<uint> reservedCacheIds, HashSet<uint> usedCacheIds)
        {
            _parts = parts;
            _requiredCacheIds = requiredCacheIds;
            _reservedCacheIds = reservedCacheIds;
            _usedCacheIds = usedCacheIds;
        }

        /// <summary>
        /// Find the caches. An entry of a slicer list or a timeline list goes together with the last slicer cache or timeline cache
        /// that uses it. If the pivot cache has a different user, its only entry stays.
        /// </summary>
        /// <param name="workbookPart">The workbook part. It can have more than one relationship to a cache part.</param>
        /// <param name="workbook">The root element of the workbook part.</param>
        /// <param name="worksheetCacheParts">The parts of the caches that a pivot table on a worksheet uses.</param>
        /// <param name="context">The context of the save.</param>
        internal static PivotCachesWithoutWorksheet Find(WorkbookPart workbookPart, Workbook workbook, IReadOnlySet<OpenXmlPart> worksheetCacheParts, SaveContext context)
        {
            var cacheParts = workbookPart.Parts
                .Where(part => part.OpenXmlPart is PivotTableCacheDefinitionPart)
                .ToDictionary(part => part.RelationshipId, part => (PivotTableCacheDefinitionPart)part.OpenXmlPart);
            var slicerCaches = workbookPart.GetPartsOfType<SlicerCachePart>().ToLookup(part => context.SlicerCachesToDelete.Contains(part), part => GetPivotCacheId(part.SlicerCacheDefinition));
            var timelineCaches = workbookPart.GetPartsOfType<TimeLineCachePart>().ToLookup(part => context.TimelineCachesToDelete.Contains(part), part => GetPivotCacheId(part.TimelineCacheDefinition));
            var usedIds = slicerCaches[false].Concat(timelineCaches[false]).OfType<uint>().ToHashSet();
            var requiredCacheIds = new Dictionary<OpenXmlPart, uint>();
            var parts = new HashSet<OpenXmlPart>();
            foreach (var pivotTablePart in workbookPart.GetPartsOfType<PivotTablePart>())
            {
                if (pivotTablePart.PivotTableCacheDefinitionPart is { } part)
                    AddRequired(part, pivotTablePart.PivotTableDefinition?.CacheId);
            }

            var extensionList = workbook.GetFirstChild<WorkbookExtensionList>();
            if (extensionList is not null)
            {
                DeleteUnusedEntries<X14.PivotCaches>(slicerCaches);
                DeleteUnusedEntries<X15.TimelineCachePivotCaches>(timelineCaches);
            }

            var reservedCacheIds = new HashSet<uint>();
            foreach (var entry in extensionList?.Descendants<PivotCache>() ?? [])
            {
                if (entry.CacheId?.Value is { } cacheId)
                    reservedCacheIds.Add(cacheId);

                if (GetPart(entry) is { } part)
                    AddRequired(part, entry.CacheId);
            }

            if (usedIds.Count > 0)
                parts.UnionWith(cacheParts.Values.Where(part => GetId(part) is { } id && usedIds.Contains(id)));

            // The entry of a cache that no worksheet uses stays in the list of the workbook.
            var usedCacheIds = (workbook.PivotCaches?.Elements<PivotCache>() ?? [])
                .Where(entry => GetPart(entry) is { } part && parts.Contains(part) && !worksheetCacheParts.Contains(part))
                .Select(entry => entry.CacheId?.Value)
                .OfType<uint>()
                .ToHashSet();
            reservedCacheIds.UnionWith(requiredCacheIds.Values);
            reservedCacheIds.UnionWith(usedCacheIds);
            return new PivotCachesWithoutWorksheet(parts, requiredCacheIds, reservedCacheIds, usedCacheIds);

            void AddRequired(PivotTableCacheDefinitionPart part, UInt32Value? cacheId)
            {
                parts.Add(part);
                if (cacheId is not null)
                    requiredCacheIds.TryAdd(part, cacheId.Value);
            }

            void DeleteUnusedEntries<TList>(ILookup<bool, uint?> caches)
                where TList : OpenXmlElement
            {
                var unusedIds = caches[true].Except(caches[false]).OfType<uint>().ToHashSet();
                if (unusedIds.Count > 0)
                    TableSlicerWriter.DeleteReferences<PivotCache>(extensionList, entry => entry.Parent is TList && IsUnused<TList>(entry, unusedIds));
            }

            bool IsUnused<TList>(PivotCache entry, HashSet<uint> unusedIds)
            {
                if (GetPart(entry) is not { } part || GetId(part) is not { } id || !unusedIds.Contains(id))
                    return false;

                var hasDifferentUser = parts.Contains(part) || usedIds.Contains(id);
                return !hasDifferentUser || workbook.Descendants<PivotCache>().Any(other => other.Parent is not TList && GetPart(other) == part);
            }

            PivotTableCacheDefinitionPart? GetPart(PivotCache entry)
            {
                return entry.Id?.Value is { } relId ? cacheParts.GetValueOrDefault(relId) : null;
            }

            static uint? GetId(PivotTableCacheDefinitionPart part)
            {
                return part.PivotCacheDefinition is { } definition ? GetPivotCacheId(definition) : null;
            }
        }

        /// <summary>
        /// Get the extension of the pivot cache that has the <c>pivotCacheId</c>.
        /// </summary>
        internal static X14.PivotCacheDefinition? GetExtension(PivotCacheDefinition definition)
        {
            return definition.GetFirstChild<PivotCacheDefinitionExtensionList>()?.Descendants<X14.PivotCacheDefinition>().FirstOrDefault();
        }

        /// <summary>
        /// Get the <c>pivotCacheId</c> of a pivot cache. An invalid number in a file has no value.
        /// </summary>
        internal static uint? GetPivotCacheId(PivotCacheDefinition definition)
        {
            return GetExtension(definition)?.PivotCacheId is { HasValue: true, Value: var id } ? id : null;
        }

        /// <summary>
        /// Get each <c>pivotCacheId</c> of the package: the ids of the pivot caches, the slicers and the timelines.
        /// </summary>
        internal static HashSet<uint> GetPivotCacheIds(WorkbookPart workbookPart)
        {
            return workbookPart.PivotTableCacheDefinitionParts.Select(part => part.PivotCacheDefinition is { } definition ? GetPivotCacheId(definition) : null)
                .Concat(workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => GetPivotCacheId(part.SlicerCacheDefinition)))
                .Concat(workbookPart.GetPartsOfType<TimeLineCachePart>().Select(part => GetPivotCacheId(part.TimelineCacheDefinition)))
                .OfType<uint>()
                .ToHashSet();
        }

        /// <summary>
        /// Does something outside of the worksheets use the cache?
        /// </summary>
        internal bool Contains(OpenXmlPart part) => _parts.Contains(part);

        /// <summary>
        /// Get the cache id of a worksheet cache on the list of the workbook. If an entry of an extension list or a pivot table
        /// without a worksheet has the id of the cache, the cache keeps the id. The other caches get the next free id. A file can
        /// have one id for two caches. Then only one of them keeps it.
        /// </summary>
        internal uint GetCacheId(OpenXmlPart part, SaveContext context)
        {
            if (_requiredCacheIds.TryGetValue(part, out var cacheId) && _usedCacheIds.Add(cacheId))
                return cacheId;

            while (_reservedCacheIds.Contains(context.PivotSourceCacheId))
                context.PivotSourceCacheId++;

            return context.PivotSourceCacheId++;
        }

        private static uint? GetPivotCacheId(OpenXmlElement? cacheDefinition)
        {
            foreach (var element in cacheDefinition?.Descendants() ?? [])
            {
                var id = element switch
                {
                    X14.TabularSlicerCache tabular => tabular.PivotCacheId,
                    X14.OlapSlicerCache olap => olap.PivotCacheId,
                    X15.TimelineState state => state.PivotCacheId,
                    _ => null
                };
                if (id is { HasValue: true, Value: var value })
                    return value;
            }

            return null;
        }
    }
}
