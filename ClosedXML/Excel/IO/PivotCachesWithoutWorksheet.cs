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
    ///   <item>The lists in the extension list of the workbook. <c>x14:pivotCaches</c> has the caches of OLAP slicers,
    ///     <c>x15:timelineCachePivotCaches</c> has the caches of timelines, and <c>x15:pivotCaches</c> has the caches of pivot
    ///     tables that are not on a worksheet.</item>
    ///   <item>The pivot tables that are not on a worksheet. Their parts belong to the workbook part.</item>
    ///   <item>The slicer caches and the timeline caches. They have the <c>pivotCacheId</c> from the extension list of the
    ///     pivot cache.</item>
    /// </list>
    /// </summary>
    internal sealed class PivotCachesWithoutWorksheet
    {
        private readonly HashSet<string> _relIds;
        private readonly Dictionary<string, uint> _cacheIds;
        private readonly HashSet<uint> _reservedCacheIds;

        private PivotCachesWithoutWorksheet(HashSet<string> relIds, Dictionary<string, uint> cacheIds, HashSet<uint> reservedCacheIds)
        {
            _relIds = relIds;
            _cacheIds = cacheIds;
            _reservedCacheIds = reservedCacheIds;
        }

        /// <summary>
        /// Find the caches. An entry of a slicer list or a timeline list goes together with the last slicer cache or timeline cache
        /// that uses it.
        /// </summary>
        internal static PivotCachesWithoutWorksheet Find(WorkbookPart workbookPart, Workbook workbook, SaveContext context)
        {
            var pivotCacheParts = workbookPart.GetPartsOfType<PivotTableCacheDefinitionPart>().ToDictionary(part => workbookPart.GetIdOfPart(part));
            var slicerCaches = workbookPart.GetPartsOfType<SlicerCachePart>().ToLookup(part => context.SlicerCachesToDelete.Contains(part), part => GetPivotCacheId(part.SlicerCacheDefinition));
            var timelineCaches = workbookPart.GetPartsOfType<TimeLineCachePart>().ToLookup(part => context.TimelineCachesToDelete.Contains(part), part => GetPivotCacheId(part.TimelineCacheDefinition));
            var usedIds = slicerCaches[false].Concat(timelineCaches[false]).OfType<uint>().ToHashSet();
            var extensionList = workbook.GetFirstChild<WorkbookExtensionList>();
            if (extensionList is not null)
            {
                DeleteUnusedEntries<X14.PivotCaches>(slicerCaches);
                DeleteUnusedEntries<X15.TimelineCachePivotCaches>(timelineCaches);
            }

            var extensionEntries = extensionList?.Descendants<PivotCache>().ToList() ?? [];
            var relIds = extensionEntries.Select(entry => entry.Id?.Value).OfType<string>().Where(pivotCacheParts.ContainsKey).ToHashSet();
            var partsOfPivotTables = workbookPart.GetPartsOfType<PivotTablePart>().Select(part => part.PivotTableCacheDefinitionPart).ToHashSet();
            foreach (var (relId, part) in pivotCacheParts)
            {
                if (partsOfPivotTables.Contains(part) || (usedIds.Count > 0 && GetId(part) is { } id && usedIds.Contains(id)))
                    relIds.Add(relId);
            }

            var cacheIds = new Dictionary<string, uint>();
            foreach (var entry in extensionEntries.Concat(workbook.PivotCaches?.Elements<PivotCache>() ?? []))
            {
                if (entry.Id?.Value is { } relId && entry.CacheId?.Value is { } cacheId && relIds.Contains(relId))
                    cacheIds.TryAdd(relId, cacheId);
            }

            var reservedCacheIds = extensionEntries.Select(entry => entry.CacheId?.Value).OfType<uint>().Concat(cacheIds.Values).ToHashSet();
            return new PivotCachesWithoutWorksheet(relIds, cacheIds, reservedCacheIds);

            void DeleteUnusedEntries<TList>(ILookup<bool, uint?> caches)
                where TList : OpenXmlElement
            {
                var unusedIds = caches[true].Except(caches[false]).OfType<uint>().ToHashSet();
                if (unusedIds.Count > 0)
                    TableSlicerWriter.DeleteReferences<PivotCache>(extensionList, entry => entry.Parent is TList && IsUnused(entry, unusedIds));
            }

            bool IsUnused(PivotCache entry, HashSet<uint> unusedIds)
            {
                return entry.Id?.Value is { } relId && pivotCacheParts.TryGetValue(relId, out var part) && GetId(part) is { } id && unusedIds.Contains(id);
            }

            static uint? GetId(PivotTableCacheDefinitionPart part)
            {
                return part.PivotCacheDefinition?.GetFirstChild<PivotCacheDefinitionExtensionList>()?.Descendants<X14.PivotCacheDefinition>().FirstOrDefault()?.PivotCacheId?.Value;
            }
        }

        /// <summary>
        /// Does something outside of the worksheets use the cache?
        /// </summary>
        internal bool Contains(string relId) => _relIds.Contains(relId);

        /// <summary>
        /// Get the cache id of a cache on the list of the workbook. A cache with a user outside of the worksheets keeps its id. The
        /// other caches get the next free id.
        /// </summary>
        internal uint GetCacheId(string? relId, SaveContext context)
        {
            if (relId is not null && _cacheIds.TryGetValue(relId, out var cacheId))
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
                if (id is not null)
                    return id.Value;
            }

            return null;
        }
    }
}
