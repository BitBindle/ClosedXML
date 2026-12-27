using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;

namespace ClosedXML.Excel
{
    internal class XLPivotCaches : IXLPivotCaches, IEnumerable<XLPivotCache>, ISheetListener, IWorkbookListener
    {
        private readonly XLWorkbook _workbook;
        private readonly List<XLPivotCache> _caches = new();

        public XLPivotCaches(XLWorkbook workbook)
        {
            _workbook = workbook;
            Deletes = new XLDeleteCollector(ApplyDeletes);
        }

        /// <summary>
        /// The deletes of cells that change the source areas.
        /// </summary>
        internal XLDeleteCollector Deletes { get; }

        IXLPivotCache IXLPivotCaches.Add(IXLRange range) => Add(SheetArea.From(range));

        IEnumerator<IXLPivotCache> IEnumerable<IXLPivotCache>.GetEnumerator() => GetEnumerator();

        IEnumerator<XLPivotCache> IEnumerable<XLPivotCache>.GetEnumerator() => GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        public List<XLPivotCache>.Enumerator GetEnumerator() => _caches.GetEnumerator();

        internal XLPivotCache Add(SheetArea area)
        {
            var source = _workbook.TryGetTable(area, out var table)
                ? new XLPivotSourceReference(table.Name)
                : new XLPivotSourceReference(area);

            var newPivotCache = new XLPivotCache(source, _workbook);
            newPivotCache.Refresh();
            _caches.Add(newPivotCache);
            return newPivotCache;
        }

        internal XLPivotCache Add(IXLPivotSource source)
        {
            var newPivotCache = new XLPivotCache(source, _workbook);
            _caches.Add(newPivotCache);
            return newPivotCache;
        }

        /// <summary>
        /// Get a cache that belongs to this workbook. A save changes the cache, thus two workbooks can't
        /// share one cache.
        /// </summary>
        /// <returns>The <paramref name="cache"/>, or its copy if it belongs to another workbook.</returns>
        internal XLPivotCache GetOrCopy(XLPivotCache cache)
        {
            if (cache.Workbook == _workbook)
                return cache;

            var copy = cache.CopyTo(_workbook);
            _caches.Add(copy);
            return copy;
        }

        /// <summary>
        /// Call after a rename of a table, or of a defined name with the scope of the workbook.
        /// </summary>
        internal void OnSourceRenamed(string oldName, string newName)
        {
            foreach (var cache in _caches)
            {
                switch (cache.Source)
                {
                    case XLPivotSourceReference { UsesName: true } reference when XLHelper.NameComparer.Equals(reference.Name, oldName):
                        cache.Source = new XLPivotSourceReference(newName);
                        break;

                    case XLPivotSourceConsolidation consolidation:
                        cache.Source = consolidation.ChangeRangeSets(RenameTable);
                        break;
                }
            }

            XLPivotCacheSourceConsolidationRangeSet RenameTable(XLPivotCacheSourceConsolidationRangeSet rangeSet)
            {
                if (rangeSet.RelId is not null || !XLHelper.NameComparer.Equals(rangeSet.TableOrName, oldName))
                    return rangeSet;

                return new XLPivotCacheSourceConsolidationRangeSet { Indexes = rangeSet.Indexes, TableOrName = newName };
            }
        }

        #region IWorkbookListener

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            ChangeSourceAreas(oldSheetName, area => new SheetArea(newSheetName, area));
        }

        void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor)
        {
            // A cache can stay without its source, because it has a copy of the data.
        }

        void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor)
        {
            // The source of a cache is not a 3D reference.
        }

        void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
        {
            // A cache keeps its copy of the names of the fields until the next refresh.
            if (rename is XLNameRename { IsInWorkbookScope: true } nameRename)
                OnSourceRenamed(nameRename.OldName, nameRename.NewName);
        }

        #endregion

        #region ISheetListener

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            // An area of entire columns has all rows of the sheet, so a shift of rows does not change it.
            ShiftSourceAreas(sheet, area => !area.HasFullColumnHeight && area.TryInsertAreaAndShiftDown(insertedArea, out var shifted) ? shifted : null);
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            ShiftSourceAreas(sheet, area => !area.HasFullRowWidth && area.TryInsertAreaAndShiftRight(insertedArea, out var shifted) ? shifted : null);
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            Deletes.Add(new XLCellDelete(sheet, deletedArea, false));
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            Deletes.Add(new XLCellDelete(sheet, deletedArea, true));
        }

        #endregion

        private void ShiftSourceAreas(XLWorksheet sheet, Func<Area, Area?> shift)
        {
            // A shift of only a part of the area has no new area. The source then stays the same.
            ChangeSourceAreas(sheet.Name, area => new SheetArea(sheet.Name, shift(area) ?? area));
        }

        private void ApplyDeletes(IReadOnlyList<XLCellDelete> deletes)
        {
            foreach (var sheetDeletes in deletes.GroupBy(static delete => delete.Sheet))
            {
                var sheetName = sheetDeletes.Key.Name;
                ChangeSourceAreas(sheetName, area => new SheetArea(sheetName, GetAreaAfterDeletes(area, sheetDeletes)));
            }
        }

        private static Area GetAreaAfterDeletes(Area sourceArea, IEnumerable<XLCellDelete> deletes)
        {
            var area = sourceArea;
            foreach (var delete in deletes)
            {
                // A delete that moves only a part of the area does not change the source.
                if (!delete.TryApply(area, out var shifted))
                    continue;

                // If the operation removes the whole source, the source keeps the area from before the operation.
                if (shifted is not { } newArea)
                    return sourceArea;

                area = newArea;
            }

            return area;
        }

        /// <summary>
        /// Change the source areas in one sheet of this workbook. The method doesn't change a source in
        /// another workbook.
        /// </summary>
        private void ChangeSourceAreas(string sheetName, Func<Area, SheetArea> getNewArea)
        {
            foreach (var cache in _caches)
            {
                switch (cache.Source)
                {
                    case XLPivotSourceReference { Area: { } sourceArea } when IsInSheet(sourceArea):
                        cache.Source = new XLPivotSourceReference(getNewArea(sourceArea.Area));
                        break;

                    case XLPivotSourceConsolidation consolidation:
                        cache.Source = consolidation.ChangeRangeSets(ChangeArea);
                        break;
                }
            }

            XLPivotCacheSourceConsolidationRangeSet ChangeArea(XLPivotCacheSourceConsolidationRangeSet rangeSet)
            {
                if (rangeSet.RelId is not null || rangeSet.Area is not { } sourceArea || !IsInSheet(sourceArea))
                    return rangeSet;

                return new XLPivotCacheSourceConsolidationRangeSet { Indexes = rangeSet.Indexes, Area = getNewArea(sourceArea.Area) };
            }

            bool IsInSheet(SheetArea area) => XLHelper.SheetComparer.Equals(area.Name, sheetName);
        }

        /// <summary>
        /// Try to find an existing pivot cache for the passed area. The area
        /// is checked against both types of source references (tables and
        /// ranges) and if area matches, the cache is returned.
        /// </summary>
        internal XLPivotCache? Find(SheetArea area)
        {
            // This method mimics behavior of Excel.
            // If there is a table for the area and there is a cache for the table, return cache for the table.
            if (_workbook.TryGetTable(area, out var table))
            {
                // Table exists, so try to find it and match with the source reference.
                var tableSource = new XLPivotSourceReference(table.Name);
                foreach (var cache in _caches)
                {
                    if (cache.Source.Equals(tableSource))
                        return cache;
                }
            }

            // Try to find a cache with area source.
            var areaSource = new XLPivotSourceReference(area);
            foreach (var cache in _caches)
            {
                if (cache.Source.Equals(areaSource))
                    return cache;
            }

            return null;
        }
    }
}
