using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    internal class XLPivotTables : IXLPivotTables, IEnumerable<XLPivotTable>, ISheetListener
    {
        private readonly Dictionary<String, XLPivotTable> _pivotTables = new(StringComparer.OrdinalIgnoreCase);

        public XLPivotTables(XLWorksheet worksheet)
        {
            Worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
            Deletes = new XLDeleteCollector(ApplyDeletes);
        }

        internal XLWorksheet Worksheet { get; }

        /// <summary>
        /// The deletes of cells that move the pivot tables.
        /// </summary>
        internal XLDeleteCollector Deletes { get; }

        public void Add(XLPivotTable pivotTable)
        {
            var pivotCache = pivotTable.PivotCache;
            if (!pivotCache.FieldNames.Any())
                pivotCache.Refresh();

            _pivotTables.Add(pivotTable.Name, pivotTable);
        }

        public IXLPivotTable Add(string name, IXLCell targetCell, IXLPivotCache pivotCache)
        {
            var ownCache = Worksheet.Workbook.PivotCachesInternal.GetOrCopy((XLPivotCache)pivotCache);
            var pivotTable = new XLPivotTable(Worksheet, ownCache)
            {
                Name = name,
                Area = new Area(Point.FromAddress(targetCell.Address)),
            };
            Add(pivotTable);
            pivotTable.UpdateCacheFields(Array.Empty<string>());
            return pivotTable;
        }

        public IXLPivotTable Add(string name, IXLCell targetCell, IXLRange range)
        {
            var area = SheetArea.From(range);
            var pivotCaches = Worksheet.Workbook.PivotCachesInternal;
            var existingPivotCache = pivotCaches.Find(area);
            var pivotCache = existingPivotCache ?? pivotCaches.Add(area);
            return Add(name, targetCell, pivotCache);
        }

        public IXLPivotTable Add(string name, IXLCell targetCell, IXLTable table)
        {
            return Add(name, targetCell, (IXLRange)table);
        }

        public Boolean Contains(String name)
        {
            return _pivotTables.ContainsKey(name);
        }

        public void Delete(String name)
        {
            _pivotTables.Remove(name);
        }

        public void DeleteAll()
        {
            _pivotTables.Clear();
        }

        IXLPivotTable IXLPivotTables.PivotTable(String name)
        {
            return PivotTable(name);
        }

        IEnumerator<IXLPivotTable> IEnumerable<IXLPivotTable>.GetEnumerator()
        {
            return GetEnumerator();
        }

        IEnumerator<XLPivotTable> IEnumerable<XLPivotTable>.GetEnumerator()
        {
            return GetEnumerator();
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        public Dictionary<string, XLPivotTable>.ValueCollection.Enumerator GetEnumerator()
        {
            return _pivotTables.Values.GetEnumerator();
        }

        #region ISheetListener

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            Move(
                pivotTable => pivotTable.GetOffsetOfInsertAbove(insertedArea),
                new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), true));
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            Move(
                pivotTable => pivotTable.GetOffsetOfInsertBefore(insertedArea),
                new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), false));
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

        private void ApplyDeletes(IReadOnlyList<XLCellDelete> deletes)
        {
            foreach (var delete in deletes)
            {
                var shift = delete.MovesCellsUp ? XLShiftDeletedCells.ShiftCellsUp : XLShiftDeletedCells.ShiftCellsLeft;
                Move(
                    pivotTable => delete.MovesCellsUp
                        ? pivotTable.GetOffsetOfDeleteAbove(delete.Area)
                        : pivotTable.GetOffsetOfDeleteBefore(delete.Area),
                    new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(delete.Sheet.Name, delete.Area), shift));
            }
        }

        /// <summary>
        /// Move the pivot tables. Excel can't open a file with one pivot table on top of a different one. Thus a pivot table
        /// stays at its place if the move puts it on top of a different one.
        /// </summary>
        /// <param name="getOffset">Get the move of a pivot table.</param>
        /// <param name="shift">The insert or the delete, for the formulas of the conditional formats.</param>
        private void Move(Func<XLPivotTable, (int Rows, int Columns)> getOffset, CopyVisitor shift)
        {
            var moves = new Dictionary<XLPivotTable, (int Rows, int Columns)>();
            foreach (var pivotTable in _pivotTables.Values)
            {
                var offset = getOffset(pivotTable);
                if (offset != default)
                    moves.Add(pivotTable, offset);
            }

            // A pivot table that stays can block a different one. Remove all blocked moves of a step together, because the
            // order of the pivot tables must not change the result.
            List<XLPivotTable> blocked;
            do
            {
                blocked = moves.Keys.Where(IsBlocked).ToList();
                foreach (var pivotTable in blocked)
                    moves.Remove(pivotTable);
            } while (blocked.Count > 0);

            // Several elements of the pivot tables can use the same format, but the format must move only one time.
            var movedFormats = new HashSet<XLConditionalFormat>();
            foreach (var (pivotTable, offset) in moves)
                pivotTable.Move(offset.Rows, offset.Columns, shift, movedFormats);

            // A formula of a pivot table that stays can refer to cells that move.
            foreach (var pivotTable in _pivotTables.Values.Where(pivotTable => !moves.ContainsKey(pivotTable)))
                pivotTable.Move(0, 0, shift, movedFormats);

            bool IsBlocked(XLPivotTable pivotTable)
            {
                var oldArea = pivotTable.GetAreaWithFilters();
                var newArea = GetNewArea(pivotTable);
                return _pivotTables.Values.Any(other =>
                    other != pivotTable &&
                    newArea.Intersect(GetNewArea(other)) is not null &&
                    oldArea.Intersect(other.GetAreaWithFilters()) is null);
            }

            Area GetNewArea(XLPivotTable pivotTable)
            {
                var (rows, columns) = moves.GetValueOrDefault(pivotTable);
                return pivotTable.GetAreaWithFilters(rows, columns);
            }
        }

        internal void Add(String name, IXLPivotTable pivotTable)
        {
            _pivotTables.Add(name, (XLPivotTable)pivotTable);
        }

        /// <inheritdoc cref="IXLPivotTables.PivotTable"/>
        internal XLPivotTable PivotTable(String name)
        {
            return _pivotTables[name];
        }
    }
}
