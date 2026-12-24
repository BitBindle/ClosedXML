using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    /// <summary>
    /// Collects the deletes of an operation that deletes many rows or columns one by one. The operation then has the same
    /// result as one delete of the full area. Adjacent rows and adjacent columns become one delete.
    /// </summary>
    internal sealed class XLDeleteCollector
    {
        private readonly Action<IReadOnlyList<XLCellDelete>> _apply;
        private readonly List<XLCellDelete> _deletes = new();
        private int _openScopes;

        /// <param name="apply">The method that gets the deletes in the order of the operation.</param>
        internal XLDeleteCollector(Action<IReadOnlyList<XLCellDelete>> apply)
        {
            _apply = apply;
        }

        /// <summary>
        /// Collect the deletes of the parts for the pivot caches and the pivot tables until you dispose the returned object.
        /// </summary>
        internal static IDisposable Begin(IEnumerable<XLRangeBase> parts)
        {
            var sheets = parts.Select(static part => part.Worksheet).Distinct().ToList();
            var collectors = sheets.Select(static sheet => sheet.Workbook).Distinct()
                .Select(static workbook => workbook.PivotCachesInternal.Deletes)
                .Concat(sheets.Select(static sheet => sheet.PivotTables.Deletes))
                .ToList();

            foreach (var collector in collectors)
                collector._openScopes++;

            return new Scope(collectors);
        }

        /// <summary>
        /// Add a delete. Without a scope, the delete has an effect immediately.
        /// </summary>
        internal void Add(XLCellDelete delete)
        {
            if (_deletes.Count > 0 && _deletes[^1].TryCombine(delete, out var combined))
                _deletes[^1] = combined;
            else
                _deletes.Add(delete);

            ApplyWithoutScope();
        }

        private void ApplyWithoutScope()
        {
            if (_openScopes > 0 || _deletes.Count == 0)
                return;

            var deletes = _deletes.ToArray();
            _deletes.Clear();
            _apply(deletes);
        }

        private sealed class Scope : IDisposable
        {
            private List<XLDeleteCollector> _collectors;

            internal Scope(List<XLDeleteCollector> collectors)
            {
                _collectors = collectors;
            }

            public void Dispose()
            {
                // After an exception, the sheet has the deletes before the exception. Thus the method always applies them.
                var collectors = _collectors;
                _collectors = new List<XLDeleteCollector>();
                foreach (var collector in collectors)
                    collector._openScopes--;

                foreach (var collector in collectors)
                    collector.ApplyWithoutScope();
            }
        }
    }

    /// <summary>
    /// A delete of cells in a sheet.
    /// </summary>
    /// <param name="Sheet">The sheet of the cells.</param>
    /// <param name="Area">The deleted area.</param>
    /// <param name="MovesCellsUp"><c>true</c> if the delete moves cells up, <c>false</c> if it moves cells left.</param>
    internal readonly record struct XLCellDelete(XLWorksheet Sheet, Area Area, bool MovesCellsUp)
    {
        /// <summary>
        /// Get the place of an area after the delete.
        /// </summary>
        /// <param name="area">The area in the sheet of the delete.</param>
        /// <param name="shifted">The new area, or <c>null</c> if the delete removes all its cells.</param>
        /// <returns><c>false</c> if the delete moves only a part of the area.</returns>
        internal bool TryApply(Area area, out Area? shifted)
        {
            // An area of entire columns or rows has all lines of the sheet, so the shift does not change it.
            if (MovesCellsUp ? area.HasFullColumnHeight : area.HasFullRowWidth)
            {
                shifted = area;
                return true;
            }

            return MovesCellsUp
                ? area.TryDeleteAreaAndShiftUp(Area, out shifted)
                : area.TryDeleteAreaAndShiftLeft(Area, out shifted);
        }

        /// <summary>
        /// Combine this delete with the next delete, if the next one removes the line before the first line of this one.
        /// </summary>
        internal bool TryCombine(XLCellDelete next, out XLCellDelete combined)
        {
            combined = default;
            if (next.Sheet != Sheet || next.MovesCellsUp != MovesCellsUp)
                return false;

            var isAdjacent = MovesCellsUp
                ? next.Area.BottomRow + 1 == Area.TopRow && next.Area.LeftColumn == Area.LeftColumn && next.Area.RightColumn == Area.RightColumn
                : next.Area.RightColumn + 1 == Area.LeftColumn && next.Area.TopRow == Area.TopRow && next.Area.BottomRow == Area.BottomRow;
            if (!isAdjacent)
                return false;

            combined = this with { Area = new Area(next.Area.TopRow, next.Area.LeftColumn, Area.BottomRow, Area.RightColumn) };
            return true;
        }
    }
}
