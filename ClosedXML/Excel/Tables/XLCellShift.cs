using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// An insert or a delete of cells that moves other cells of the sheet.
    /// </summary>
    /// <param name="Sheet">The sheet of the change.</param>
    /// <param name="Area">The inserted or the deleted area.</param>
    /// <param name="IsInsert"><c>true</c> for an insert, <c>false</c> for a delete.</param>
    /// <param name="IsRowShift"><c>true</c> if cells move down or up, <c>false</c> if they move right or left.</param>
    internal readonly record struct XLCellShift(XLWorksheet Sheet, Area Area, bool IsInsert, bool IsRowShift)
    {
        /// <summary>
        /// Get the new place of an area in the same sheet. An area stays the same if only a part of it moves.
        /// </summary>
        /// <returns>The new area, or <c>null</c> if the sheet does not have the cells after the change.</returns>
        internal Area? Apply(Area area)
        {
            Area? shifted;
            var isShifted = (IsInsert, IsRowShift) switch
            {
                (true, true) => area.TryInsertAreaAndShiftDown(Area, out shifted),
                (true, false) => area.TryInsertAreaAndShiftRight(Area, out shifted),
                (false, true) => area.TryDeleteAreaAndShiftUp(Area, out shifted),
                (false, false) => area.TryDeleteAreaAndShiftLeft(Area, out shifted),
            };
            return isShifted ? shifted : area;
        }

        /// <summary>
        /// Get the new place of a range object. A delete of only some of its columns or rows does not change it, but
        /// <see cref="Apply"/> removes them from an area.
        /// </summary>
        /// <returns>The new area, or <c>null</c> if the sheet does not have the cells after the change.</returns>
        internal Area? MoveRange(Area area) => MovesFullWidthOf(area) ? Apply(area) : area;

        /// <summary>
        /// The deleted cells or the new cells, and all cells after them that the change can move.
        /// </summary>
        internal Area MovedArea => IsRowShift
            ? new Area(Area.TopRow, Area.LeftColumn, XLHelper.MaxRowNumber, Area.RightColumn)
            : new Area(Area.TopRow, Area.LeftColumn, Area.BottomRow, XLHelper.MaxColumnNumber);

        /// <summary>
        /// Does the change move or remove cells in each column of the area, or in each row for a shift to the right or to the
        /// left? If not, it moves only a part of the area.
        /// </summary>
        internal bool MovesFullWidthOf(Area area)
        {
            return IsRowShift
                ? Area.LeftColumn <= area.LeftColumn && Area.RightColumn >= area.RightColumn
                : Area.TopRow <= area.TopRow && Area.BottomRow >= area.BottomRow;
        }

        /// <summary>
        /// Create a visitor that changes the references of a formula.
        /// </summary>
        internal CopyVisitor CreateVisitor()
        {
            var sheetArea = new SheetArea(Sheet.Name, Area);
            return IsInsert
                ? new ReferenceShiftOnInsertRefModVisitor(sheetArea, IsRowShift)
                : new ReferenceShiftOnDeleteRefModVisitor(sheetArea, IsRowShift ? XLShiftDeletedCells.ShiftCellsUp : XLShiftDeletedCells.ShiftCellsLeft);
        }
    }
}
