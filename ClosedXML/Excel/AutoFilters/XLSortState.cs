using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.Formatting;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The sort state of a file. An autofilter can only sort by the values of one column, but the sort state of a file can
    /// have more conditions and other conditions. Thus the save writes the element of the file. A sheet can have a sort state
    /// without an autofilter.
    /// </summary>
    internal sealed class XLSortState
    {
        private const string ReferenceName = "ref";

        private readonly XLLoadedElement _loaded;

        private XLSortState(XLLoadedElement loaded, bool isInTable)
        {
            _loaded = loaded;
            IsInTable = isInTable;
        }

        /// <summary>
        /// The formats with the colors of the conditions.
        /// </summary>
        internal IEnumerable<XLDxfValue> Formats => _loaded.Formats;

        /// <summary>
        /// Is the element a child of the table? If not, it is a child of the autofilter or of the worksheet.
        /// </summary>
        internal bool IsInTable { get; }

        /// <summary>
        /// The first row of the sorted cells.
        /// </summary>
        internal int FirstRow => Area.TopRow;

        /// <summary>
        /// The sorted cells.
        /// </summary>
        internal Area Area => GetArea(Element);

        /// <summary>
        /// The area and the direction of the first condition.
        /// </summary>
        internal (Area Area, XLSortOrder Order)? FirstCondition
        {
            get
            {
                // The condition of a new version of Excel is in an alternate content element.
                if (Element.Descendants().FirstOrDefault(IsCondition) is not { } condition)
                    return null;

                var isDescending = XLLoadedElement.GetAttribute(condition, "descending") is "1" or "true";
                return (GetArea(condition), isDescending ? XLSortOrder.Descending : XLSortOrder.Ascending);
            }
        }

        private OpenXmlElement Element => _loaded.Element;

        /// <summary>
        /// Try to load the sort state of a file.
        /// </summary>
        /// <returns><c>false</c> if a reference is not valid or a format does not exist.</returns>
        internal static bool TryLoad(SortState element, bool isInTable, XLWorkbookStyles styles, [NotNullWhen(true)] out XLSortState? sortState)
        {
            sortState = null;
            if (!XLLoadedElement.TryLoad(element, styles, out var loaded))
                return false;

            foreach (var item in loaded.Element.Descendants().Prepend(loaded.Element))
            {
                if (XLLoadedElement.GetAttribute(item, ReferenceName) is not { } reference)
                {
                    if (item == loaded.Element || IsCondition(item))
                        return false;

                    continue;
                }

                if (Excel.Area.TryParse(reference, out _))
                    continue;

                // Excel does not write an absolute reference or a reference to whole columns, but other programs do.
                if (!XLHelper.IsValidRangeAddress(reference))
                    return false;

                var area = Excel.Area.FromRangeAddress(new XLRangeAddress(null, reference));
                XLLoadedElement.SetAttribute(item, ReferenceName, area.ToString());
            }

            sortState = new XLSortState(loaded, isInTable);
            return true;
        }

        /// <summary>
        /// Copy the sort state for a different workbook.
        /// </summary>
        internal XLSortState Copy(XLWorkbookStyles styles) => new(_loaded.Copy(styles), IsInTable);

        /// <summary>
        /// Create the element for the save.
        /// </summary>
        internal OpenXmlElement ToElement(XLWorkbook.SaveContext context) => _loaded.ToElement(context);

        /// <summary>
        /// Does the new range of the filter have all cells of the references that the old range had? The sort state of a file
        /// can also have cells outside of the filter.
        /// </summary>
        internal bool IsKept(Area oldFilterArea, Area newFilterArea)
        {
            return GetItemsWithArea().Select(GetArea).All(area =>
            {
                // A filter with only the header row has no sorted cells, but it has their columns.
                var filterCells = area.Intersect(oldFilterArea) ??
                                  new Area(oldFilterArea.TopRow, area.LeftColumn, oldFilterArea.TopRow, area.RightColumn).Intersect(oldFilterArea);
                return filterCells is not { } cells || newFilterArea.Covers(cells);
            });
        }

        internal bool Intersects(Area area) => Area.Intersects(area);

        /// <summary>
        /// Move the references of a sort state without an autofilter with their cells. The references stay the same if only
        /// a part of the sorted cells moves.
        /// </summary>
        /// <param name="shift">The insert or the delete of cells.</param>
        /// <returns><c>false</c> if the change removes all sorted cells or all conditions.</returns>
        internal bool TryShift(XLCellShift shift) => !shift.MovesFullWidthOf(Area) || TryShift(shift, Area, hasHeaderRow: false);

        /// <summary>
        /// Move the references with their cells. Remove the conditions that lose all cells of the filter.
        /// </summary>
        /// <param name="shift">The insert or the delete of cells.</param>
        /// <param name="filterArea">The area of the filter before the change.</param>
        /// <param name="hasHeaderRow">Does the first row of the filter have the headers?</param>
        /// <returns><c>false</c> if the change removes all sorted cells of the filter or all conditions.</returns>
        internal bool TryShift(XLCellShift shift, Area filterArea, bool hasHeaderRow)
        {
            var isConditionRemoved = false;
            foreach (var item in GetItemsWithArea().ToList())
            {
                if (Shift(GetArea(item), shift, filterArea, hasHeaderRow, isCondition: item != Element) is { } area)
                {
                    XLLoadedElement.SetAttribute(item, ReferenceName, area.ToString());
                    continue;
                }

                if (item == Element)
                    return false;

                // The element of the condition can be in an alternate content element or in an extension.
                item.Ancestors().Prepend(item).FirstOrDefault(e => e.Parent == Element)?.Remove();
                isConditionRemoved = true;
            }

            return !isConditionRemoved || FirstCondition is not null;
        }

        /// <summary>
        /// Move the cells of a reference. If the change moves only the cells of the filter, the new reference does not have
        /// the cells outside of the filter.
        /// </summary>
        /// <returns><c>null</c> if the filter loses all cells of the reference.</returns>
        private static Area? Shift(Area area, XLCellShift shift, Area filterArea, bool hasHeaderRow, bool isCondition)
        {
            var isPartial = shift.IsRowShift
                ? shift.Area.LeftColumn > area.LeftColumn || shift.Area.RightColumn < area.RightColumn
                : shift.Area.TopRow > area.TopRow || shift.Area.BottomRow < area.BottomRow;

            if (area.Intersect(filterArea) is { } filterCells)
            {
                // A reference with only the header cell of its column is valid.
                var hasHeaderCell = hasHeaderRow && filterCells.TopRow == filterArea.TopRow;
                var sortedCells = hasHeaderCell && filterCells.Height > 1 ? filterCells.SliceFromBottom(filterCells.Height - 1) : filterCells;
                if (shift.Apply(sortedCells) is null)
                    return null;

                var newFilterCells = shift.Apply(filterCells);
                return isPartial && newFilterCells != filterCells ? newFilterCells : shift.Apply(area);
            }

            // The sorted cells are below the filter. If only the header cells move, the sorted cells are in other columns.
            // A condition of a column outside of the filter is not valid after a move of the filter.
            var headerCells = new Area(filterArea.TopRow, area.LeftColumn, filterArea.TopRow, area.RightColumn).Intersect(filterArea) ?? filterArea;
            var isHeaderMoved = shift.Apply(headerCells) != headerCells;
            return isPartial && isHeaderMoved && (isCondition || shift.IsRowShift) ? null : shift.Apply(area);
        }

        private IEnumerable<OpenXmlElement> GetItemsWithArea()
        {
            return Element.Descendants().Prepend(Element).Where(static item => XLLoadedElement.GetAttribute(item, ReferenceName) is not null);
        }

        private static bool IsCondition(OpenXmlElement element) => element.LocalName == "sortCondition";

        private static Area GetArea(OpenXmlElement element) => Excel.Area.Parse(XLLoadedElement.GetAttribute(element, ReferenceName)!);
    }
}
