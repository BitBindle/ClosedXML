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
    /// have more conditions and other conditions. Thus the save writes the element of the file.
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
        /// Is the element a child of the table? If not, it is a child of the autofilter.
        /// </summary>
        internal bool IsInTable { get; }

        /// <summary>
        /// The first row of the sorted cells.
        /// </summary>
        internal int FirstRow => GetArea(Element).TopRow;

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

                if (Area.TryParse(reference, out _))
                    continue;

                // Excel does not write an absolute reference or a reference to whole columns, but other programs do.
                if (!XLHelper.IsValidRangeAddress(reference))
                    return false;

                var area = Area.FromRangeAddress(new XLRangeAddress(null, reference));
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

        internal bool Intersects(Area area) => GetArea(Element).Intersects(area);

        /// <summary>
        /// Move the references with their cells. Remove the conditions that lose all cells. If the change moves only the cells
        /// of the filter, a reference no longer has its cells outside of the filter.
        /// </summary>
        /// <param name="shift">The insert or the delete of cells.</param>
        /// <param name="oldFilterArea">The area of the filter before the change.</param>
        /// <param name="newFilterArea">The area of the filter after the change.</param>
        /// <returns><c>false</c> if the change removes all sorted cells of the filter or all conditions.</returns>
        internal bool TryShift(XLCellShift shift, Area oldFilterArea, Area newFilterArea)
        {
            var isConditionRemoved = false;
            foreach (var item in GetItemsWithArea().ToList())
            {
                var oldArea = GetArea(item);
                Area? newFilterCells = null;
                if (oldArea.Intersect(oldFilterArea) is { } oldFilterCells)
                {
                    newFilterCells = shift.Apply(oldFilterCells);
                    if (newFilterCells is null && item == Element)
                        return false;
                }

                if (shift.Apply(oldArea) is { } area)
                {
                    if (newFilterCells is { } cells && area.Intersect(newFilterArea) != cells)
                        area = cells;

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

        private IEnumerable<OpenXmlElement> GetItemsWithArea()
        {
            return Element.Descendants().Prepend(Element).Where(static item => XLLoadedElement.GetAttribute(item, ReferenceName) is not null);
        }

        private static bool IsCondition(OpenXmlElement element) => element.LocalName == "sortCondition";

        private static Area GetArea(OpenXmlElement element) => Area.Parse(XLLoadedElement.GetAttribute(element, ReferenceName)!);
    }
}
