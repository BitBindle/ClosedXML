using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Utils;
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
        private const string FormatIdName = "dxfId";

        private readonly SortState _element;

        private XLSortState(SortState element, IReadOnlyDictionary<string, XLDxfValue> formats, bool isInTable)
        {
            _element = element;
            Formats = formats;
            IsInTable = isInTable;
        }

        /// <summary>
        /// The formats with the colors of the conditions. The key is the id in the element. The save can change the id.
        /// </summary>
        internal IReadOnlyDictionary<string, XLDxfValue> Formats { get; }

        /// <summary>
        /// Is the element a child of the table? If not, it is a child of the autofilter.
        /// </summary>
        internal bool IsInTable { get; }

        /// <summary>
        /// The area and the direction of the first condition.
        /// </summary>
        internal (Area Area, XLSortOrder Order)? FirstCondition
        {
            get
            {
                // The condition of a new version of Excel is in an alternate content element.
                if (_element.Descendants().FirstOrDefault(static e => e.LocalName == "sortCondition" && HasArea(e)) is not { } condition)
                    return null;

                var isDescending = GetAttribute(condition, "descending") is "1" or "true";
                return (GetArea(condition), isDescending ? XLSortOrder.Descending : XLSortOrder.Ascending);
            }
        }

        /// <summary>
        /// Try to load the sort state of a file.
        /// </summary>
        /// <returns><c>false</c> if a reference is not valid or a format does not exist.</returns>
        internal static bool TryLoad(SortState element, bool isInTable, XLWorkbookStyles styles, [NotNullWhen(true)] out XLSortState? sortState)
        {
            sortState = null;
            if (GetAttribute(element, ReferenceName) is null || !OpenXmlHelper.TryCopy(element, out var copy))
                return false;

            var formats = new Dictionary<string, XLDxfValue>();
            foreach (var item in copy.Descendants().Prepend(copy))
            {
                if (GetAttribute(item, ReferenceName) is { } reference && !Area.TryParse(reference, out _))
                    return false;

                if (GetAttribute(item, FormatIdName) is not { } formatId)
                    continue;

                if (!int.TryParse(formatId, NumberStyles.None, CultureInfo.InvariantCulture, out var id) ||
                    !styles.DifferentialFormats.TryGetValue(id, out var format))
                    return false;

                formats[formatId] = format;
            }

            sortState = new XLSortState(copy, formats, isInTable);
            return true;
        }

        /// <summary>
        /// Copy the sort state for a different workbook.
        /// </summary>
        internal XLSortState Copy(XLWorkbookStyles styles)
        {
            var formats = Formats.ToDictionary(static pair => pair.Key, pair => styles.RegisterDxFormat(pair.Value));
            return new XLSortState((SortState)_element.CloneNode(true), formats, IsInTable);
        }

        /// <summary>
        /// Create the element for the save.
        /// </summary>
        internal SortState ToElement(XLWorkbook.SaveContext context)
        {
            var element = (SortState)_element.CloneNode(true);
            foreach (var item in element.Descendants())
            {
                if (GetAttribute(item, FormatIdName) is { } formatId)
                    SetAttribute(item, FormatIdName, context.GetDxfId(Formats[formatId]).ToString(CultureInfo.InvariantCulture));
            }

            return element;
        }

        /// <summary>
        /// Are all references in the area?
        /// </summary>
        internal bool IsIn(Area area) => GetItemsWithArea().All(item => area.Covers(GetArea(item)));

        internal bool Intersects(Area area) => GetArea(_element).Intersects(area);

        /// <summary>
        /// Move the references with their cells. Remove the conditions that lose all cells.
        /// </summary>
        /// <returns><c>false</c> if the change removes all sorted cells or all conditions.</returns>
        internal bool TryShift(XLCellShift shift)
        {
            var isConditionRemoved = false;
            foreach (var item in GetItemsWithArea().ToList())
            {
                if (shift.Apply(GetArea(item)) is { } area)
                {
                    SetAttribute(item, ReferenceName, area.ToString());
                    continue;
                }

                if (item == _element)
                    return false;

                // The element of the condition can be in an alternate content element or in an extension.
                item.Ancestors().Prepend(item).FirstOrDefault(e => e.Parent == _element)?.Remove();
                isConditionRemoved = true;
            }

            return !isConditionRemoved || FirstCondition is not null;
        }

        private IEnumerable<OpenXmlElement> GetItemsWithArea() => _element.Descendants().Prepend(_element).Where(HasArea);

        private static bool HasArea(OpenXmlElement element) => GetAttribute(element, ReferenceName) is not null;

        private static Area GetArea(OpenXmlElement element) => Area.Parse(GetAttribute(element, ReferenceName)!);

        private static string? GetAttribute(OpenXmlElement element, string name)
        {
            return element.GetAttributes().FirstOrDefault(a => a.LocalName == name && string.IsNullOrEmpty(a.NamespaceUri)).Value;
        }

        private static void SetAttribute(OpenXmlElement element, string name, string value)
        {
            element.SetAttribute(new OpenXmlAttribute(name, string.Empty, value));
        }
    }
}
