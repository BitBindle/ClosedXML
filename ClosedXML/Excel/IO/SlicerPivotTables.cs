using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The pivot tables that the slicer caches and the timeline caches of the source package refer to. A reference has the id of
    /// a sheet and the name of a pivot table. A name can change its meaning: the user can delete or rename a pivot table, and a
    /// failed save can write only some parts. Thus the workbook keeps the pivot table of each reference from the load on.
    /// </summary>
    internal sealed class SlicerPivotTables
    {
        /// <summary>
        /// The pivot tables of the references. The name in the key is the name in the reference. The name in the value is the name
        /// of the pivot table at the time when the reference got its name.
        /// </summary>
        private readonly Dictionary<Key, (XLPivotTable PivotTable, string Name)> _links;

        internal SlicerPivotTables()
            : this(new Dictionary<Key, (XLPivotTable, string)>())
        {
        }

        private SlicerPivotTables(Dictionary<Key, (XLPivotTable, string)> links)
        {
            _links = links;
        }

        /// <summary>
        /// Find the pivot tables of the references in a loaded package. A reference to a pivot table that is not on a worksheet
        /// gets no link, for example a reference to the pivot table of a chart of the data model.
        /// </summary>
        internal static SlicerPivotTables Load(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            var result = new SlicerPivotTables();
            var cacheParts = workbookPart.GetPartsOfType<SlicerCachePart>().Concat<OpenXmlPart>(workbookPart.GetPartsOfType<TimeLineCachePart>()).ToList();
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
                var cacheRelId = workbookPart.GetIdOfPart(cachePart);
                foreach (var reference in ReadReferences(cachePart))
                {
                    if (GetKey(cacheRelId, reference) is { } key && pivotTables.TryGetValue((key.SheetId, key.Name), out var pivotTable))
                        result._links[key] = (pivotTable, pivotTable.Name);
                }
            }

            return result;
        }

        /// <summary>
        /// Create a copy for the changes of a save. The package of a failed save can be a copy of the source, and then the
        /// workbook must keep the old links.
        /// </summary>
        internal SlicerPivotTables Copy() => new(new Dictionary<Key, (XLPivotTable, string)>(_links));

        /// <summary>
        /// Delete the references to the deleted pivot tables, and write the new names to the other references. If no reference
        /// would remain, the method changes nothing, so that a save after a failed save has the same result.
        /// </summary>
        /// <param name="cacheRelId">The relationship id of the cache part.</param>
        /// <param name="cacheDefinition">The root element of the cache part.</param>
        /// <param name="usedPivotTables">The pivot tables of the workbook.</param>
        /// <returns>
        /// <c>false</c> if the workbook has none of the pivot tables. The value is <c>true</c> for a cache that never had a
        /// reference, for example the cache of a table column.
        /// </returns>
        internal bool UpdateReferences(string cacheRelId, OpenXmlElement? cacheDefinition, IReadOnlySet<XLPivotTable> usedPivotTables)
        {
            var links = new List<(OpenXmlElement Reference, Key Key, XLPivotTable PivotTable, string Name)>();
            foreach (var reference in GetReferences(cacheDefinition))
            {
                // A reference without a link stays, because the user can't delete its pivot table.
                if (GetKey(cacheRelId, reference) is { } key && _links.TryGetValue(key, out var link))
                    links.Add((reference, key, link.PivotTable, link.Name));
            }

            var deletedLinks = links.Where(link => !usedPivotTables.Contains(link.PivotTable)).ToList();
            if (deletedLinks.Count > 0 && deletedLinks.Count == cacheDefinition!.Descendants().Count(IsReference))
                return false;

            // Two pivot tables can exchange their names, so delete all old keys before the add of a new key.
            links.ForEach(link => _links.Remove(link.Key));
            foreach (var (reference, _, pivotTable, name) in links)
            {
                if (!usedPivotTables.Contains(pivotTable))
                {
                    var list = reference.Parent;
                    reference.Remove();
                    if (list is { HasChildren: false })
                        list.Remove();

                    continue;
                }

                if (pivotTable.Name != name)
                    SetName(reference, XmlEncoder.EncodeString(pivotTable.Name, escapeLineFeed: true));

                if (GetKey(cacheRelId, reference) is { } key)
                    _links[key] = (pivotTable, pivotTable.Name);
            }

            return true;
        }

        /// <summary>
        /// Read the same references as <see cref="GetReferences(OpenXmlElement?)"/>. The list is the first element of the part.
        /// The items of a slicer come after it. A cache can have thousands of items, so the method does not read them.
        /// </summary>
        private static List<OpenXmlElement> ReadReferences(OpenXmlPart cachePart)
        {
            using var reader = new OpenXmlPartReader(cachePart);
            return reader.Read() && reader.ReadFirstChild() && reader.LoadCurrentElement() is { } list ? GetReferencesOfList(list) : [];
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

        /// <param name="CacheRelId">The relationship id of the cache part.</param>
        /// <param name="SheetId">The id of the sheet in the reference.</param>
        /// <param name="Name">The name in the reference in upper case.</param>
        private readonly record struct Key(string CacheRelId, uint SheetId, string Name);
    }
}
