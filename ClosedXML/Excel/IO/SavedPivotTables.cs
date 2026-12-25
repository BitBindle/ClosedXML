using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// Finds the pivot tables for the references of slicer caches and timeline caches. A reference has the id of the sheet and
    /// the name of the pivot table in the package. The user can delete or rename the pivot table.
    /// </summary>
    internal sealed class SavedPivotTables
    {
        private readonly Lazy<Dictionary<(uint SheetId, string Name), string>> _names;

        internal SavedPivotTables(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            _names = new Lazy<Dictionary<(uint, string), string>>(() => GetNames(workbookPart, workbook));
        }

        /// <summary>
        /// Delete the references to pivot tables that the workbook no longer has, and write the new names to the other references.
        /// If no reference would remain, the method changes nothing, so that a save after a failed save has the same result.
        /// </summary>
        /// <returns>
        /// <c>false</c> if the workbook has none of the pivot tables. The value is <c>true</c> for a cache without a reference,
        /// for example the cache of a table column.
        /// </returns>
        internal bool UpdateReferences(OpenXmlElement? cacheDefinition)
        {
            var references = cacheDefinition?.Descendants().Where(IsReference).Select(element => (Element: element, NewName: GetNewName(element))).ToList() ?? [];
            if (references.Count == 0)
                return true;

            if (references.TrueForAll(reference => reference.NewName is null))
                return false;

            foreach (var (element, newName) in references)
            {
                if (newName is null)
                    element.Remove();
                else if (element is X14.SlicerCachePivotTable slicerReference)
                    slicerReference.Name = newName;
                else
                    ((X15.TimelineCachePivotTable)element).Name = newName;
            }

            return true;

            static bool IsReference(OpenXmlElement element) => element is X14.SlicerCachePivotTable or X15.TimelineCachePivotTable;
        }

        private string? GetNewName(OpenXmlElement reference)
        {
            var (sheetId, name) = reference is X14.SlicerCachePivotTable slicerReference
                ? (slicerReference.TabId?.Value, slicerReference.Name?.Value)
                : (((X15.TimelineCachePivotTable)reference).TabId?.Value, ((X15.TimelineCachePivotTable)reference).Name?.Value);
            return sheetId is { } id && name is not null ? _names.Value.GetValueOrDefault((id, name.ToUpperInvariant())) : null;
        }

        /// <summary>
        /// Get the names of the pivot tables in the workbook by their names in the package.
        /// </summary>
        private static Dictionary<(uint SheetId, string Name), string> GetNames(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            var names = new Dictionary<(uint, string), string>();
            foreach (var sheet in workbook.WorksheetsInternal)
            {
                if (sheet.RelId is not { } sheetRelId || !workbookPart.TryGetPartById(sheetRelId, out var part) || part is not WorksheetPart worksheetPart)
                    continue;

                // A new pivot table is not in the package, so no cache has a reference to it.
                var savedPivotTables = new List<XLPivotTable>();
                foreach (var pivotTable in sheet.PivotTables)
                {
                    if (pivotTable.RelId is not { } relId || !worksheetPart.TryGetPartById(relId, out var pivotPart) || GetName(pivotPart) is not { } name)
                        continue;

                    names[(sheet.SheetId, name.ToUpperInvariant())] = pivotTable.Name;
                    savedPivotTables.Add(pivotTable);
                }

                // A failed save can write the new name to the cache and not to the pivot table.
                foreach (var pivotTable in savedPivotTables)
                    names.TryAdd((sheet.SheetId, pivotTable.Name.ToUpperInvariant()), pivotTable.Name);
            }

            return names;
        }

        /// <summary>
        /// Read the name of a pivot table in the package. The method does not load the DOM of the part, because the writer of the
        /// pivot table replaces its content.
        /// </summary>
        private static string? GetName(OpenXmlPart pivotTablePart)
        {
            using var stream = pivotTablePart.GetStream(FileMode.Open, FileAccess.Read);
            using var reader = XmlReader.Create(stream);
            return reader.MoveToContent() == XmlNodeType.Element ? reader.GetAttribute("name") : null;
        }
    }
}
