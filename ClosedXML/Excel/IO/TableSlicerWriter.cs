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
    /// Deletes the slicers of the table columns that the workbook no longer has. The load does not read the slicers.
    /// </summary>
    internal static class TableSlicerWriter
    {
        /// <summary>
        /// The slicers that the save deleted from a sheet.
        /// </summary>
        /// <param name="Names">The names of the slicers.</param>
        /// <param name="PartIds">The relationship ids of the deleted slicer parts.</param>
        internal sealed record DeletedSlicers(IReadOnlySet<string> Names, IReadOnlySet<string> PartIds);

        private const string SlicerDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2010/slicer";

        /// <summary>
        /// Delete the slicer caches without a table column and the slicers that use them. The writer of a sheet reads the
        /// sheet part itself, thus it calls <see cref="DeleteSlicerReferences"/> and <see cref="DeleteShapes"/>.
        /// </summary>
        internal static void DeleteSlicersWithoutColumn(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
        {
            var cachesToDelete = GetCachesWithoutColumn(workbookPart, workbook);
            if (cachesToDelete.Count == 0)
                return;

            var cacheNames = new HashSet<string>(XLHelper.NameComparer);
            var cacheRelIds = new HashSet<string>();
            foreach (var cachePart in cachesToDelete)
            {
                if (cachePart.SlicerCacheDefinition?.Name?.Value is { } cacheName)
                    cacheNames.Add(cacheName);

                cacheRelIds.Add(workbookPart.GetIdOfPart(cachePart));
                workbookPart.DeletePart(cachePart);
            }

            if (workbookPart.Workbook is { } workbookElement)
                DeleteReferences<X14.SlicerCache>(workbookElement, reference => reference.Id?.Value is { } id && cacheRelIds.Contains(id));

            foreach (var worksheetPart in workbookPart.WorksheetParts)
                DeleteSlicers(worksheetPart, cacheNames, context);

            DeleteDefinedNames(workbook, cacheNames, context);
        }

        /// <summary>
        /// Delete the references to the slicer parts that <see cref="DeleteSlicersWithoutColumn"/> deleted.
        /// </summary>
        internal static void DeleteSlicerReferences(Worksheet worksheet, IReadOnlySet<string> slicerPartIds)
        {
            DeleteReferences<X14.SlicerRef>(worksheet, reference => reference.Id?.Value is { } id && slicerPartIds.Contains(id));
        }

        /// <summary>
        /// Delete the shapes of the slicers that <see cref="DeleteSlicersWithoutColumn"/> deleted.
        /// </summary>
        internal static void DeleteShapes(DrawingsPart drawingsPart, IReadOnlySet<string> slicerNames)
        {
            if (drawingsPart.WorksheetDrawing is not { } drawing)
                return;

            var anchors = drawing.ChildElements.Where(anchor => anchor.Descendants().Any(IsShapeOfSlicer)).ToList();
            anchors.ForEach(anchor => anchor.Remove());

            bool IsShapeOfSlicer(OpenXmlElement element)
            {
                return element.LocalName == "slicer" &&
                       element.NamespaceUri == SlicerDrawingNamespace &&
                       element.GetAttributes().Any(attribute => attribute is { LocalName: "name", Value: { } name } && slicerNames.Contains(name));
            }
        }

        private static List<SlicerCachePart> GetCachesWithoutColumn(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            var cacheParts = workbookPart.GetPartsOfType<SlicerCachePart>().ToList();
            if (cacheParts.Count == 0)
                return [];

            var columns = workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables)
                .SelectMany(table => table.Fields.Select(field => (TableId: table.Id, ColumnId: field.Id)))
                .ToHashSet();
            return cacheParts
                .Where(part => part.SlicerCacheDefinition?.Descendants<X15.TableSlicerCache>().FirstOrDefault() is { } cache &&
                               !columns.Contains((cache.TableId?.Value, cache.Column?.Value)))
                .ToList();
        }

        private static void DeleteSlicers(WorksheetPart worksheetPart, HashSet<string> cacheNames, SaveContext context)
        {
            var slicerNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var partIds = new HashSet<string>();
            foreach (var slicersPart in worksheetPart.SlicersParts.ToList())
            {
                if (slicersPart.Slicers is not { } slicers)
                    continue;

                var slicersToDelete = slicers.Elements<X14.Slicer>()
                    .Where(slicer => slicer.Cache?.Value is { } cacheName && cacheNames.Contains(cacheName))
                    .ToList();
                foreach (var slicer in slicersToDelete)
                {
                    slicer.Remove();
                    if (slicer.Name?.Value is { } name)
                        slicerNames.Add(name);
                }

                if (slicersToDelete.Count == 0 || slicers.Elements<X14.Slicer>().Any())
                    continue;

                partIds.Add(worksheetPart.GetIdOfPart(slicersPart));
                worksheetPart.DeletePart(slicersPart);
            }

            if (slicerNames.Count > 0)
                context.DeletedSlicers.Add(worksheetPart, new DeletedSlicers(slicerNames, partIds));
        }

        /// <summary>
        /// Delete the references in the extension list. Also delete each parent element that then has no child.
        /// </summary>
        private static void DeleteReferences<TReference>(OpenXmlCompositeElement root, Func<TReference, bool> isDeleted)
            where TReference : OpenXmlElement
        {
            foreach (var reference in root.Descendants<TReference>().Where(isDeleted).ToList())
            {
                OpenXmlElement element = reference;
                while (element.Parent is { } parent && element != root)
                {
                    element.Remove();
                    if (parent.HasChildren)
                        break;

                    element = parent;
                }
            }
        }

        /// <summary>
        /// Excel makes a defined name without a reference for each slicer cache.
        /// </summary>
        private static void DeleteDefinedNames(XLWorkbook workbook, HashSet<string> cacheNames, SaveContext context)
        {
            var definedNames = workbook.DefinedNamesInternal;
            foreach (var cacheName in cacheNames)
            {
                if (!definedNames.TryGetScopedValue(cacheName, out var definedName) || definedName.RefersTo != "#N/A")
                    continue;

                definedNames.Delete(cacheName);

                // The source of the workbook still has the slicer cache after a failed save to a different package.
                context.UndoActions.Add(() => definedNames.Add(cacheName, definedName));
            }
        }
    }
}
