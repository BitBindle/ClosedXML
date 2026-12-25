using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static ClosedXML.Excel.XLWorkbook;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// Deletes the slicers of the table columns that the workbook no longer has. Also deletes the caches that no slicer and
    /// no timeline uses, for example after a delete of their sheet. The load does not read the slicers and the timelines.
    /// </summary>
    internal static class TableSlicerWriter
    {
        private const string SlicerDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2010/slicer";
        private const string CompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        /// <summary>
        /// Find the slicer caches without a table column or without a slicer. The package must not have the deleted sheets. A
        /// save can fail after each step, and the next save can start from its result. Thus the save deletes a slicer in the
        /// order shape, reference, slicer, cache. Each save finds the caches that are still in the package and does the
        /// remaining steps.
        /// </summary>
        internal static void FindCachesToDelete(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
        {
            context.SlicerCachesToDelete = GetCachesToDelete(workbookPart, workbook);
            foreach (var cachePart in context.SlicerCachesToDelete)
            {
                if (cachePart.SlicerCacheDefinition?.Name?.Value is { } cacheName)
                    DeleteDefinedName(workbook, cacheName, context);
            }
        }

        /// <summary>
        /// Get the names of the slicers to delete from a sheet. A slicer name is unique in a workbook.
        /// </summary>
        internal static IReadOnlySet<string> GetSlicersToDelete(WorksheetPart worksheetPart, SaveContext context)
        {
            return GetSlicerParts(worksheetPart, context)
                .SelectMany(part => part.Slicers)
                .Select(slicer => slicer.Name?.Value)
                .OfType<string>()
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Delete the references of the sheet to the slicer parts that <see cref="DeleteSlicers"/> deletes.
        /// </summary>
        internal static void DeleteSlicerReferences(Worksheet worksheet, WorksheetPart worksheetPart, SaveContext context)
        {
            var partIds = GetSlicerParts(worksheetPart, context)
                .Where(part => part.IsPartDeleted)
                .Select(part => worksheetPart.GetIdOfPart(part.SlicersPart))
                .ToHashSet();
            if (partIds.Count > 0)
                DeleteReferences<X14.SlicerRef>(worksheet, reference => reference.Id?.Value is { } id && partIds.Contains(id));
        }

        /// <summary>
        /// Delete the slicers of a sheet. The sheet part must not have their references.
        /// </summary>
        internal static void DeleteSlicers(WorksheetPart worksheetPart, SaveContext context)
        {
            foreach (var (slicersPart, slicers, isPartDeleted) in GetSlicerParts(worksheetPart, context))
            {
                if (isPartDeleted)
                    worksheetPart.DeletePart(slicersPart);
                else
                    slicers.ForEach(slicer => slicer.Remove());
            }
        }

        /// <summary>
        /// Delete the slicer caches. No sheet must have a slicer that uses them.
        /// </summary>
        internal static void DeleteCaches(WorkbookPart workbookPart, SaveContext context)
        {
            foreach (var cachePart in context.SlicerCachesToDelete)
            {
                var relId = workbookPart.GetIdOfPart(cachePart);
                if (workbookPart.Workbook is { } workbook)
                    DeleteReferences<X14.SlicerCache>(workbook, reference => reference.Id?.Value == relId);

                workbookPart.DeletePart(cachePart);
            }
        }

        /// <summary>
        /// Delete the timeline caches that no timeline uses. The package must not have the deleted sheets.
        /// </summary>
        internal static void DeleteTimelineCaches(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
        {
            var cacheParts = workbookPart.GetPartsOfType<TimeLineCachePart>().ToList();
            if (cacheParts.Count == 0)
                return;

            var usedNames = workbookPart.WorksheetParts
                .SelectMany(sheetPart => sheetPart.TimeLineParts)
                .SelectMany(part => part.Timelines?.Elements<X15.Timeline>() ?? [])
                .Select(timeline => timeline.Cache?.Value)
                .OfType<string>()
                .ToHashSet(XLHelper.NameComparer);
            foreach (var cachePart in cacheParts)
            {
                if (cachePart.TimelineCacheDefinition?.Name?.Value is not { } cacheName || usedNames.Contains(cacheName))
                    continue;

                DeleteDefinedName(workbook, cacheName, context);
                var relId = workbookPart.GetIdOfPart(cachePart);
                if (workbookPart.Workbook is { } root)
                    DeleteReferences<X15.TimelineCacheReference>(root, reference => reference.Id?.Value == relId);

                workbookPart.DeletePart(cachePart);
            }
        }

        /// <summary>
        /// Delete the shapes of slicers. The other shapes of a group stay.
        /// </summary>
        internal static void DeleteShapes(DrawingsPart drawingsPart, IReadOnlySet<string> slicerNames)
        {
            if (drawingsPart.WorksheetDrawing is not { } drawing)
                return;

            var frames = drawing.Descendants()
                .Where(IsSlicer)
                .Select(slicer => slicer.Ancestors<Xdr.GraphicFrame>().FirstOrDefault())
                .OfType<Xdr.GraphicFrame>()
                .ToList();
            foreach (var frame in frames)
            {
                // A program that does not know slicers shows a different form of the shape. Both forms have the same id.
                var id = GetShapeId(frame);
                var otherForms = frame.Ancestors()
                    .Where(IsAlternateContent)
                    .SelectMany(alternate => alternate.Descendants<Xdr.NonVisualDrawingProperties>())
                    .Where(properties => id is not null && properties.Id?.InnerText == id)
                    .Select(properties => properties.Parent?.Parent)
                    .OfType<OpenXmlElement>()
                    .ToList();
                DeleteShape(frame);
                otherForms.ForEach(DeleteShape);
            }

            bool IsSlicer(OpenXmlElement element)
            {
                return element is { LocalName: "slicer", NamespaceUri: SlicerDrawingNamespace } &&
                       element.GetAttributes().Any(attribute => attribute is { LocalName: "name", Value: { } name } && slicerNames.Contains(name));
            }

            static string? GetShapeId(Xdr.GraphicFrame frame)
            {
                return frame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Id?.InnerText;
            }
        }

        /// <summary>
        /// Delete a shape. Also delete the group, the alternate content or the anchor that then has no shape.
        /// </summary>
        private static void DeleteShape(OpenXmlElement shape)
        {
            // A shape without a parent is already deleted.
            if (shape.Parent is not { } parent)
                return;

            shape.Remove();

            // The parent of the anchors is the drawing. It can be empty.
            if (parent is Xdr.WorksheetDrawing || parent.ChildElements.Any(IsShape))
                return;

            // Without its first choice, the alternate content has only the forms for programs that do not know slicers.
            if (parent is { LocalName: "Choice", NamespaceUri: CompatibilityNamespace, Parent: { } alternateContent })
                DeleteShape(alternateContent);
            else if (parent is not { LocalName: "Fallback", NamespaceUri: CompatibilityNamespace })
                DeleteShape(parent);

            static bool IsShape(OpenXmlElement element)
            {
                return element is Xdr.Shape or Xdr.GroupShape or Xdr.GraphicFrame or Xdr.ConnectionShape or Xdr.Picture or Xdr.ContentPart
                           or Xdr.TwoCellAnchor or Xdr.OneCellAnchor or Xdr.AbsoluteAnchor ||
                       IsAlternateContent(element);
            }
        }

        private static bool IsAlternateContent(OpenXmlElement element)
        {
            return element is { LocalName: "AlternateContent", NamespaceUri: CompatibilityNamespace };
        }

        /// <summary>
        /// Get the slicer parts of a sheet that have a slicer to delete.
        /// </summary>
        private static List<(SlicersPart SlicersPart, List<X14.Slicer> Slicers, bool IsPartDeleted)> GetSlicerParts(WorksheetPart worksheetPart, SaveContext context)
        {
            var result = new List<(SlicersPart, List<X14.Slicer>, bool)>();
            if (context.SlicerCachesToDelete.Count == 0)
                return result;

            var cacheNames = context.SlicerCachesToDelete
                .Select(cachePart => cachePart.SlicerCacheDefinition?.Name?.Value)
                .OfType<string>()
                .ToHashSet(XLHelper.NameComparer);
            foreach (var slicersPart in worksheetPart.SlicersParts)
            {
                var slicers = slicersPart.Slicers?.Elements<X14.Slicer>().ToList() ?? [];
                var slicersToDelete = slicers.Where(slicer => slicer.Cache?.Value is { } cacheName && cacheNames.Contains(cacheName)).ToList();
                if (slicersToDelete.Count > 0)
                    result.Add((slicersPart, slicersToDelete, slicersToDelete.Count == slicers.Count));
            }

            return result;
        }

        private static List<SlicerCachePart> GetCachesToDelete(WorkbookPart workbookPart, XLWorkbook workbook)
        {
            var cacheParts = workbookPart.GetPartsOfType<SlicerCachePart>().ToList();
            if (cacheParts.Count == 0)
                return [];

            var columns = workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables)
                .SelectMany(table => table.Fields.Select(field => (TableId: table.Id, ColumnId: field.Id)))
                .ToHashSet();
            var usedNames = workbookPart.WorksheetParts
                .SelectMany(sheetPart => sheetPart.SlicersParts)
                .SelectMany(part => part.Slicers?.Elements<X14.Slicer>() ?? [])
                .Select(slicer => slicer.Cache?.Value)
                .OfType<string>()
                .ToHashSet(XLHelper.NameComparer);
            return cacheParts.Where(part => !HasSlicer(part) || !HasColumn(part)).ToList();

            bool HasSlicer(SlicerCachePart part)
            {
                return part.SlicerCacheDefinition?.Name?.Value is not { } cacheName || usedNames.Contains(cacheName);
            }

            // The cache of a pivot table has no table column.
            bool HasColumn(SlicerCachePart part)
            {
                return part.SlicerCacheDefinition?.Descendants<X15.TableSlicerCache>().FirstOrDefault() is not { } cache ||
                       columns.Contains((cache.TableId?.Value, cache.Column?.Value));
            }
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
        /// Excel makes a defined name without a reference for each slicer cache and each timeline cache.
        /// </summary>
        private static void DeleteDefinedName(XLWorkbook workbook, string cacheName, SaveContext context)
        {
            var definedNames = workbook.DefinedNamesInternal;
            if (!definedNames.TryGetScopedValue(cacheName, out var definedName) || definedName.RefersTo != "#N/A")
                return;

            definedNames.Delete(cacheName);

            // The source of the workbook still has the cache after a failed save to a different package.
            context.UndoActions.Add(() => definedNames.Add(cacheName, definedName));
        }
    }
}
