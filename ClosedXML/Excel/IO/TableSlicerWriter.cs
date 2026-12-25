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
    /// Deletes the slicers and the timelines of the table columns and the pivot tables that the workbook no longer has. Also
    /// deletes the caches that no slicer and no timeline uses, for example after a delete of their sheet. The load does not read
    /// the slicers and the timelines, but it reads the caches of pivot tables. See <see cref="SlicerPivotTables"/>.
    /// </summary>
    internal static class TableSlicerWriter
    {
        private const string SlicerDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2010/slicer";
        private const string TimelineDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
        private const string CompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        /// <summary>
        /// Find the caches without a table column, without a pivot table or without a slicer or a timeline. The other caches lose
        /// their references to deleted pivot tables and take the changes of the other pivot tables. The package must not have the
        /// deleted sheets. A save can fail after each step, and the next save can start from its result. Thus the save deletes a slicer
        /// in the order shape, reference, slicer, cache. Each save finds the caches that are still in the package and does the
        /// remaining steps.
        /// </summary>
        internal static void FindCachesToDelete(WorkbookPart workbookPart, XLWorkbook workbook, SaveContext context)
        {
            var slicerCaches = workbookPart.GetPartsOfType<SlicerCachePart>().Distinct().ToList();
            var timelineCaches = workbookPart.GetPartsOfType<TimeLineCachePart>().Distinct().ToList();
            if (slicerCaches.Count == 0 && timelineCaches.Count == 0)
                return;

            // A save to the source changes the caches of the source also if it fails later.
            var links = workbook.SlicerPivotTables.Copy();
            var deletedCacheRelIds = new HashSet<string>();
            context.SourceActions.Add(() => workbook.SlicerPivotTables = context.IsSaved ? links.OnSaved(deletedCacheRelIds) : links.OnFailedSave(workbook.SlicerPivotTables));
            links.Synchronize(workbook);
            var pivotTables = SlicerPivotTables.GetPivotTables(workbook);
            var columns = workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables)
                .SelectMany(table => table.Fields.Select(field => (TableId: table.Id, ColumnId: field.Id)))
                .ToHashSet();
            var usedNames = GetCacheNames(workbookPart.WorksheetParts.SelectMany(GetCachesOfSlicers));
            context.SlicerCachesToDelete = slicerCaches
                .Where(part => !IsUsed(part.SlicerCacheDefinition?.Name, usedNames) || !HasColumn(part) || !UpdateReferences(part, part.SlicerCacheDefinition))
                .ToList();

            usedNames = GetCacheNames(workbookPart.WorksheetParts.SelectMany(GetCachesOfTimelines));
            context.TimelineCachesToDelete = timelineCaches
                .Where(part => !IsUsed(part.TimelineCacheDefinition?.Name, usedNames) || !UpdateReferences(part, part.TimelineCacheDefinition))
                .ToList();

            deletedCacheRelIds.UnionWith(context.SlicerCachesToDelete.Concat<OpenXmlPart>(context.TimelineCachesToDelete).Select(part => SlicerPivotTables.GetCacheRelId(workbookPart, part)));
            var definedNames = context.SlicerCachesToDelete
                .Select(part => part.SlicerCacheDefinition?.Name?.Value)
                .Concat(context.TimelineCachesToDelete.Select(part => part.TimelineCacheDefinition?.Name?.Value));
            foreach (var definedName in definedNames.OfType<string>())
                DeleteDefinedName(workbook, definedName, context);

            bool UpdateReferences(OpenXmlPart part, OpenXmlElement? definition) => links.UpdateReferences(SlicerPivotTables.GetCacheRelId(workbookPart, part), definition, pivotTables, workbookPart, context);

            static bool IsUsed(StringValue? cacheName, IReadOnlySet<string> usedNames)
            {
                return cacheName?.Value is not { } name || usedNames.Contains(name);
            }

            // The cache of a pivot table has no table column.
            bool HasColumn(SlicerCachePart part)
            {
                return part.SlicerCacheDefinition?.Descendants<X15.TableSlicerCache>().FirstOrDefault() is not { } cache ||
                       columns.Contains((cache.TableId?.Value, cache.Column?.Value));
            }
        }

        /// <summary>
        /// Get the names of the slicers and the timelines to delete from a sheet. The name of a slicer is unique in a workbook, and
        /// also the name of a timeline.
        /// </summary>
        internal static (IReadOnlySet<string> Slicers, IReadOnlySet<string> Timelines) GetShapesToDelete(WorksheetPart worksheetPart, SaveContext context)
        {
            var elements = GetPartsToChange(worksheetPart, context).SelectMany(part => part.Elements).ToList();
            return (GetNames(elements.OfType<X14.Slicer>().Select(slicer => slicer.Name)), GetNames(elements.OfType<X15.Timeline>().Select(timeline => timeline.Name)));

            static HashSet<string> GetNames(IEnumerable<StringValue?> names)
            {
                return names.Select(name => name?.Value).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
            }
        }

        /// <summary>
        /// Delete the references of the sheet to the parts that <see cref="DeleteSlicers"/> deletes.
        /// </summary>
        internal static void DeleteSlicerReferences(Worksheet worksheet, WorksheetPart worksheetPart, SaveContext context)
        {
            var partIds = GetPartsToChange(worksheetPart, context)
                .Where(part => part.IsPartDeleted)
                .SelectMany(part => GetRelationshipIds(worksheetPart, part.Part))
                .ToHashSet();
            if (partIds.Count == 0)
                return;

            DeleteReferences<X14.SlicerRef>(worksheet, reference => reference.Id?.Value is { } id && partIds.Contains(id));
            DeleteReferences<X15.TimelineReference>(worksheet, reference => reference.Id?.Value is { } id && partIds.Contains(id));
        }

        /// <summary>
        /// Delete the slicers and the timelines of a sheet. The sheet part must not have their references.
        /// </summary>
        internal static void DeleteSlicers(WorksheetPart worksheetPart, SaveContext context)
        {
            foreach (var (part, elements, isPartDeleted) in GetPartsToChange(worksheetPart, context))
            {
                if (isPartDeleted)
                    GetRelationshipIds(worksheetPart, part).ForEach(relId => worksheetPart.DeletePart(relId));
                else
                    elements.ForEach(element => element.Remove());
            }
        }

        /// <summary>
        /// Delete the caches. No sheet must have a slicer or a timeline that uses them.
        /// </summary>
        internal static void DeleteCaches(WorkbookPart workbookPart, SaveContext context)
        {
            foreach (var cachePart in context.SlicerCachesToDelete)
                DeleteCache<X14.SlicerCache>(cachePart, reference => reference.Id);

            foreach (var cachePart in context.TimelineCachesToDelete)
                DeleteCache<X15.TimelineCacheReference>(cachePart, reference => reference.Id);

            void DeleteCache<TReference>(OpenXmlPart cachePart, Func<TReference, StringValue?> getId)
                where TReference : OpenXmlElement
            {
                var relIds = GetRelationshipIds(workbookPart, cachePart);
                if (workbookPart.Workbook is { } workbook)
                    DeleteReferences<TReference>(workbook, reference => getId(reference)?.Value is { } id && relIds.Contains(id));

                relIds.ForEach(relId => workbookPart.DeletePart(relId));
            }
        }

        /// <summary>
        /// Delete the shapes of slicers and timelines. The other shapes of a group stay.
        /// </summary>
        internal static void DeleteShapes(DrawingsPart drawingsPart, (IReadOnlySet<string> Slicers, IReadOnlySet<string> Timelines) names)
        {
            if (drawingsPart.WorksheetDrawing is not { } drawing)
                return;

            var frames = drawing.Descendants()
                .Where(IsDeleted)
                .Select(element => element.Ancestors<Xdr.GraphicFrame>().FirstOrDefault())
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

            bool IsDeleted(OpenXmlElement element)
            {
                var deletedNames = element switch
                {
                    { LocalName: "slicer", NamespaceUri: SlicerDrawingNamespace } => names.Slicers,
                    { LocalName: "timeslicer", NamespaceUri: TimelineDrawingNamespace } => names.Timelines,
                    _ => null
                };
                return deletedNames is { Count: > 0 } &&
                       element.GetAttributes().Any(attribute => attribute is { LocalName: "name", Value: { } name } && deletedNames.Contains(name));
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

            // Without its first choice, the alternate content has only the forms for programs that do not know slicers or timelines.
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
        /// Get the slicer parts and the timeline parts of a sheet that have an element to delete.
        /// </summary>
        private static List<(OpenXmlPart Part, List<OpenXmlElement> Elements, bool IsPartDeleted)> GetPartsToChange(WorksheetPart worksheetPart, SaveContext context)
        {
            var result = new List<(OpenXmlPart, List<OpenXmlElement>, bool)>();
            var cacheNames = GetCacheNames(context.SlicerCachesToDelete.Select(part => part.SlicerCacheDefinition?.Name));
            if (cacheNames.Count > 0)
            {
                foreach (var part in worksheetPart.SlicersParts.Distinct())
                    AddPart(part, part.Slicers?.Elements<X14.Slicer>().ToList() ?? [], slicer => slicer.Cache);
            }

            cacheNames = GetCacheNames(context.TimelineCachesToDelete.Select(part => part.TimelineCacheDefinition?.Name));
            if (cacheNames.Count > 0)
            {
                foreach (var part in worksheetPart.TimeLineParts.Distinct())
                    AddPart(part, part.Timelines?.Elements<X15.Timeline>().ToList() ?? [], timeline => timeline.Cache);
            }

            return result;

            void AddPart<TElement>(OpenXmlPart part, List<TElement> elements, Func<TElement, StringValue?> getCache)
                where TElement : OpenXmlElement
            {
                var elementsToDelete = elements.Where(element => getCache(element)?.Value is { } cacheName && cacheNames.Contains(cacheName)).ToList<OpenXmlElement>();
                if (elementsToDelete.Count > 0)
                    result.Add((part, elementsToDelete, elementsToDelete.Count == elements.Count));
            }
        }

        private static IEnumerable<StringValue?> GetCachesOfSlicers(WorksheetPart worksheetPart)
        {
            return worksheetPart.SlicersParts.SelectMany(part => part.Slicers?.Elements<X14.Slicer>() ?? []).Select(slicer => slicer.Cache);
        }

        private static IEnumerable<StringValue?> GetCachesOfTimelines(WorksheetPart worksheetPart)
        {
            return worksheetPart.TimeLineParts.SelectMany(part => part.Timelines?.Elements<X15.Timeline>() ?? []).Select(timeline => timeline.Cache);
        }

        private static HashSet<string> GetCacheNames(IEnumerable<StringValue?> names)
        {
            return names.Select(name => name?.Value).OfType<string>().ToHashSet(XLHelper.NameComparer);
        }

        /// <summary>
        /// Get the relationship ids of a part. A container can have two relationships to one part. The part goes with the last one.
        /// </summary>
        internal static List<string> GetRelationshipIds(OpenXmlPartContainer container, OpenXmlPart part)
        {
            return container.Parts.Where(pair => pair.OpenXmlPart == part).Select(static pair => pair.RelationshipId).ToList();
        }

        /// <summary>
        /// Delete the references in the extension list. Also delete each parent element that then has no child.
        /// </summary>
        internal static void DeleteReferences<TReference>(OpenXmlCompositeElement root, Func<TReference, bool> isDeleted)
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
