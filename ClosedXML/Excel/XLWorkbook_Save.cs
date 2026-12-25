using ClosedXML.Extensions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using Path = System.IO.Path;
using ClosedXML.Excel.IO;
using System.Diagnostics;

namespace ClosedXML.Excel
{
    public partial class XLWorkbook
    {
        private void Validate(SpreadsheetDocument package)
        {
            var backupCulture = Thread.CurrentThread.CurrentCulture;

            IList<ValidationErrorInfo> errors;
            try
            {
                Thread.CurrentThread.CurrentCulture = CultureInfo.InvariantCulture;
                var validator = new OpenXmlValidator();
                errors = validator.Validate(package).ToArray();

                // The styles part is written directly into the part stream, without intermediate OOXML SDK
                // representation. The validation loads the written XML into a memory so it can validate it.
                // But the loaded in-memory represenation from validation is then picked up by
                // the SpreadsheetDocument saving code and the XML would be re-serialized and the original XML
                // from part writer would be discarded. That is a problem for the following reasons:
                // * XML of a part would be different when saved with a validation and without a validation
                // * There is no control over XML serialization. The writer is attempting to mimic Excel for
                //   easier comparison against Excel (e.g. default namespace doesn't have a prefix), but part
                //   writer just uses default serialization setting.
                // To solve this, we discard the in-memory represenation created by the validator. Thus the save
                // code will not re-serialize the part that has already been written.
                if (package.WorkbookPart?.WorkbookStylesPart is { } stylesPart)
                    stylesPart.UnloadRootElement();
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = backupCulture;
            }

            if (errors.Any())
            {
                var message = string.Join("\r\n", errors.Select(e => string.Format("Part {0}, Path {1}: {2}", e.Part?.Uri, e.Path?.XPath, e.Description)).ToArray());
                throw new ApplicationException(message);
            }
        }

        private void CreatePackage(String filePath, SpreadsheetDocumentType spreadsheetDocumentType, SaveOptions options)
        {
            var directoryName = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrWhiteSpace(directoryName)) Directory.CreateDirectory(directoryName);

            var package = File.Exists(filePath)
                ? SpreadsheetDocument.Open(filePath, true)
                : SpreadsheetDocument.Create(filePath, spreadsheetDocumentType);

            var isSource = _loadSource == XLLoadSource.File && String.Compare(OriginalFile.Trim(), filePath.Trim(), true) == 0;
            WritePackage(package, isSource, options, () =>
            {
                if (package.DocumentType != spreadsheetDocumentType)
                    package.ChangeDocumentType(spreadsheetDocumentType);
            });
        }

        private void CreatePackage(Stream stream, bool newStream, SpreadsheetDocumentType spreadsheetDocumentType, SaveOptions options)
        {
            var package = newStream
                ? SpreadsheetDocument.Create(stream, spreadsheetDocumentType)
                : SpreadsheetDocument.Open(stream, true);

            var isSource = _loadSource == XLLoadSource.Stream && stream == _originalStream;
            WritePackage(package, isSource, options);
        }

        /// <param name="package">The package. The method disposes it.</param>
        /// <param name="isSource">Is the package the source of the workbook?</param>
        /// <param name="options">The options of the save.</param>
        /// <param name="prepare">The changes to the package before the save.</param>
        private void WritePackage(SpreadsheetDocument package, Boolean isSource, SaveOptions options, Action? prepare = null)
        {
            var context = new SaveContext();
            var isSaved = false;
            try
            {
                using (package)
                {
                    prepare?.Invoke();
                    try
                    {
                        CreateParts(package, options, context);
                    }
                    catch
                    {
                        RemoveIncompleteSheets(package.WorkbookPart, context);
                        throw;
                    }

                    if (options.ValidatePackage) Validate(package);
                }

                isSaved = true;
            }
            finally
            {
                // The dispose writes the changed parts to the package, also after an exception.
                var actions = isSaved || isSource ? context.SourceActions : context.UndoActions;
                actions.ForEach(action => action());
            }
        }

        /// <summary>
        /// Remove the new sheets that a failed save did not write completely. The package can be the source of the next save.
        /// </summary>
        private static void RemoveIncompleteSheets(WorkbookPart? workbookPart, SaveContext context)
        {
            if (workbookPart is null)
                return;

            if (context.IncompleteSheetPart is { } worksheetPart)
                workbookPart.DeletePart(worksheetPart);

            if (workbookPart.Workbook is not { Sheets: { } sheets } workbook)
                return;

            var oldSheets = sheets.Elements<Sheet>().ToList();
            var incompleteSheets = oldSheets
                .Where(sheet => sheet.Id?.Value is { Length: > 0 } relId && !workbookPart.HasPartWithId(relId))
                .ToList();
            if (incompleteSheets.Count == 0)
                return;

            incompleteSheets.ForEach(sheet => sheet.Remove());

            // The workbook part refers to a sheet by its index. A load throws for the index of a removed sheet.
            var newSheets = sheets.Elements<Sheet>().ToList();
            foreach (var definedName in workbook.DefinedNames?.Elements<DefinedName>().ToList() ?? [])
            {
                if (definedName.LocalSheetId?.Value is not { } index)
                    continue;

                if (GetNewIndex(index) is { } newIndex)
                    definedName.LocalSheetId = newIndex;
                else
                    definedName.Remove();
            }

            var firstVisibleIndex = (UInt32)Math.Max(0, newSheets.FindIndex(sheet => sheet.State is null || sheet.State.Value == SheetStateValues.Visible));
            foreach (var view in workbook.BookViews?.Elements<WorkbookView>() ?? [])
            {
                if (view.ActiveTab?.Value is { } activeTab)
                    view.ActiveTab = GetNewIndex(activeTab) ?? firstVisibleIndex;

                if (view.FirstSheet?.Value is { } firstSheet)
                    view.FirstSheet = GetNewIndex(firstSheet) ?? firstVisibleIndex;
            }

            UInt32? GetNewIndex(UInt32 oldIndex)
            {
                var newIndex = oldIndex < oldSheets.Count ? newSheets.IndexOf(oldSheets[(Int32)oldIndex]) : -1;
                return newIndex >= 0 ? (UInt32)newIndex : null;
            }
        }

        // http://blogs.msdn.com/b/vsod/archive/2010/02/05/how-to-delete-a-worksheet-from-excel-using-open-xml-sdk-2-0.aspx
        private static void DeleteSheetAndDependencies(WorkbookPart wbPart, string sheetId, HashSet<string?> usedCacheRelIds)
        {
            // A workbook part without a workbook has no sheets to delete.
            if (wbPart.Workbook is not { } workbook)
                return;

            //Get the SheetToDelete from workbook.xml
            Sheet? worksheet = workbook.Descendants<Sheet>().FirstOrDefault(s => s.Id == sheetId);
            if (worksheet == null)
                return;

            string? sheetName = worksheet.Name;
            // Get the pivot Table Parts
            var pvtTableCacheParts = wbPart.PivotTableCacheDefinitionParts;
            var pvtTableCacheDefinitionParts = new List<PivotTableCacheDefinitionPart>();
            foreach (PivotTableCacheDefinitionPart Item in pvtTableCacheParts)
            {
                // A cache part without a definition has no link to a sheet.
                if (Item.PivotCacheDefinition is not { } pvtCacheDef)
                    continue;

                //Check if this CacheSource is linked to SheetToDelete
                if (pvtCacheDef.Descendants<CacheSource>().Any(cacheSource => cacheSource.WorksheetSource?.Sheet == sheetName) &&
                    !usedCacheRelIds.Contains(wbPart.GetIdOfPart(Item)))
                {
                    pvtTableCacheDefinitionParts.Add(Item);
                }
            }
            foreach (var Item in pvtTableCacheDefinitionParts)
            {
                wbPart.DeletePart(Item);
            }

            // Remove the sheet reference from the workbook.
            WorksheetPart worksheetPart = (WorksheetPart)(wbPart.GetPartById(sheetId));
            worksheet.Remove();

            // Delete the worksheet part.
            wbPart.DeletePart(worksheetPart);

            //Get the DefinedNames
            var definedNames = workbook.Descendants<DefinedNames>().FirstOrDefault();
            if (definedNames != null)
            {
                List<DefinedName> defNamesToDelete = new List<DefinedName>();

                foreach (var Item in definedNames.OfType<DefinedName>())
                {
                    // This condition checks to delete only those names which are part of Sheet in question
                    if (Item.Text.Contains(worksheet.Name + "!"))
                        defNamesToDelete.Add(Item);
                }

                foreach (DefinedName Item in defNamesToDelete)
                {
                    Item.Remove();
                }
            }
            // Get the CalculationChainPart
            //Note: An instance of this part type contains an ordered set of references to all cells in all worksheets in the
            //workbook whose value is calculated from any formula

            CalculationChainPart? calChainPart;
            calChainPart = wbPart.CalculationChainPart;
            if (calChainPart != null)
            {
                var calculationChain = calChainPart.CalculationChain;
                if (calculationChain is not null)
                {
                    var calChainEntries = calculationChain.Descendants<CalculationCell>().Where(c => c.SheetId == sheetId);
                    List<CalculationCell> calcsToDelete = new List<CalculationCell>();
                    foreach (CalculationCell Item in calChainEntries)
                        calcsToDelete.Add(Item);

                    foreach (CalculationCell Item in calcsToDelete)
                        Item.Remove();
                }

                // A part without a calculation chain is empty too.
                if (calculationChain is null || !calculationChain.Any())
                    wbPart.DeletePart(calChainPart);
            }
        }

        /// <summary>
        /// Calculate the formulas in the header rows of the tables, because the file has their results and not the formulas. A
        /// formula that fails keeps its old value.
        /// </summary>
        /// <returns>
        /// The hold of the names until the end of the save. The save can calculate the workbook, and all parts of the file must
        /// have the same names.
        /// </returns>
        private FieldNameHold CalculateHeaderCells()
        {
            var tables = WorksheetsInternal.SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables).ToList();
            var tablesWithFormula = tables.Where(table => table.HasFieldNameFromFormula()).ToList();
            if (tablesWithFormula.Count > 0)
            {
                HeaderRowCalculation.Calculate(this);
                var isReplaced = false;
                foreach (var table in tablesWithFormula)
                    isReplaced |= table.ReplaceFormulasAcrossHeaderRow();

                // A header formula can read a cell that lost its formula.
                if (isReplaced)
                    HeaderRowCalculation.Calculate(this);
            }

            return new FieldNameHold(tables);
        }

        // Adds child parts and generates content of the specified part.
        private void CreateParts(SpreadsheetDocument document, SaveOptions options, SaveContext context)
        {
            var workbookPart = document.WorkbookPart ?? document.AddWorkbookPart();

            var worksheets = WorksheetsInternal;

            // After a failed save, a part of a different type can have the id of a deleted sheet.
            var partsToRemove = workbookPart.Parts
                .Where(s => s.OpenXmlPart is WorksheetPart && worksheets.Deleted.Contains(s.RelationshipId))
                .ToList();

            // A pivot table of a different sheet can use the same cache. A new part would not have the extensions of the old one,
            // for example the id that a slicer cache refers to.
            var usedCacheRelIds = worksheets
                .SelectMany<XLWorksheet, XLPivotTable>(ws => ws.PivotTables)
                .Select(pt => pt.PivotCache.WorkbookCacheRelId)
                .ToHashSet();
            var pivotCacheDefinitionsToRemove = partsToRemove
                .SelectMany(s => ((WorksheetPart)s.OpenXmlPart).PivotTableParts.Select(pt => pt.PivotTableCacheDefinitionPart))
                .OfType<PivotTableCacheDefinitionPart>()
                .Distinct()
                .Where(pcd => !usedCacheRelIds.Contains(workbookPart.GetIdOfPart(pcd)))
                .ToList();
            var removedCacheRelIds = pivotCacheDefinitionsToRemove.Select(pcd => workbookPart.GetIdOfPart(pcd)).ToHashSet();
            pivotCacheDefinitionsToRemove.ForEach(c => workbookPart.DeletePart(c));

            if (workbookPart.Workbook?.PivotCaches is { } workbookPivotCaches)
            {
                var pivotCachesToRemove = workbookPivotCaches
                    .Where(pc => ((PivotCache)pc).Id?.Value is { } cacheRelId && removedCacheRelIds.Contains(cacheRelId))
                    .Distinct()
                    .ToList();
                pivotCachesToRemove.ForEach(c => workbookPivotCaches.RemoveChild(c));
            }

            worksheets.Deleted.ToList().ForEach(ws => DeleteSheetAndDependencies(workbookPart, ws, usedCacheRelIds));

            // The next save must not delete the sheets again. A failed save to a different package does not change the source.
            context.SourceActions.Add(worksheets.Deleted.Clear);

            using var heldNames = CalculateHeaderCells();
            TableSlicerWriter.FindCachesToDelete(workbookPart, this, context);

            // Ensure all RelId's have been added to the context
            context.RelIdGenerator.AddExistingValues(workbookPart, this);

            var extendedFilePropertiesPart = document.ExtendedFilePropertiesPart ??
                                             document.AddNewPart<ExtendedFilePropertiesPart>(
                                                 context.RelIdGenerator.GetNext(RelType.Workbook));

            ExtendedFilePropertiesPartWriter.GenerateContent(extendedFilePropertiesPart, this);

            // The writer of a sheet goes through the used cells, so the spill must fill the cells before.
            if (options.EvaluateFormulasBeforeSaving)
                CalcEngine.CalculateSpills(this);

            if (WorksheetsInternal.Any<XLWorksheet>(x => x.Internals.CellsCollection.FormulaSlice.Spills.Count > 0))
                context.DynamicArrayMetaIndex = DynamicArrayMetadata.EnsureIndex(workbookPart, context);

            WorkbookPartWriter.GenerateContent(workbookPart, this, options, context);

            var workbookStylesPart = workbookPart.WorkbookStylesPart ??
                                     workbookPart.AddNewPart<WorkbookStylesPart>(
                                         context.RelIdGenerator.GetNext(RelType.Workbook));

            new StylesWriter().WriteContent(workbookStylesPart, XmlToEnumMapper.Instance, Styles, this, context);

            var sharedStringTablePart = workbookPart.SharedStringTablePart ??
                                        workbookPart.AddNewPart<SharedStringTablePart>(
                                            context.RelIdGenerator.GetNext(RelType.Workbook));

            SharedStringTableWriter.GenerateSharedStringTablePartContent(this, sharedStringTablePart, context);

            var cacheRelIds = PivotCachesInternal
                  .Select<XLPivotCache, String?>(ps => ps.WorkbookCacheRelId)
                  .OfType<String>()
                  .Where(relId => !string.IsNullOrWhiteSpace(relId))
                  .Distinct();

            foreach (var relId in cacheRelIds)
            {
                // The save can delete the part of a cache together with the sheet of its pivot table.
                if (workbookPart.TryGetPartById(relId, out var cachePart) &&
                    cachePart is PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart)
                    // A part without a definition or fields has no fields to remove.
                    pivotTableCacheDefinitionPart.PivotCacheDefinition?.CacheFields?.RemoveAllChildren();
            }

            var allPivotTables = WorksheetsInternal.SelectMany<XLWorksheet, IXLPivotTable>(ws => ws.PivotTables).ToList();

            // Phase 1 - Synchronize all pivot cache parts in the document, so each
            // source that will be saved has all required parts created and relationship
            // ids are set (in this case `Workbook.PivotCaches` relationship table).
            // Only sources that are used by a table are saved.
            SynchronizePivotTableParts(workbookPart, allPivotTables, context);

            // Phase 2 - All parts and relationships are set, fill in the parts.
            if (allPivotTables.Any())
            {
                GeneratePivotCaches(workbookPart, context);
            }

            TablePartWriter.SetIds(this);

            foreach (var worksheet in WorksheetsInternal.Cast<XLWorksheet>().OrderBy(w => w.Position))
            {
                WorksheetPart worksheetPart;
                var wsRelId = worksheet.RelId ?? throw new InvalidOperationException("The worksheet has no relationship id.");
                bool partIsEmpty;
                if (workbookPart.Parts.Any(p => p.RelationshipId == wsRelId))
                {
                    worksheetPart = (WorksheetPart)workbookPart.GetPartById(wsRelId);
                    partIsEmpty = false;
                }
                else
                {
                    worksheetPart = workbookPart.AddNewPart<WorksheetPart>(wsRelId);
                    partIsEmpty = true;
                    context.IncompleteSheetPart = worksheetPart;
                }

                var worksheetHasComments = worksheet.Internals.CellsCollection.GetCells(c => c.HasComment).Any();

                var commentsPart = worksheetPart.WorksheetCommentsPart;

                // VML part is the source of truth for shapes of comments, form controls and likely others.
                // Excel won't display any shape without VML. The drawing part is always present, but is likely
                // only different rendering of VML (more precisely the shapes behind VML).
                var vmlDrawingPart = GetLegacyDrawingPart(worksheetPart, worksheet);
                var hasAnyVmlElements = DeleteExistingCommentsShapes(vmlDrawingPart);

                if (worksheetHasComments)
                {
                    // If sheet has comments, we must keep VML in legacy drawing part to display them
                    // as well as comments part for semantic reasons.
                    if (commentsPart == null)
                    {
                        commentsPart = worksheetPart.AddNewPart<WorksheetCommentsPart>(context.RelIdGenerator.GetNext(RelType.Workbook));
                    }

                    if (vmlDrawingPart == null)
                    {
                        // The id of a loaded sheet can be the id of a part that is not a VML part.
                        if (String.IsNullOrWhiteSpace(worksheet.LegacyDrawingId) || worksheetPart.TryGetPartById(worksheet.LegacyDrawingId, out _))
                        {
                            worksheet.LegacyDrawingId = context.RelIdGenerator.GetNext(RelType.Workbook);
                        }

                        vmlDrawingPart = worksheetPart.AddNewPart<VmlDrawingPart>(worksheet.LegacyDrawingId);
                    }

                    CommentPartWriter.GenerateWorksheetCommentsPartContent(commentsPart, worksheet);
                    hasAnyVmlElements = VmlDrawingPartWriter.GenerateContent(vmlDrawingPart, worksheet);
                }
                else
                {
                    // There are no comments in the worksheet = the comment part is no longer needed,
                    // but VML part might contain other shapes, like form controls.
                    if (commentsPart is not null)
                        worksheetPart.DeletePart(commentsPart);
                }

                if (!hasAnyVmlElements && vmlDrawingPart is not null)
                {
                    // The source of the workbook still has the part after a failed save to a different package.
                    var sourceId = worksheet.LegacyDrawingId;
                    context.UndoActions.Add(() => worksheet.LegacyDrawingId = sourceId);
                    worksheet.LegacyDrawingId = null;
                    worksheetPart.DeletePart(vmlDrawingPart);
                }
                else if (worksheet.LegacyDrawingId is { } legacyDrawingId && !worksheetPart.HasPartWithId(legacyDrawingId))
                {
                    // After a failed save, the sheet can have the id of a part that the package does not have.
                    worksheet.LegacyDrawingId = null;
                }

                var xlTables = worksheet.Tables;

                // The way forward is to have 2-phase save, this is a start of that
                // concept for tables:
                //
                // Phase 1 - synchronize part existence with tables xlWorksheet, so each
                // table has a corresponding part and part that don't are deleted.
                // This phase doesn't modify the content, it only ensures that RelIds are set
                // corresponding parts exist and the parts that don't exist are removed
                TablePartWriter.SynchronizeTableParts(xlTables, worksheetPart, context);

                // Phase 2 - At this point, all pieces must have corresponding parts
                // The only way to link between parts is through RelIds that were already
                // set in phase 1. The phase 2 is all about content of individual parts.
                // Each part should have individual writer.
                TablePartWriter.GenerateTableParts(xlTables, worksheetPart, context);

                WorksheetPartWriter.GenerateWorksheetPartContent(partIsEmpty, worksheetPart, worksheet, options, context);
                TableSlicerWriter.DeleteSlicers(worksheetPart, context);

                DeleteRemovedPivotTableParts(worksheetPart, worksheet);
                if (worksheet.PivotTables.Any<XLPivotTable>())
                {
                    GeneratePivotTables(workbookPart, worksheetPart, worksheet, context);
                }

                context.IncompleteSheetPart = null;
            }

            TableSlicerWriter.DeleteCaches(workbookPart, context);
            DrawingReferenceWriter.UpdateReferences(workbookPart, DrawingReferences, context);

            if (options.GenerateCalculationChain)
            {
                CalculationChainPartWriter.GenerateContent(workbookPart, this, context);
            }
            else
            {
                if (workbookPart.CalculationChainPart is not null)
                    workbookPart.DeletePart(workbookPart.CalculationChainPart);
            }

            if (workbookPart.ThemePart == null)
            {
                var themePart = workbookPart.AddNewPart<ThemePart>(context.RelIdGenerator.GetNext(RelType.Workbook));
                ThemePartWriter.GenerateContent(themePart, (XLTheme)Theme);
            }
            else
            {
                ThemePartWriter.UpdateColors(workbookPart.ThemePart, (XLTheme)Theme, SavedTheme);
            }

            var savedTheme = (XLTheme)Theme with { };
            context.SourceActions.Add(() => SavedTheme = savedTheme);

            // Custom properties
            if (CustomProperties.Any() || ((XLCustomProperties)CustomProperties).Unsupported.Count > 0)
            {
                var customFilePropertiesPart =
                    document.CustomFilePropertiesPart ?? document.AddNewPart<CustomFilePropertiesPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

                CustomFilePropertiesPartWriter.GenerateContent(customFilePropertiesPart, this);
            }
            else
            {
                if (document.CustomFilePropertiesPart != null)
                    document.DeletePart(document.CustomFilePropertiesPart);
            }
            SetPackageProperties(document);
        }

        private bool DeleteExistingCommentsShapes(VmlDrawingPart? vmlDrawingPart)
        {
            if (vmlDrawingPart == null)
                return false;

            // Nuke the VmlDrawingPart elements for comments.
            using (var vmlStream = vmlDrawingPart.GetStream(FileMode.Open))
            {
                var xdoc = XDocumentExtensions.Load(vmlStream);
                if (xdoc?.Root is { } root)
                    return DeleteCommentsShapes(vmlStream, xdoc, root);
            }

            // The text is not valid XML. Keep it without the comment shapes.
            using (var vmlStream = vmlDrawingPart.GetStream(FileMode.Open))
            {
                var text = VmlDrawingText.Read(vmlStream);
                var otherText = VmlDrawingText.RemoveCommentShapes(text);
                if (otherText.Length == text.Length)
                    return true;

                VmlDrawingText.Write(vmlStream, otherText);
                return VmlDrawingText.HasShapes(otherText);
            }

            static bool DeleteCommentsShapes(Stream vmlStream, XDocument xdoc, XElement root)
            {
                // Remove existing shapes for comments
                var vmlRoot = GetVmlRoot(root);
                vmlRoot
                    .Elements()
                    .Where(IsCommentShape)
                    .Remove();

                // A text box that is not a comment can use the same shape type.
                var usedTypes = root.Descendants().Select(e => e.Attribute("type")?.Value).ToHashSet();
                vmlRoot
                    .Elements()
                    .Where(e => e.Name.LocalName == "shapetype" &&
                                e.Attribute("id")?.Value is { } id &&
                                IsCommentShapeTypeId(id) &&
                                !usedTypes.Contains("#" + id))
                    .Remove();

                // The new content can be shorter than the old content.
                vmlStream.SetLength(0);

                using (var writer = new XmlTextWriter(vmlStream, Encoding.UTF8))
                {
                    var contents = xdoc.ToStringCrLf();
                    writer.WriteRaw(contents);
                }

                return vmlRoot.HasElements || root.Elements().Any(e => e != vmlRoot);
            }
        }

        private void SetPackageProperties(OpenXmlPackage document)
        {
            var created = Properties.Created == DateTime.MinValue ? DateTime.Now : Properties.Created;
            var modified = Properties.Modified == DateTime.MinValue ? DateTime.Now : Properties.Modified;
            document.PackageProperties.Created = created;
            document.PackageProperties.Modified = modified;

#if true // Workaround: https://github.com/OfficeDev/Open-XML-SDK/issues/235

            if (Properties.LastModifiedBy == null) document.PackageProperties.LastModifiedBy = "";
            if (Properties.Author == null) document.PackageProperties.Creator = "";
            if (Properties.Title == null) document.PackageProperties.Title = "";
            if (Properties.Subject == null) document.PackageProperties.Subject = "";
            if (Properties.Category == null) document.PackageProperties.Category = "";
            if (Properties.Keywords == null) document.PackageProperties.Keywords = "";
            if (Properties.Comments == null) document.PackageProperties.Description = "";
            if (Properties.Status == null) document.PackageProperties.ContentStatus = "";

#endif

            document.PackageProperties.LastModifiedBy = Properties.LastModifiedBy;

            document.PackageProperties.Creator = Properties.Author;
            document.PackageProperties.Title = Properties.Title;
            document.PackageProperties.Subject = Properties.Subject;
            document.PackageProperties.Category = Properties.Category;
            document.PackageProperties.Keywords = Properties.Keywords;
            document.PackageProperties.Description = Properties.Comments;
            document.PackageProperties.ContentStatus = Properties.Status;
        }

        private static void SynchronizePivotTableParts(WorkbookPart workbookPart, IReadOnlyList<IXLPivotTable> allPivotTables, SaveContext context)
        {
            var workbook = workbookPart.Workbook ?? throw new InvalidOperationException("The workbook part has no workbook.");
            RemoveUnusedPivotCacheDefinitionParts(workbookPart, workbook, allPivotTables);
            AddUsedPivotCacheDefinitionParts(workbookPart, allPivotTables, context);

            // Ensure this in workbook.xml:
            //  <pivotCaches>
            //    <pivotCache cacheId="13" r:id="rId3"/>
            //  </pivotCaches>

            context.PivotSourceCacheId = 0;
            var xlUsedCaches = allPivotTables.Select(pt => pt.PivotCache).Distinct().Cast<XLPivotCache>().ToList();
            if (xlUsedCaches.Any())
            {
                // Recreate the workbook pivot cache references to remove previous gunk
                var pivotCaches = new PivotCaches();
                workbook.PivotCaches = pivotCaches;

                foreach (var source in xlUsedCaches)
                {
                    var cacheId = context.PivotSourceCacheId++;
                    source.CacheId = cacheId;
                    var pivotCache = new PivotCache { CacheId = cacheId, Id = source.WorkbookCacheRelId };
                    pivotCaches.AppendChild(pivotCache);
                }
            }
            else
            {
                // Remove empty pivot cache part
                if (workbook.PivotCaches is not null)
                {
                    workbook.RemoveChild(workbook.PivotCaches);
                }
            }

            // Remove pivot cache parts that are a part of the loaded document, but aren't used by a pivot table of the xlWorkbook
            // part of the first phase of saving
            static void RemoveUnusedPivotCacheDefinitionParts(WorkbookPart workbookPart, Workbook workbook, IReadOnlyList<IXLPivotTable> allPivotTables)
            {
                var workbookCacheRelIds = allPivotTables
                    .Select(pt => pt.PivotCache.CastTo<XLPivotCache>().WorkbookCacheRelId)
                    .Distinct()
                    .ToList();

                var orphanedParts = workbookPart
                    .GetPartsOfType<PivotTableCacheDefinitionPart>()
                    .Where(pcdp => !workbookCacheRelIds.Contains(workbookPart.GetIdOfPart(pcdp)))
                    .ToList();

                foreach (var orphanPart in orphanedParts)
                {
                    if (orphanPart.PivotTableCacheRecordsPart is { } recordsPart)
                        orphanPart.DeletePart(recordsPart);
                    workbookPart.DeletePart(orphanPart);
                }

                // Remove deleted pivot cache parts
                if (workbook.PivotCaches is not null)
                {
                    // A pivot cache without a relationship id has no part.
                    workbook.PivotCaches.Elements<PivotCache>()
                        .Where(pc => pc.Id?.Value is not { } cacheRelId || !workbookPart.HasPartWithId(cacheRelId))
                        .ToList()
                        .ForEach(pc => pc.Remove());
                }
            }

            static void AddUsedPivotCacheDefinitionParts(WorkbookPart workbookPart, IReadOnlyList<IXLPivotTable> allPivotTables, SaveContext context)
            {
                // Add ids and part for the caches to workbooks
                // We might get a XLPivotSource with an id of apart that isn't in the file (e.g. loaded from a file and saved to a different one).
                var newPivotSources = allPivotTables
                    .Select(pt => pt.PivotCache.CastTo<XLPivotCache>())
                    .Where(ps => !workbookPart.HasPartWithId<PivotTableCacheDefinitionPart>(ps.WorkbookCacheRelId))
                    .Distinct()
                    .ToList();

                foreach (var pivotSource in newPivotSources)
                {
                    var cacheRelId = context.RelIdGenerator.GetNext(RelType.Workbook);
                    pivotSource.WorkbookCacheRelId = cacheRelId;

                    workbookPart.AddNewPart<PivotTableCacheDefinitionPart>(pivotSource.WorkbookCacheRelId);
                }
            }
        }

        private void GeneratePivotCaches(WorkbookPart workbookPart, SaveContext context)
        {
            var pivotTables = WorksheetsInternal.SelectMany<XLWorksheet, XLPivotTable>(ws => ws.PivotTables);

            var xlPivotCaches = pivotTables.Select(pt => pt.PivotCache).Distinct();
            foreach (var xlPivotCache in xlPivotCaches)
            {
                Debug.Assert(workbookPart.Workbook?.PivotCaches is not null);
                var cacheRelId = xlPivotCache.WorkbookCacheRelId;
                if (String.IsNullOrEmpty(cacheRelId))
                    throw new InvalidOperationException("The pivot cache has no relationship id.");

                var pivotTableCacheDefinitionPart = (PivotTableCacheDefinitionPart)workbookPart.GetPartById(cacheRelId);

                PivotTableCacheDefinitionPartWriter.GenerateContent(pivotTableCacheDefinitionPart, xlPivotCache, context);

                var pivotTableCacheRecordsPart = pivotTableCacheDefinitionPart.GetPartsOfType<PivotTableCacheRecordsPart>().Any()
                    ? pivotTableCacheDefinitionPart.GetPartsOfType<PivotTableCacheRecordsPart>().Single()
                    : pivotTableCacheDefinitionPart.AddNewPart<PivotTableCacheRecordsPart>(PivotTableCacheDefinitionPartWriter.GetRecordsRelId(xlPivotCache));

                PivotCacheRecordsWriter.WriteContent(pivotTableCacheRecordsPart, xlPivotCache);
            }
        }

        /// <summary>
        /// Delete the parts of pivot tables that the worksheet no longer has. The part of a deleted pivot
        /// table refers to a pivot cache that the workbook can no longer have.
        /// </summary>
        private static void DeleteRemovedPivotTableParts(WorksheetPart worksheetPart, XLWorksheet xlWorksheet)
        {
            var usedRelIds = new HashSet<String?>();
            foreach (var pivotTable in xlWorksheet.PivotTables)
                usedRelIds.Add(pivotTable.RelId);

            foreach (var pivotTablePart in worksheetPart.PivotTableParts.ToList())
            {
                if (!usedRelIds.Contains(worksheetPart.GetIdOfPart(pivotTablePart)))
                    worksheetPart.DeletePart(pivotTablePart);
            }
        }

        private static void GeneratePivotTables(
            WorkbookPart workbookPart,
            WorksheetPart worksheetPart,
            XLWorksheet xlWorksheet,
            SaveContext context)
        {
            foreach (var pt in xlWorksheet.PivotTables)
            {
                PivotTablePart pivotTablePart;
                if (!worksheetPart.HasPartWithId<PivotTablePart>(pt.RelId))
                {
                    var relId = context.RelIdGenerator.GetNext(RelType.Workbook);
                    pt.RelId = relId;
                    pivotTablePart = worksheetPart.AddNewPart<PivotTablePart>(relId);
                }
                else
                    pivotTablePart = (PivotTablePart)worksheetPart.GetPartById(pt.RelId!);

                var pivotSource = pt.PivotCache;
                var cacheRelId = pivotSource.WorkbookCacheRelId ?? throw new InvalidOperationException("The pivot cache has no relationship id.");
                var cachePart = workbookPart.GetPartById(cacheRelId);
                var pivotTableCacheDefinitionPart = pivotTablePart.PivotTableCacheDefinitionPart;
                if (!cachePart.Equals(pivotTableCacheDefinitionPart))
                {
                    if (pivotTableCacheDefinitionPart is not null)
                        pivotTablePart.DeletePart(pivotTableCacheDefinitionPart);
                    pivotTablePart.CreateRelationshipToPart(cachePart, context.RelIdGenerator.GetNext(XLWorkbook.RelType.Workbook));
                }

                PivotTableDefinitionPartWriter2.WriteContent(pivotTablePart, pt, context);
            }
        }

    }
}
