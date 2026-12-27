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
using System.Runtime.Versioning;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using Path = System.IO.Path;
using ClosedXML.Excel.IO;
using System.Diagnostics;
using Microsoft.Win32.SafeHandles;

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

        /// <summary>
        /// Save to a file. The save writes the file only after the last step of the save that does not depend on the file. So a
        /// failed save does not change an existing file.
        /// </summary>
        private void SaveToFile(String filePath, SaveOptions options)
        {
            var documentType = GetSpreadsheetDocumentType(filePath);

            filePath = Path.GetFullPath(filePath);
            var attributes = GetFileAttributes(filePath);
            var exists = attributes is not null;

            // The system follows the links to an existing file, but it does not make a file or a directory behind a link.
            if (!exists && (new FileInfo(filePath).LinkTarget is not null || !Directory.Exists(Path.GetDirectoryName(filePath))))
                filePath = GetRealPath(filePath);

            // A new workbook does not replace a read-only file. In the other cases, the access rights of the process decide.
            if (_loadSource == XLLoadSource.New && attributes?.HasFlag(FileAttributes.ReadOnly) == true)
                throw new UnauthorizedAccessException($"Access to the path '{filePath}' is denied, the file is read-only.");

            // Without its source file, the workbook writes a new file from its model.
            var hasSource = exists || !IsSourceFile(filePath);
            var (package, context) = SaveToMemory(options, documentType, hasSource);
            using (package)
            {
                try
                {
                    var directoryName = Path.GetDirectoryName(filePath);
                    if (!string.IsNullOrWhiteSpace(directoryName)) Directory.CreateDirectory(directoryName);

                    if (exists)
                    {
                        using var file = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                        ReplaceContent(file, package, IsSourceFile(filePath));
                    }
                    else
                    {
                        CreateFile(filePath, package, hasSource && _loadSource == XLLoadSource.File ? OriginalFile : null);
                    }
                }
                catch
                {
                    Run(context.UndoActions);
                    throw;
                }
            }

            Run(context.SourceActions);
        }

        /// <summary>
        /// Get the attributes of the file that the system finds for the path, or <c>null</c> if there is no file. On Linux,
        /// <see cref="File.Exists"/> is also true for a link without a target.
        /// </summary>
        private static FileAttributes? GetFileAttributes(String filePath)
        {
            try
            {
                using var file = File.OpenHandle(filePath, share: FileShare.ReadWrite | FileShare.Delete);
                return File.GetAttributes(file);
            }
            catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
            {
                return null;
            }
        }

        private Boolean IsSourceFile(String filePath)
        {
            if (_loadSource != XLLoadSource.File)
                return false;

            // The other systems can have two files with names that differ only by their case.
            var ignoresCase = OperatingSystem.IsWindows() || OperatingSystem.IsMacOS();
            var comparison = ignoresCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            return String.Equals(GetRealPath(OriginalFile), GetRealPath(filePath), comparison);
        }

        /// <summary>
        /// Get the full path of a file without symbolic links, as the system finds the file. The file can be missing.
        /// </summary>
        /// <remarks>
        /// The target of a link can be relative to the real path of its directory, and this directory can also be a link. The
        /// methods of .NET remove <c>..</c> from the text of the path and then get a different file.
        /// </remarks>
        private static String GetRealPath(String filePath)
        {
            // A link can refer to itself. Then the open of the file throws. Linux has the same limit.
            const Int32 maxLinks = 40;
            var links = 0;
            var realPath = String.Empty;
            var names = new Stack<String>();
            AddNames(Path.GetFullPath(filePath));
            while (names.TryPop(out var name))
            {
                if (name == "..")
                {
                    realPath = Path.GetDirectoryName(realPath) ?? realPath;
                    continue;
                }

                var path = Path.Join(realPath, name);
                if (links < maxLinks && new FileInfo(path).LinkTarget is { } target && !IsVolume(target))
                {
                    links++;
                    AddNames(target);
                }
                else
                {
                    realPath = path;
                }
            }

            return realPath;

            // Windows can show a volume in a directory. The target is then the name of the volume, and not a path.
            static Boolean IsVolume(String target) => OperatingSystem.IsWindows() && target.StartsWith("Volume{", StringComparison.OrdinalIgnoreCase);

            void AddNames(String path)
            {
                var root = Path.GetPathRoot(path)!;
                // On Windows, a target such as \dir\file.xlsx starts at the root of the drive with the link.
                if (root.Length > 0)
                    realPath = realPath.Length > 0 ? Path.GetFullPath(root, realPath) : root;

                foreach (var name in path[root.Length..].Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries).Reverse())
                {
                    if (name != ".")
                        names.Push(name);
                }
            }
        }

        /// <summary>
        /// Write the <paramref name="package"/> to a new file. If the write fails, the method deletes the file.
        /// </summary>
        /// <param name="filePath">The path of the new file.</param>
        /// <param name="package">The content.</param>
        /// <param name="sourcePath">The file that gives its permissions to the new file on Unix, or <c>null</c>.</param>
        internal static void CreateFile(String filePath, MemoryStream package, String? sourcePath)
        {
            var options = new FileStreamOptions { Mode = FileMode.CreateNew, Access = FileAccess.Write, Share = FileShare.None };
            UnixFileMode? permissions = null;
            if (!OperatingSystem.IsWindows() && sourcePath is not null)
            {
                // The new file must never have more permissions than its source, also not before the end of the write. The
                // write permission of the owner is an exception, because the next save writes to the file.
                permissions = File.GetUnixFileMode(sourcePath) | UnixFileMode.UserWrite;
                options.UnixCreateMode = permissions;
            }

            using var file = new FileStream(filePath, options);
            try
            {
                if (!OperatingSystem.IsWindows() && permissions is not null)
                    AddPermissions(file.SafeFileHandle, permissions.Value);

                package.CopyTo(file);
                file.Flush();
            }
            catch
            {
                file.Dispose();
                File.Delete(filePath);
                throw;
            }

            // The mask of the process can remove permissions from the new file.
            [UnsupportedOSPlatform("windows")]
            static void AddPermissions(SafeFileHandle handle, UnixFileMode permissions)
            {
                if (File.GetUnixFileMode(handle) == permissions)
                    return;

                try
                {
                    File.SetUnixFileMode(handle, permissions);
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    // Some file systems have no permissions, e.g. FAT. The file is complete without this change.
                }
            }
        }

        /// <summary>
        /// Save to the stream that is the source of the workbook. A failed save does not change the stream.
        /// </summary>
        private void SaveToSource(Stream source, SaveOptions options)
        {
            if (!source.CanWrite)
                throw new OpenXmlPackageException("The stream was not opened for writing.");

            var (package, context) = SaveToMemory(options);
            using (package)
            {
                try
                {
                    ReplaceContent(source, package, isSource: true);
                }
                catch
                {
                    Run(context.UndoActions);
                    throw;
                }
            }

            Run(context.SourceActions);
        }

        /// <summary>
        /// Write the <paramref name="package"/> to a file or stream that has other content. If the write fails, the method writes the
        /// old content again.
        /// </summary>
        /// <param name="target">The file or the stream.</param>
        /// <param name="package">The new content.</param>
        /// <param name="isSource">Is the target the source of the workbook? If the write of the old content also fails, the target can
        /// have only a part of a package. Then the workbook uses the old package in memory, so that the next save has a complete
        /// source.</param>
        private void ReplaceContent(Stream target, MemoryStream package, Boolean isSource)
        {
            // The save already read the source, but a kept copy needs memory during the full save.
            var oldContent = new Byte[target.Length];
            target.Position = 0;
            target.ReadExactly(oldContent);
            try
            {
                Write(package.GetBuffer().AsSpan(0, checked((Int32)package.Length)));
            }
            catch
            {
                try
                {
                    Write(oldContent);
                }
                catch when (isSource)
                {
                    UseAsSource(new MemoryStream(oldContent));
                }
                catch
                {
                    // The first exception has the reason.
                }

                throw;
            }

            void Write(ReadOnlySpan<Byte> content)
            {
                // A stream that can't grow throws here, before the write changes a byte.
                if (content.Length > target.Length)
                    target.SetLength(content.Length);

                target.Position = 0;
                target.Write(content);
                RemoveDataAfterPackage(target);
                target.Flush();
            }
        }

        /// <summary>
        /// Write the workbook to a package in memory. If the write fails, the workbook agrees with its source again.
        /// </summary>
        /// <param name="package">The package. The method disposes it.</param>
        /// <param name="options">The options of the save.</param>
        /// <returns>The context of the save. The caller must run its <see cref="SaveContext.SourceActions"/> after the last step that can
        /// fail, or its <see cref="SaveContext.UndoActions"/> if such a step fails.</returns>
        private SaveContext WriteParts(SpreadsheetDocument package, SaveOptions options)
        {
            var context = new SaveContext();
            try
            {
                using (package)
                {
                    CreateParts(package, options, context);
                    if (options.ValidatePackage) Validate(package);
                    RemoveSignatures(package);
                }

                return context;
            }
            catch
            {
                Run(context.UndoActions);
                throw;
            }
        }

        private static void Run(List<Action> actions) => actions.ForEach(static action => action());

        /// <summary>
        /// Remove the digital signatures of the package. The save writes the parts again and does not compare them with the
        /// signed hashes. The signature of a VBA project belongs to the VBA project, and the save does not change that
        /// project.
        /// </summary>
        private static void RemoveSignatures(SpreadsheetDocument package)
        {
            if (package.DigitalSignatureOriginPart is { } originPart)
                package.DeletePart(originPart);
        }

        // http://blogs.msdn.com/b/vsod/archive/2010/02/05/how-to-delete-a-worksheet-from-excel-using-open-xml-sdk-2-0.aspx
        private static void DeleteSheetAndDependencies(WorkbookPart wbPart, string sheetId, XLWorksheets worksheets)
        {
            // A workbook part without a workbook has no sheets to delete.
            if (wbPart.Workbook is not { } workbook)
                return;

            // Two sheets of a loaded file can have the same relationship.
            var deletedSheets = workbook.Descendants<Sheet>().Where(s => s.Id == sheetId && !worksheets.Contains(s)).ToList();
            if (deletedSheets.Count == 0)
                return;

            // Remove the sheet reference from the workbook.
            deletedSheets.ForEach(sheet => sheet.Remove());

            // A part can have more than one relationship. Delete each relationship without a sheet. The package deletes the part after
            // its last relationship.
            var worksheetPart = wbPart.GetPartById(sheetId);
            var usedIds = workbook.Descendants<Sheet>().Select(s => s.Id?.Value).ToHashSet();
            foreach (var part in wbPart.Parts.Where(p => p.OpenXmlPart == worksheetPart && !usedIds.Contains(p.RelationshipId)).ToList())
                wbPart.DeletePart(part.RelationshipId);

            //Get the DefinedNames
            var definedNames = workbook.Descendants<DefinedNames>().FirstOrDefault();
            if (definedNames != null)
            {
                List<DefinedName> defNamesToDelete = new List<DefinedName>();

                foreach (var Item in definedNames.OfType<DefinedName>())
                {
                    // This condition checks to delete only those names which are part of Sheet in question
                    if (deletedSheets.Exists(sheet => Item.Text.Contains(sheet.Name + "!")))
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
            SheetElementRepair.Repair(workbookPart);

            var worksheets = WorksheetsInternal;

            // The later synchronization of the pivot cache parts deletes the caches that only the deleted sheets used.
            worksheets.Deleted.ToList().ForEach(relId => DeleteSheetAndDependencies(workbookPart, relId, worksheets));

            // The next save must not delete the sheets again. A failed save does not change the source.
            context.SourceActions.Add(worksheets.Deleted.Clear);

            using var heldNames = CalculateHeaderCells();
            TableSlicerWriter.FindCachesToDelete(workbookPart, this, context);

            // Ensure all RelId's have been added to the context
            context.RelIdGenerator.AddExistingValues(workbookPart, this);

            var extendedFilePropertiesPart = document.ExtendedFilePropertiesPart ??
                                             document.AddNewPart<ExtendedFilePropertiesPart>(
                                                 context.RelIdGenerator.GetNext(RelType.Workbook));

            ExtendedFilePropertiesPartWriter.GenerateContent(extendedFilePropertiesPart, this, context);

            // The writer of a sheet goes through the used cells, so the spill must fill the cells before.
            if (options.EvaluateFormulasBeforeSaving)
                CalcEngine.CalculateSpills(this);

            if (WorksheetsInternal.Any<XLWorksheet>(x => x.Internals.CellsCollection.FormulaSlice.Spills.Count > 0))
                context.DynamicArrayMetaIndex = DynamicArrayMetadata.EnsureIndex(workbookPart, context);

            WorkbookPartWriter.GenerateContent(workbookPart, this, options, context);
            ExternalLinkWriter.Write(workbookPart, ExternalBooks, ProgramLinks, context);

            var workbookStylesPart = workbookPart.WorkbookStylesPart ??
                                     workbookPart.AddNewPart<WorkbookStylesPart>(
                                         context.RelIdGenerator.GetNext(RelType.Workbook));

            new StylesWriter().WriteContent(workbookStylesPart, XmlToEnumMapper.Instance, Styles, this, context);

            var sharedStringTablePart = workbookPart.SharedStringTablePart ??
                                        workbookPart.AddNewPart<SharedStringTablePart>(
                                            context.RelIdGenerator.GetNext(RelType.Workbook));

            SharedStringTableWriter.GenerateSharedStringTablePartContent(this, sharedStringTablePart, context);

            var allPivotTables = WorksheetsInternal.SelectMany<XLWorksheet, IXLPivotTable>(ws => ws.PivotTables).ToList();

            // The save writes the fields of the caches of the worksheets again.
            foreach (var relId in allPivotTables.Select(pt => pt.PivotCache.CastTo<XLPivotCache>().WorkbookCacheRelId).Distinct())
            {
                if (relId is not null && workbookPart.TryGetPartById(relId, out var cachePart) &&
                    cachePart is PivotTableCacheDefinitionPart pivotTableCacheDefinitionPart)
                    // A part without a definition or fields has no fields to remove.
                    pivotTableCacheDefinitionPart.PivotCacheDefinition?.CacheFields?.RemoveAllChildren();
            }

            // Phase 1 - Synchronize all pivot cache parts in the document, so each
            // source that will be saved has all required parts created and relationship
            // ids are set (in this case `Workbook.PivotCaches` relationship table).
            // Only sources that are used by a table are saved.
            SynchronizePivotTableParts(workbookPart, allPivotTables, PivotCachesInternal, context);
            PivotTablesWithoutWorksheet.UpdateIds(workbookPart, context);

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
                    // The source of the workbook still has the part after a failed save.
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
            }

            TableSlicerWriter.DeleteCaches(workbookPart, context);
            DrawingReferenceWriter.UpdateReferences(workbookPart, this, context);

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

        private static void SynchronizePivotTableParts(WorkbookPart workbookPart, IReadOnlyList<IXLPivotTable> allPivotTables, XLPivotCaches allCaches, SaveContext context)
        {
            var workbook = workbookPart.Workbook ?? throw new InvalidOperationException("The workbook part has no workbook.");
            var xlUsedCaches = allPivotTables.Select(pt => pt.PivotCache).Distinct().Cast<XLPivotCache>().ToList();
            var usedCacheParts = xlUsedCaches.Select(GetCachePart).OfType<OpenXmlPart>().ToHashSet();
            var cachesWithoutWorksheet = PivotCachesWithoutWorksheet.Find(workbookPart, workbook, usedCacheParts, context);
            RemoveUnusedPivotCacheDefinitionParts(workbookPart, workbook, usedCacheParts, cachesWithoutWorksheet);
            foreach (var cache in allCaches)
            {
                if (GetCachePart(cache) is { } cachePart && !usedCacheParts.Contains(cachePart))
                    PivotTableCacheDefinitionPartWriter.UpdateContent(cachePart, cache, context);
            }

            AddUsedPivotCacheDefinitionParts(workbookPart, allPivotTables, context);

            // Ensure this in workbook.xml:
            //  <pivotCaches>
            //    <pivotCache cacheId="13" r:id="rId3"/>
            //  </pivotCaches>

            context.PivotSourceCacheId = 0;
            var keptEntries = workbook.PivotCaches?.Elements<PivotCache>().Where(entry => !usedCacheParts.Contains(workbookPart.GetPartById(entry.Id!))).ToList() ?? [];
            if (xlUsedCaches.Count > 0 || keptEntries.Count > 0)
            {
                // Recreate the workbook pivot cache references to remove previous gunk
                keptEntries.ForEach(entry => entry.Remove());
                var pivotCaches = new PivotCaches(keptEntries);
                workbook.PivotCaches = pivotCaches;

                foreach (var source in xlUsedCaches)
                {
                    var cacheId = cachesWithoutWorksheet.GetCacheId(workbookPart.GetPartById(source.WorkbookCacheRelId!), context);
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

            // The id of a cache can be the id of a part that the package does not have.
            PivotTableCacheDefinitionPart? GetCachePart(XLPivotCache cache)
            {
                return cache.WorkbookCacheRelId is { } relId && workbookPart.TryGetPartById(relId, out var part) ? part as PivotTableCacheDefinitionPart : null;
            }

            // Remove pivot cache parts that are a part of the loaded document, but aren't used by a pivot table of the xlWorkbook
            // or by something outside of the worksheets. Part of the first phase of saving.
            static void RemoveUnusedPivotCacheDefinitionParts(WorkbookPart workbookPart, Workbook workbook, IReadOnlySet<OpenXmlPart> usedCacheParts, PivotCachesWithoutWorksheet cachesWithoutWorksheet)
            {
                // The workbook part can have two relationships to one part. The part goes with its last relationship.
                var orphanedParts = workbookPart.Parts
                    .Where(part => part.OpenXmlPart is PivotTableCacheDefinitionPart && !usedCacheParts.Contains(part.OpenXmlPart) && !cachesWithoutWorksheet.Contains(part.OpenXmlPart))
                    .ToList();

                foreach (var orphanPart in orphanedParts)
                {
                    if (((PivotTableCacheDefinitionPart)orphanPart.OpenXmlPart).PivotTableCacheRecordsPart is { } recordsPart)
                        orphanPart.OpenXmlPart.DeletePart(recordsPart);
                    workbookPart.DeletePart(orphanPart.RelationshipId);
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
