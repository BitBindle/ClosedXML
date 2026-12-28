using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Formatting;
using ClosedXML.Excel.IO;
using ClosedXML.IO;
using ClosedXML.Parser;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Op = DocumentFormat.OpenXml.CustomProperties;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel
{
    using Ap;
    using ClosedXML.IO;
    using Drawings;
    using Op;

    public partial class XLWorkbook
    {
        private void Load(String file)
        {
            LoadSheets(file);
        }

        private void Load(Stream stream)
        {
            LoadSheets(stream);
        }

        private void LoadSheets(String fileName)
        {
            if (LoadPackage(fileName) is { } copy)
                UseTransitionalSource(copy);
        }

        private void LoadSheets(Stream stream)
        {
            using (var dSpreadsheet = SpreadsheetDocument.Open(stream, false))
            {
                if (TryLoadTransitional(dSpreadsheet))
                    return;
            }

            UseTransitionalSource(LoadStrictPackage(stream));
        }

        private void LoadSheetsFromTemplate(String fileName)
        {
            LoadPackage(fileName)?.Dispose();

            // If we load a workbook as a template, we have to treat it as a "new" workbook.
            // The original file will NOT be copied into place before changes are applied
            // Hence all loaded RelIds have to be cleared
            ResetAllRelIds();
        }

        /// <summary>
        /// Load a package in the strict format or in the transitional format.
        /// </summary>
        /// <returns>The transitional copy of a strict package, or <c>null</c> for a transitional package.</returns>
        private MemoryStream? LoadPackage(String fileName)
        {
            using (var dSpreadsheet = SpreadsheetDocument.Open(fileName, false))
            {
                if (TryLoadTransitional(dSpreadsheet))
                    return null;
            }

            using var stream = new FileStream(fileName, FileMode.Open, FileAccess.Read, FileShare.Read);
            return LoadStrictPackage(stream);
        }

        private Boolean TryLoadTransitional(SpreadsheetDocument dSpreadsheet)
        {
            if (dSpreadsheet.StrictRelationshipFound)
                return false;

            LoadSpreadsheetDocument(dSpreadsheet, isStrict: false);
            return true;
        }

        /// <summary>
        /// Load a package in the strict format through a transitional copy in memory.
        /// </summary>
        /// <returns>The transitional copy.</returns>
        private MemoryStream LoadStrictPackage(Stream stream)
        {
            var copy = new MemoryStream();
            try
            {
                StrictPackageConverter.WriteTransitional(stream, copy);
                using var dSpreadsheet = SpreadsheetDocument.Open(copy, false);
                LoadSpreadsheetDocument(dSpreadsheet, isStrict: true);
                return copy;
            }
            catch
            {
                copy.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Use the transitional copy as the source of the next save. A save writes transitional parts, and a package
        /// must not have parts in both formats. The file or the stream of the user stays the target of the save.
        /// </summary>
        private void UseTransitionalSource(MemoryStream copy)
        {
            _loadSource = XLLoadSource.Stream;
            _originalStream = copy;
            _originalStreamIsCopy = true;
        }

        /// <summary>
        /// Does the workbook use the date system of the strict format that has all ISO 8601 dates? The OpenXML SDK does
        /// not know the attribute. Excel always writes <c>0</c> to a strict file.
        /// </summary>
        private static Boolean HasFullDateRange(WorkbookProperties? properties)
        {
            return properties is not null &&
                   properties.GetAttributes().Any(attribute => attribute is { LocalName: OpenXmlConst.DateCompatibility, Value: "0" or "false" });
        }

        private void ResetAllRelIds()
        {
            foreach (var pc in PivotCachesInternal)
                pc.WorkbookCacheRelId = null;

            // The new package has the pictures. It does not have the parts of the charts, the shapes and the controls. It also does not
            // have the parts of the other sheets, for example of a chart sheet.
            DrawingReferences.HasReferences = false;
            UnsupportedSheets.Clear();
            var position = 1;
            var orderedSheets = WorksheetsInternal.OrderBy<XLWorksheet, Int32>(ws => ws.Position).ToList();
            foreach (var ws in orderedSheets)
                ws._position = position++;

            // A workbook must have a visible sheet. The only visible sheet of the template can be a chart sheet.
            if (orderedSheets.Count > 0 && orderedSheets.All(ws => ws.Visibility != XLWorksheetVisibility.Visible))
                orderedSheets[0].Visibility = XLWorksheetVisibility.Visible;

            var sheetId = 1u;
            foreach (var ws in WorksheetsInternal)
            {
                // Ensure unique sheetId for each sheet. 
                ws.SheetId = sheetId++;
                ws.RelId = null;
                ws.LegacyDrawingId = null;

                foreach (var pt in ws.PivotTables.Cast<XLPivotTable>())
                {
                    pt.CacheDefinitionRelId = null;
                    pt.RelId = null;
                }

                foreach (var picture in ws.Pictures.Cast<XLPicture>())
                {
                    picture.RelId = null;
                    picture.SavedAnchor = null;

                    // The workbook does not have the VBA project of the template.
                    picture.Template = picture.Template?.WithoutMacro();
                    DrawingReferences.HasReferences |= picture.Template is { HasLink: true };
                }

                foreach (var table in ws.Tables.Cast<XLTable>())
                    table.RelId = null;
            }
        }

        private void LoadSpreadsheetDocument(SpreadsheetDocument dSpreadsheet, Boolean isStrict)
        {
            CalcEngine.OnLoading();
            ShapeIdManager = new XLIdManager();
            SetProperties(dSpreadsheet);

            var workbookPart = dSpreadsheet.WorkbookPart ?? throw PartStructureException.RequiredElementIsMissing("workbook");
            var workbook = workbookPart.Workbook ?? throw PartStructureException.RequiredElementIsMissing("workbook");
            var context = new LoadContext
            {
                DynamicArrayMetaIndexes = DynamicArrayMetadata.GetIndexes(workbookPart),
                HasFullDateRange = HasFullDateRange(workbook.WorkbookProperties),
                IsStrict = isStrict
            };

            LoadWorkbookTheme(workbookPart.ThemePart, this);
            SavedTheme = (XLTheme)Theme with { };

            if (dSpreadsheet.CustomFilePropertiesPart?.Properties is { } customFileProperties)
            {
                foreach (var customFileProperty in customFileProperties.Elements<CustomDocumentProperty>())
                    ((XLCustomProperties)CustomProperties).Load(customFileProperty);
            }

            var wbProps = workbook.WorkbookProperties;
            if (wbProps != null)
                Use1904DateSystem = OpenXmlHelper.GetBooleanValueAsBool(wbProps.Date1904, false);

            var wbFilesharing = workbook.FileSharing;
            if (wbFilesharing != null)
            {
                FileSharing.ReadOnlyRecommended = OpenXmlHelper.GetBooleanValueAsBool(wbFilesharing.ReadOnlyRecommended, false);
                FileSharing.UserName = wbFilesharing.UserName?.Value;
            }

            LoadWorkbookProtection(workbook.WorkbookProtection, this);

            var calculationProperties = workbook.CalculationProperties;
            if (calculationProperties != null)
            {
                var calculateMode = calculationProperties.CalculationMode;
                if (calculateMode != null)
                    CalculateMode = calculateMode.Value.ToClosedXml();

                var calculationOnSave = calculationProperties.CalculationOnSave;
                if (calculationOnSave != null)
                    CalculationOnSave = calculationOnSave.Value;

                var forceFullCalculation = calculationProperties.ForceFullCalculation;
                if (forceFullCalculation != null)
                    ForceFullCalculation = forceFullCalculation.Value;

                var fullCalculationOnLoad = calculationProperties.FullCalculationOnLoad;
                if (fullCalculationOnLoad != null)
                    FullCalculationOnLoad = fullCalculationOnLoad.Value;

                var fullPrecision = calculationProperties.FullPrecision;
                if (fullPrecision != null)
                    FullPrecision = fullPrecision.Value;

                var referenceMode = calculationProperties.ReferenceMode;
                if (referenceMode != null)
                    ReferenceStyle = referenceMode.Value.ToClosedXml();
            }

            var efp = dSpreadsheet.ExtendedFilePropertiesPart;
            if (efp != null && efp.Properties != null)
            {
                if (efp.Properties.GetFirstChild<Company>() is { } company)
                    Properties.Company = company.Text;

                if (efp.Properties.GetFirstChild<Manager>() is { } manager)
                    Properties.Manager = manager.Text;
            }

            foreach (var externalReference in workbook.ExternalReferences?.Elements<ExternalReference>() ?? [])
            {
                ExternalBooks.Add(ExternalLinkReader.Read(workbookPart, externalReference, CreateTreeReader, _graphicEngine, out var programLink));
                if (programLink is not null)
                    ProgramLinks.Add(ExternalBooks.Count, programLink);
            }

            // Styles part is optional and each workbook must have a default style
            var stylesPart = workbookPart.WorkbookStylesPart;
            if (stylesPart is not null)
            {
                using var xmlReader = CreateTreeReader(stylesPart);
                var stylesReader = new StylesReader(xmlReader, Styles);
                stylesReader.Load();
            }
            else
            {
                Styles.Initialize();
            }

            // Spec says each package must have exactly one SST part, but some packages don't have that.
            List<OneOf<string, XLImmutableRichText>> sst = [];
            var sstPart = workbookPart.GetPartsOfType<SharedStringTablePart>().FirstOrDefault();
            if (sstPart is not null)
            {
                using var sstXmlReader = CreateTreeReader(sstPart);
                var sstReader = new SstReader(sstXmlReader, Styles);
                sst = sstReader.ParseSst();
            }

            // TODO Styles: Verify the column width is same as DefaultColumnWidth even if normal style is missing
            _columnWidth = XLHelper.CalculateColumnWidth(8, this);

            // We loop through the sheets in 2 passes: first just to add the sheets and second to add all the data for the sheets.
            // We do this mainly because it skips a very costly calculation invalidation step, but it also make things more consistent,
            // e.g. when reading calculations that reference other sheets, we know that those sheets always already exist.
            // That consistency point isn't required yet but could be taken advantage of in the future.
            var sheets = workbook.Sheets ?? throw PartStructureException.RequiredElementIsMissing("sheets");
            SheetElementRepair.Repair(workbookPart);
            Int32 position = 0;
            foreach (var dSheet in sheets.OfType<Sheet>())
            {
                position++;
                var sheetName = dSheet.Name?.Value ?? throw PartStructureException.MissingAttribute("name");
                var sheetId = dSheet.SheetId?.Value ?? throw PartStructureException.MissingAttribute("sheetId");
                var sheetRelId = dSheet.Id?.Value;

                if (string.IsNullOrEmpty(sheetRelId))
                {
                    // Some non-Excel producers create sheets with empty relId.
                    var emptySheet = WorksheetsInternal.Add(sheetName, position, sheetId);
                    if (dSheet.State != null)
                        emptySheet.Visibility = dSheet.State.Value.ToClosedXml();

                    continue;
                }

                // Although relationship to worksheet is most common, there can be other types
                // than worksheet, e.g. chartSheet. Since we can't load them, add them to list
                // of unsupported sheets and copy them when saving. See Codeplex #6932.
                var worksheetPart = workbookPart.GetPartById(sheetRelId) as WorksheetPart;
                if (worksheetPart == null)
                {
                    WorksheetsInternal.AddUnsupported(new UnsupportedSheet(this, sheetName) { SheetId = sheetId, Position = position });
                    continue;
                }

                var ws = WorksheetsInternal.Add(sheetName, position, sheetId);
                ws.RelId = sheetRelId;

                if (dSheet.State != null)
                    ws.Visibility = dSheet.State.Value.ToClosedXml();
            }

            var commentsWithoutShapeId = new List<XLComment>();
            var readVmlParts = new HashSet<VmlDrawingPart>();
            var calculatedColumnFormulas = new List<(XLTableField Field, CalculatedColumnFormula Formula)>();
            foreach (var dSheet in sheets.OfType<Sheet>())
            {
                var sheetName = dSheet.Name?.Value ?? throw PartStructureException.MissingAttribute("name");
                var sheetRelId = dSheet.Id?.Value;

                if (string.IsNullOrEmpty(sheetRelId))
                {
                    // Some non-Excel producers create sheets with empty relId.
                    continue;
                }

                // Although relationship to worksheet is most common, there can be other types
                // than worksheet, e.g. chartSheet. Since we can't load them, add them to list
                // of unsupported sheets and copy them when saving. See Codeplex #6932.
                var worksheetPart = workbookPart.GetPartById(sheetRelId) as WorksheetPart;
                if (worksheetPart == null)
                {
                    continue;
                }

                if (!WorksheetsInternal.TryGetWorksheet(sheetName, out var ws))
                {
                    // This shouldn't be possible, as all worksheets should have already been added in the loop before this loop
                    continue;
                }

                var worksheetPartReader = new WorksheetPartReader();
                worksheetPartReader.LoadWorksheet(ws, worksheetPart, sst, context);

                ws.ConditionalFormats.ReorderAccordingToOriginalPriority();
                ws.ExtensionRules.ReorderAccordingToOriginalPriority();

                #region LoadTables

                foreach (var tableDefinitionPart in worksheetPart.TableDefinitionParts)
                {
                    var relId = worksheetPart.GetIdOfPart(tableDefinitionPart);
                    var dTable = tableDefinitionPart.Table ?? throw PartStructureException.RequiredElementIsMissing("table");

                    String reference = dTable.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
                    // A formula refers to the display name. Another producer can write a different name.
                    String? displayName = dTable.DisplayName?.Value;
                    String tableName = (String.IsNullOrWhiteSpace(displayName) ? dTable.Name?.Value : displayName) ?? string.Empty;
                    if (String.IsNullOrWhiteSpace(tableName))
                        throw new InvalidDataException("The table name is missing.");

                    // Other producers can write a name that breaks a rule of Excel. Keep it as it is.
                    var tableRange = ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("ref", reference);
                    var hasHeaderRow = dTable.HeaderRowCount is null || dTable.HeaderRowCount.Value != 0;
                    // The only row of a table with a header row is not a totals row.
                    var hasTotalsRow = dTable.TotalsRowCount is { Value: > 0 } && (!hasHeaderRow || tableRange.RowCount() > 1);
                    // The insert of a row for the data would move the cells below the table, so the load keeps the area.
                    if (hasHeaderRow && tableRange.RowCount() == 1)
                        tableRange = AddFreeDataRow(worksheetPart, tableDefinitionPart, ws, tableRange);

                    var xlTable = (XLTable)ws.Table(tableRange, tableName, addToTables: true, setAutofilter: false, checkExcelNameRules: false, hasHeaderRow, hasOwnFields: true);
                    if (hasHeaderRow)
                        xlTable.WriteNamesToEmptyHeaderCells();

                    var tableColumns = dTable.TableColumns ?? throw PartStructureException.RequiredElementIsMissing("tableColumns");
                    xlTable.RelId = relId;
                    xlTable.Id = GetId(dTable.Id);
                    MaxTableId = Math.Max(MaxTableId, xlTable.Id ?? 0);
                    xlTable.Formats = new XLTableFormats(
                        GetDifferentialFormat(dTable.HeaderRowFormatId),
                        GetDifferentialFormat(dTable.DataFormatId),
                        GetDifferentialFormat(dTable.TotalsRowFormatId),
                        GetDifferentialFormat(dTable.HeaderRowBorderFormatId),
                        GetDifferentialFormat(dTable.BorderFormatId),
                        GetDifferentialFormat(dTable.TotalsRowBorderFormatId));
                    xlTable.CellStyles = new XLTableCellStyles(
                        GetStyleName(dTable.HeaderRowCellStyle),
                        GetStyleName(dTable.DataCellStyle),
                        GetStyleName(dTable.TotalsRowCellStyle));
                    xlTable.Comment = dTable.Comment?.Value;
                    xlTable.Extensions = (TableExtensionList?)dTable.GetFirstChild<TableExtensionList>()?.CloneNode(true);

                    // Add columns to the table
                    var xlFields = GetTableColumnNames(tableColumns, xlTable, hasHeaderRow)
                        .Select(xlTable.AddField)
                        .ToList();

                    if (hasHeaderRow)
                    {
                        // The file can have a header formula without a result. The field has the name of the table part until a
                        // calculation. The load does not calculate, because it did not read all sheets yet.
                        xlTable.SetMissingHeaderResults();
                        xlTable.InitializeAutoFilter();
                    }

                    // The load finds each field by its position, because the name of a field can be
                    // different from the name in the table part.
                    var fieldsAndColumns = xlFields.Zip(tableColumns.Cast<TableColumn>()).ToList();
                    foreach (var (xlField, tableColumn) in fieldsAndColumns)
                    {
                        xlField.Id = GetId(tableColumn.Id);
                        xlTable.MaxFieldId = Math.Max(xlTable.MaxFieldId, xlField.Id ?? 0);

                        if (tableColumn.HeaderRowDifferentialFormattingId is { } headerDxfId)
                            xlField.HeaderFormatValue = Styles.DifferentialFormats[checked((int)headerDxfId.Value)];

                        if (tableColumn.DataFormatId is { } dataDxfId)
                            xlField.DataFormatValue = Styles.DifferentialFormats[checked((int)dataDxfId.Value)];

                        if (tableColumn.TotalsRowDifferentialFormattingId is { } totalsDxfId)
                            xlField.TotalFormatValue = Styles.DifferentialFormats[checked((int)totalsDxfId.Value)];

                        xlField.CellStyles = new XLTableCellStyles(
                            GetStyleName(tableColumn.HeaderRowCellStyle),
                            GetStyleName(tableColumn.DataCellStyle),
                            GetStyleName(tableColumn.TotalsRowCellStyle));

                        if (tableColumn.CalculatedColumnFormula is { } columnFormula && !String.IsNullOrWhiteSpace(columnFormula.Text))
                            calculatedColumnFormulas.Add((xlField, columnFormula));
                    }

                    xlTable._showTotalsRow = hasTotalsRow;

                    xlTable.IsLoadedWithoutData = xlTable.DataRange is null;

                    if (dTable.TableStyleInfo != null)
                    {
                        if (dTable.TableStyleInfo.ShowFirstColumn != null)
                            xlTable.EmphasizeFirstColumn = dTable.TableStyleInfo.ShowFirstColumn.Value;
                        if (dTable.TableStyleInfo.ShowLastColumn != null)
                            xlTable.EmphasizeLastColumn = dTable.TableStyleInfo.ShowLastColumn.Value;
                        if (dTable.TableStyleInfo.ShowRowStripes != null)
                            xlTable.ShowRowStripes = dTable.TableStyleInfo.ShowRowStripes.Value;
                        if (dTable.TableStyleInfo.ShowColumnStripes != null)
                            xlTable.ShowColumnStripes = dTable.TableStyleInfo.ShowColumnStripes.Value;
                        if (dTable.TableStyleInfo.Name?.Value is { } themeName)
                        {
                            var theme = XLTableTheme.FromName(themeName);
                            if (theme != null)
                                xlTable.Theme = theme;
                            else
                                xlTable.Theme = new XLTableTheme(themeName);
                        }
                        else
                            xlTable.Theme = XLTableTheme.None;
                    }

                    if (dTable.AutoFilter != null)
                    {
                        xlTable.ShowAutoFilter = true;
                        xlTable.AutoFilter.IsEnabled = true;
                        AutoFilterReader.LoadConditions(dTable.AutoFilter, xlTable.AutoFilter, Styles);
                    }
                    else
                        xlTable.ShowAutoFilter = false;

                    // Excel writes the sort state of a table after the autofilter, not into it.
                    var filterSortState = dTable.AutoFilter?.GetFirstChild<SortState>();
                    AutoFilterReader.LoadSortState(filterSortState ?? dTable.SortState, isInTable: filterSortState is null, xlTable.AutoFilter, Styles);

                    if (xlTable.ShowTotalsRow)
                    {
                        foreach (var (xlField, tableColumn) in fieldsAndColumns)
                        {
                            if (tableColumn.TotalsRowFunction != null)
                                xlField.LoadTotalsRowFunction(tableColumn.TotalsRowFunction.Value.ToClosedXml());

                            if (tableColumn.TotalsRowFormula != null)
                                xlField.LoadTotalsRowFormula(FormulaTransformation.RestoreSpillOperator(XStringConvert.Decode(tableColumn.TotalsRowFormula.Text)));

                            // An earlier version could write a label together with a function. The cell has the function.
                            if (tableColumn.TotalsRowLabel?.Value is { } totalsRowLabel && xlField.TotalsRowFunction == XLTotalsRowFunction.None)
                                xlField.LoadTotalsRowLabel(XStringConvert.Decode(totalsRowLabel));
                        }
                    }
                }

                #endregion LoadTables

                LoadDrawings(worksheetPart, ws);

                #region LoadComments

                if (worksheetPart.WorksheetCommentsPart != null)
                {
                    var root = worksheetPart.WorksheetCommentsPart.Comments ?? throw PartStructureException.RequiredElementIsMissing("comments");
                    var authorsElement = root.GetFirstChild<Authors>() ?? throw PartStructureException.RequiredElementIsMissing("authors");
                    var commentList = root.GetFirstChild<CommentList>() ?? throw PartStructureException.RequiredElementIsMissing("commentList");
                    var authors = authorsElement.ChildElements.OfType<Author>().ToList();
                    var comments = commentList.ChildElements.OfType<Comment>().ToList();

                    // **** MAYBE FUTURE SHAPE SIZE SUPPORT
                    var legacyDrawingPart = GetLegacyDrawingPart(worksheetPart, ws);
                    if (legacyDrawingPart is not null)
                        readVmlParts.Add(legacyDrawingPart);

                    var shapes = GetCommentShapes(legacyDrawingPart);
                    var shapesByCell = GetCommentShapesByCell(shapes);

                    for (var i = 0; i < comments.Count; i++)
                    {
                        var c = comments[i];

                        // find cell by reference
                        var commentReference = c.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
                        var cell = ws.Cell(commentReference) ?? throw PartStructureException.InvalidAttributeFormat("ref", commentReference);

                        // The order of the shapes has a meaning only for a shape without a cell.
                        if (!shapesByCell.TryGetValue((cell.Point.Row, cell.Point.Column), out var shape) && i < shapes.Count && GetCellOfCommentShape(shapes[i]) is null)
                            shape = shapes[i];

                        var shapeId = GetShapeId(shape?.Attribute("id")?.Value);
                        var xlComment = cell.CreateComment(shapeId ?? 0);
                        if (shapeId is null)
                            commentsWithoutShapeId.Add(xlComment);

                        var authorId = c.AuthorId?.Value ?? throw PartStructureException.MissingAttribute("authorId");
                        xlComment.Author = XStringConvert.Decode(authors[(int)authorId].InnerText);

                        var commentText = c.GetFirstChild<CommentText>() ?? throw PartStructureException.RequiredElementIsMissing("text");

                        // A text without a format is not in a run (CT_Rst, ISO/IEC 29500-1 18.7.7).
                        if (commentText.Text?.InnerText is { Length: > 0 } plainText)
                            xlComment.AddText(XStringConvert.Decode(plainText));

                        var runs = commentText.Elements<Run>();
                        foreach (var run in runs)
                        {
                            var runProperties = run.RunProperties;
                            var runText = run.Text ?? throw PartStructureException.RequiredElementIsMissing("t");
                            String text = XStringConvert.Decode(runText.InnerText);
                            var rt = xlComment.AddText(text);
                            OpenXmlHelper.LoadFont(runProperties, rt);
                        }

                        if (shape != null)
                        {
                            LoadShapeProperties(xlComment, shape);

                            LoadClientData(xlComment, GetClientData(shape)!);

                            // The textbox element is optional (CT_Shape of VML).
                            var textBox = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "textbox");
                            if (textBox != null)
                                LoadTextBox(xlComment, textBox);

                            var alt = shape.Attribute("alt");
                            if (alt != null) xlComment.Style.Web.SetAlternateText(alt.Value);

                            LoadColorsAndLines(xlComment, shape);

                            //var insetmode = (string)shape.Attributes().First(a=> a.Name.LocalName == "insetmode");
                            //xlComment.Style.Margins.Automatic = insetmode != null && insetmode.Equals("auto");
                        }
                    }
                }

                #endregion LoadComments
            }

            // After this, the manager has the ids of all shapes. A new id is not one of them.
            AddIdsOfOtherShapes(workbookPart, readVmlParts);
            foreach (var xlComment in commentsWithoutShapeId)
                xlComment.ShapeId = ShapeIdManager.GetNext();

            var bookViews = workbook.BookViews;
            if (bookViews != null && bookViews.FirstOrDefault() is WorkbookView workbookView)
            {
                // ECMA-376 18.2.30: The default value of the index is 0.
                var hasActiveTab = workbookView.ActiveTab is { HasValue: true };
                var activePosition = hasActiveTab ? (Int32)workbookView.ActiveTab!.Value + 1 : 1;
                if (UnsupportedSheets.FirstOrDefault(us => us.Position == activePosition) is { } unsupportedSheet)
                {
                    // A hidden sheet can't be the active tab. The save uses a visible sheet.
                    var state = sheets.Elements<Sheet>().ElementAt(activePosition - 1).State;
                    unsupportedSheet.IsActive = state is null || state == SheetStateValues.Visible;
                }
                else
                {
                    var activeSheet = Worksheet(activePosition).SetTabActive();
                    if (!hasActiveTab)
                        activeSheet.Unhide();
                }
            }
            LoadDefinedNames(workbook);

            // The formula of a column also needs the formulas of the data cells, so the table must have its rows.
            foreach (var (field, formula) in calculatedColumnFormulas)
            {
                var text = FormulaTransformation.RestoreSpillOperator(XStringConvert.Decode(formula.Text.Trim()).TrimFormulaEqual());
                field.CalculatedColumnFormula = XLCalculatedColumnFormula.Create(field, text, formula.Array?.Value ?? false);
            }

            // Read cache definition before table definition. The workbook part can have two relationships to one cache part.
            foreach (var pivotTableCacheDefinitionPart in workbookPart.GetPartsOfType<PivotTableCacheDefinitionPart>().Distinct())
            {
                var pivotCache = PivotTableCacheDefinitionPartReader.Load(workbookPart, pivotTableCacheDefinitionPart, this);
                if (pivotTableCacheDefinitionPart.PivotTableCacheRecordsPart is { } recordsPart)
                {
                    using var reader = CreateTreeReader(recordsPart);
                    var recordsReader = new PivotCacheRecordsReader(reader, pivotCache);
                    recordsReader.ReadRecordsToCache();
                }
            }

            // Delay loading of pivot tables until all sheets have been loaded
            foreach (var dSheet in sheets.OfType<Sheet>())
            {
                var sheetRelId = dSheet.Id?.Value;
                if (string.IsNullOrEmpty(sheetRelId))
                {
                    // Some non-Excel producers create sheets with empty relId.
                    continue;
                }

                // The referenced sheet can also be ChartsheetPart. Only look for pivot tables in normal sheet parts.
                var worksheetPart = workbookPart.GetPartById(sheetRelId) as WorksheetPart;

                if (worksheetPart is not null)
                {
                    var sheetName = dSheet.Name?.Value ?? throw PartStructureException.MissingAttribute("name");
                    var ws = (XLWorksheet)WorksheetsInternal.Worksheet(sheetName);

                    foreach (var pivotTablePart in worksheetPart.PivotTableParts)
                    {
                        PivotTableDefinitionPartReader.Load(workbookPart, pivotTablePart, worksheetPart, ws, context);
                    }
                }
            }

            PivotTablesWithoutWorksheet = PivotTablesWithoutWorksheet.Load(workbookPart, Styles);
            DrawingReferences.HasReferences |= DrawingReferenceWriter.HasParts(workbookPart);
            SlicerPivotTables = SlicerPivotTables.Load(workbookPart, this);
            CalcEngine.OnLoaded(this);
        }

        /// <summary>
        /// Add the row below a table that has only a header row, because ClosedXML needs a data row for the values. The row
        /// is free, if it has no content and no other table, merged range or autofilter.
        /// </summary>
        /// <returns>The range of the table with the row. If the row is not free, the range of the table.</returns>
        private static XLRange AddFreeDataRow(WorksheetPart worksheetPart, TableDefinitionPart tablePart, XLWorksheet ws, XLRange tableRange)
        {
            var headerRow = Area.FromRangeAddress(tableRange.RangeAddress);
            if (headerRow.BottomRow == XLHelper.MaxRowNumber)
                return tableRange;

            var dataRow = new Area(headerRow.TopRow + 1, headerRow.LeftColumn, headerRow.TopRow + 1, headerRow.RightColumn);
            var dataRange = ws.Range(dataRow);
            var isFree = dataRange.IsEmpty(XLCellsUsedOptions.AllContents) &&
                         !ws.MergedRanges.Any(merged => merged.Intersects(dataRange)) &&
                         ws.AutoFilter.Range?.Intersects(dataRange) != true &&
                         !worksheetPart.TableDefinitionParts.Any(IsInOtherTable);
            return isFree ? ws.Range(new Area(headerRow.TopRow, headerRow.LeftColumn, dataRow.BottomRow, headerRow.RightColumn)) : tableRange;

            bool IsInOtherTable(TableDefinitionPart otherPart)
            {
                return otherPart != tablePart &&
                       otherPart.Table?.Reference?.Value is { } reference &&
                       ws.Range(reference) is { } otherRange &&
                       otherRange.Intersects(dataRange);
            }
        }

        private void LoadDrawings(WorksheetPart wsPart, XLWorksheet ws)
        {
            if (wsPart.DrawingsPart?.WorksheetDrawing is { } worksheetDrawing)
            {
                var drawingsPart = wsPart.DrawingsPart;
                var unnamedPictures = new List<XLPicture>();
                var partData = new Dictionary<OpenXmlPart, Byte[]>();

                var anchorIndex = -1;
                foreach (var anchor in worksheetDrawing.ChildElements)
                {
                    anchorIndex++;
                    if (!DrawingReferences.HasReferences)
                        DrawingReferences.HasReferences = DrawingReferenceWriter.HasLink(anchor);

                    var imgId = GetImageRelIdFromAnchor(anchor);

                    //If imgId is null, we're probably dealing with a TextBox (or another shape) instead of a picture
                    if (imgId == null || GetPictureFromAnchor(anchor) is not { } anchorPicture) continue;

                    // The save keeps the anchor of a picture that is not loaded, as it does for a shape.
                    if (!drawingsPart.TryGetPartById(imgId, out var imagePart))
                        continue;

                    // The picture owns the copy, because the part stream can be forward only. The load closes the stream before
                    // it opens the related parts, because a template permits only one open stream for each part.
                    var ms = new MemoryStream();
                    using (var stream = imagePart.GetStream())
                        stream.CopyTo(ms);

                    var vsdp = anchorPicture.NonVisualPictureProperties?.NonVisualDrawingProperties ?? throw PartStructureException.RequiredElementIsMissing("cNvPr");
                    var pictureId = vsdp.Id?.Value ?? throw PartStructureException.MissingAttribute("id");

                    if (!((XLPictures)ws.Pictures).TryAddOwned(ms, vsdp.Name?.Value ?? String.Empty, pictureId, out var picture))
                        continue;

                    picture.RelId = imgId;
                    if (String.IsNullOrEmpty(vsdp.Name))
                        unnamedPictures.Add(picture);

                    var spPr = anchorPicture.ShapeProperties ?? throw PartStructureException.RequiredElementIsMissing("spPr");
                    picture.Placement = XLPicturePlacement.FreeFloating;

                    if (spPr.Transform2D?.Extents?.Cx?.Value is { } cx)
                        picture.Width = ConvertFromEnglishMetricUnits(cx, ws.Workbook.DpiX);

                    if (spPr.Transform2D?.Extents?.Cy?.Value is { } cy)
                        picture.Height = ConvertFromEnglishMetricUnits(cy, ws.Workbook.DpiY);

                    picture.Template = XLPictureTemplate.Load(drawingsPart, anchorPicture, picture.Width, picture.Height, partData);

                    if (anchor is Xdr.AbsoluteAnchor absoluteAnchor)
                    {
                        var position = absoluteAnchor.Position ?? throw PartStructureException.RequiredElementIsMissing("pos");
                        picture.MoveTo(
                            ConvertFromEnglishMetricUnits(position.X?.Value ?? throw PartStructureException.MissingAttribute("x"), ws.Workbook.DpiX),
                            ConvertFromEnglishMetricUnits(position.Y?.Value ?? throw PartStructureException.MissingAttribute("y"), ws.Workbook.DpiY)
                        );
                    }
                    else if (anchor is Xdr.OneCellAnchor oneCellAnchor)
                    {
                        var from = LoadMarker(ws, oneCellAnchor.FromMarker ?? throw PartStructureException.RequiredElementIsMissing("from"));
                        picture.MoveTo(from.Cell, from.Offset);
                    }
                    else if (anchor is Xdr.TwoCellAnchor twoCellAnchor)
                    {
                        var from = LoadMarker(ws, twoCellAnchor.FromMarker ?? throw PartStructureException.RequiredElementIsMissing("from"));
                        var to = LoadMarker(ws, twoCellAnchor.ToMarker ?? throw PartStructureException.RequiredElementIsMissing("to"));

                        if (twoCellAnchor.EditAs == null || !twoCellAnchor.EditAs.HasValue || twoCellAnchor.EditAs.Value == Xdr.EditAsValues.TwoCell)
                        {
                            picture.MoveTo(from.Cell, from.Offset, to.Cell, to.Offset);
                        }
                        else if (twoCellAnchor.EditAs.Value == Xdr.EditAsValues.Absolute)
                        {
                            if (spPr.Transform2D?.Offset is { X.Value: var offsetX, Y.Value: var offsetY })
                            {
                                picture.MoveTo(
                                    ConvertFromEnglishMetricUnits(offsetX, ws.Workbook.DpiX),
                                    ConvertFromEnglishMetricUnits(offsetY, ws.Workbook.DpiY)
                                );
                            }
                        }
                        else if (twoCellAnchor.EditAs.Value == Xdr.EditAsValues.OneCell)
                        {
                            picture.MoveTo(from.Cell, from.Offset);
                        }
                    }

                    picture.SavedAnchor = new XLSavedAnchor(anchorIndex, picture.GetLayout(), XLAnchorCellSizes.Create(ws, anchor));
                }

                // A picture that loads later can have the generated name of an unnamed picture.
                ws.Pictures.RenameDuplicates(unnamedPictures);
            }
        }

        private static Int32 ConvertFromEnglishMetricUnits(long emu, double resolution)
        {
            return Convert.ToInt32(emu * resolution / 914400);
        }

        private static XLMarker LoadMarker(XLWorksheet ws, Xdr.MarkerType marker)
        {
            var row = Math.Min(XLHelper.MaxRowNumber, Math.Max(1, MarkerValue(marker.RowId, "row") + 1));
            var column = Math.Min(XLHelper.MaxColumnNumber, Math.Max(1, MarkerValue(marker.ColumnId, "col") + 1));
            return new XLMarker(
                ws.Cell(row, column),
                new System.Drawing.Point(
                    ConvertFromEnglishMetricUnits(MarkerValue(marker.ColumnOffset, "colOff"), ws.Workbook.DpiX),
                    ConvertFromEnglishMetricUnits(MarkerValue(marker.RowOffset, "rowOff"), ws.Workbook.DpiY)
                )
            );

            static Int32 MarkerValue(OpenXmlLeafTextElement? element, String elementName)
            {
                return Convert.ToInt32((element ?? throw PartStructureException.RequiredElementIsMissing(elementName)).InnerText);
            }
        }

        #region Comment Helpers

        /// <summary>
        /// Gets the VML part of the <c>legacyDrawing</c> element. It has the shapes of the comments and of
        /// the form controls. The sheet can have a second VML part for the pictures of the header and the footer.
        /// </summary>
        private static VmlDrawingPart? GetLegacyDrawingPart(WorksheetPart worksheetPart, XLWorksheet ws)
        {
            if (String.IsNullOrWhiteSpace(ws.LegacyDrawingId) || !worksheetPart.TryGetPartById(ws.LegacyDrawingId, out var part))
                return null;

            return part as VmlDrawingPart;
        }

        /// <summary>
        /// Gets the comment shapes of the VML part. The method registers the ids of all shapes of the part.
        /// </summary>
        private IReadOnlyList<XElement> GetCommentShapes(VmlDrawingPart? vmlPart)
        {
            if (vmlPart is null)
                return [];

            // Cannot get this to return Vml.Shape elements
            XElement? root;
            using (var stream = vmlPart.GetStream(FileMode.Open))
                root = XDocumentExtensions.Load(stream)?.Root;

            if (root is null)
            {
                // The stream of a part cannot go back to its start, and a template permits only one open stream.
                using var stream = vmlPart.GetStream(FileMode.Open);
                var text = VmlDrawingText.Read(stream);
                ShapeIdManager.Add(VmlDrawingText.GetShapeIds(text).Select(GetShapeId).OfType<int>());
                DrawingReferences.HasReferences |= VmlDrawingText.HasFormula(text);
                return VmlDrawingText.GetCommentShapes(text).ToList();
            }

            XNamespace office = "urn:schemas-microsoft-com:office:office";
            ShapeIdManager.Add(root.Descendants()
                .SelectMany(shape => new[] { shape.Attribute("id"), shape.Attribute(office + "spid") })
                .Select(id => GetShapeId(id?.Value))
                .OfType<int>());
            DrawingReferences.HasReferences |= root.Descendants().Any(element => VmlDrawingText.IsFormula(element.Name.LocalName));
            return GetVmlRoot(root).Elements().Where(IsCommentShape).ToList();
        }

        /// <summary>
        /// Registers the ids of the shapes in the VML parts that the load of the comments did not read. An example is the
        /// part of a sheet with form controls and without comments. The method searches only for the ids and the formulas
        /// and makes no XML tree.
        /// </summary>
        private void AddIdsOfOtherShapes(WorkbookPart workbookPart, HashSet<VmlDrawingPart> readVmlParts)
        {
            // A chart sheet and a dialog sheet can also have VML parts.
            var vmlParts = workbookPart.Parts
                .SelectMany(sheet => sheet.OpenXmlPart.Parts)
                .Select(part => part.OpenXmlPart)
                .OfType<VmlDrawingPart>();
            foreach (var vmlPart in vmlParts)
            {
                if (!readVmlParts.Add(vmlPart))
                    continue;

                using var stream = vmlPart.GetStream(FileMode.Open);
                var text = VmlDrawingText.Read(stream);
                ShapeIdManager.Add(VmlDrawingText.GetShapeIds(text).Select(GetShapeId).OfType<int>());
                DrawingReferences.HasReferences |= VmlDrawingText.HasFormula(text);
            }
        }

        /// <summary>
        /// Gets the number in the id of the shape, for example 1025 from <c>_x0000_s1025</c>.
        /// </summary>
        private static int? GetShapeId(string? shapeId)
        {
            var id = shapeId.AsSpan();
            if (id.StartsWith("_x0000_s", StringComparison.Ordinal))
                id = id[8..];

            return int.TryParse(id, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : null;
        }

        private static Dictionary<(int Row, int Column), XElement> GetCommentShapesByCell(IReadOnlyList<XElement> shapes)
        {
            var shapesByCell = new Dictionary<(int Row, int Column), XElement>();
            foreach (var shape in shapes)
            {
                if (GetCellOfCommentShape(shape) is { } cell)
                    shapesByCell.TryAdd(cell, shape);
            }

            return shapesByCell;
        }

        /// <summary>
        /// Gets the row number and the column number from the <c>x:Row</c> and <c>x:Column</c> elements of the shape.
        /// </summary>
        private static (int Row, int Column)? GetCellOfCommentShape(XElement shape)
        {
            var clientData = GetClientData(shape);
            if (GetIndex(clientData, "Row") is not { } row || GetIndex(clientData, "Column") is not { } column)
                return null;

            return (row + 1, column + 1);

            static int? GetIndex(XElement? clientData, string elementName)
            {
                var text = clientData?.Elements().FirstOrDefault(e => e.Name.LocalName == elementName)?.Value;
                return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) ? index : null;
            }
        }

        private static XElement? GetClientData(XElement shape)
        {
            return shape.Elements().FirstOrDefault(e => e.Name.LocalName == "ClientData");
        }

        /// <summary>
        /// Get the element that has the shapes. The root of a VML part can contain a second root.
        /// </summary>
        private static XElement GetVmlRoot(XElement root) => root.Element("xml") ?? root;

        internal static bool IsCommentShape(XElement element)
        {
            return element.Name.LocalName == "shape" &&
                   IsCommentShapeType(element.Attribute("type")?.Value) &&
                   GetClientData(element) is { } clientData &&
                   IsCommentObjectType(clientData.Attribute("ObjectType")?.Value);
        }

        /// <summary>
        /// Can a shape with this <c>type</c> attribute be the shape of a comment? Each text box can have such a type.
        /// </summary>
        internal static bool IsCommentShapeType(string? type)
        {
            return type is not null && type.StartsWith('#') && IsCommentShapeTypeId(type[1..]);
        }

        /// <summary>
        /// Is the shape with this <c>ObjectType</c> attribute in its client data a comment? The attribute is required.
        /// A shape without it stays a comment.
        /// </summary>
        internal static bool IsCommentObjectType(string? objectType)
        {
            return objectType is null or "Note";
        }

        internal static bool IsCommentShapeTypeId(string? id)
        {
            return id is XLConstants.Comment.ShapeTypeId or XLConstants.Comment.AlternateShapeTypeId;
        }

        #endregion Comment Helpers

        /// <summary>
        /// Gets the id of a table or of a table column. The save sets a new id, if the file has no valid id.
        /// </summary>
        private static UInt32? GetId(UInt32Value? id)
        {
            return id is { HasValue: true, Value: > 0 } ? id.Value : null;
        }

        private static String? GetStyleName(StringValue? name) => name?.Value is { } value ? XStringConvert.Decode(value) : null;

        /// <summary>
        /// Gets a format of a table. An index that is not valid gives no format.
        /// </summary>
        private XLDxfValue? GetDifferentialFormat(UInt32Value? dxfId)
        {
            return dxfId is { HasValue: true, Value: <= int.MaxValue } && Styles.DifferentialFormats.TryGetValue((int)dxfId.Value, out var format)
                ? format
                : null;
        }

        /// <summary>
        /// Gets the names of the table fields, in the order of the table columns.
        /// </summary>
        /// <remarks>
        /// With a header row, a field gets the name of its header cell, as the table does when it
        /// reads the header row. The field then keeps the formats and the totals row function that
        /// the load sets. If the names are not unique, the load uses the names from the table part.
        /// </remarks>
        private static List<String> GetTableColumnNames(TableColumns tableColumns, XLTable xlTable, bool hasHeaderRow)
        {
            var fileNames = tableColumns.Cast<TableColumn>()
                .Select(c => c.Name?.Value ?? throw PartStructureException.MissingAttribute("name"))
                .ToList();

            // An earlier version wrote text such as _x0041_ in a name without an escape. If the
            // decoded names are not unique, the load keeps the names from the file.
            var decodedNames = fileNames.Select(name => XStringConvert.Decode(name)).ToList();
            var names = AreUniqueFieldNames(decodedNames) ? decodedNames : fileNames;
            if (!hasHeaderRow)
                return names;

            var headerNames = names
                .Select((name, position) => xlTable.GetHeaderCellName(position) is { Length: > 0 } headerName ? headerName : name)
                .ToList();
            return AreUniqueFieldNames(headerNames) ? headerNames : names;
        }

        private static bool AreUniqueFieldNames(List<String> names)
        {
            return names.Distinct(StringComparer.CurrentCultureIgnoreCase).Count() == names.Count;
        }

        private void LoadColorsAndLines<T>(IXLDrawing<T> drawing, XElement shape)
        {
            var strokeColor = shape.Attribute(@"strokecolor");
            if (strokeColor is not null)
                drawing.Style.ColorsAndLines.LineColor = XLColor.FromVmlColor(strokeColor.Value);

            var strokeWeight = shape.Attribute(@"strokeweight");
            if (strokeWeight != null && TryGetPtValue(strokeWeight.Value, out var lineWeight))
                drawing.Style.ColorsAndLines.LineWeight = lineWeight;

            var fillColor = shape.Attribute(@"fillcolor");
            if (fillColor is not null)
                drawing.Style.ColorsAndLines.FillColor = XLColor.FromVmlColor(fillColor.Value);

            var fill = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "fill");
            if (fill != null)
            {
                var opacity = fill.Attribute("opacity");
                if (opacity != null)
                {
                    drawing.Style.ColorsAndLines.FillTransparency = ParseOpacity(opacity.Value);
                }
            }

            var stroke = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "stroke");
            if (stroke != null)
            {
                var opacity = stroke.Attribute("opacity");
                if (opacity != null)
                {
                    drawing.Style.ColorsAndLines.LineTransparency = ParseOpacity(opacity.Value);
                }

                var dashStyle = stroke.Attribute("dashstyle");
                if (dashStyle != null)
                {
                    var dashStyleVal = dashStyle.Value.ToLowerInvariant();
                    if (dashStyleVal == "1 1" || dashStyleVal == "shortdot")
                    {
                        var endCap = stroke.Attribute("endcap");
                        if (endCap != null && endCap.Value == "round")
                            drawing.Style.ColorsAndLines.LineDash = XLDashStyle.RoundDot;
                        else
                            drawing.Style.ColorsAndLines.LineDash = XLDashStyle.SquareDot;
                    }
                    else
                    {
                        switch (dashStyleVal)
                        {
                            case "dash": drawing.Style.ColorsAndLines.LineDash = XLDashStyle.Dash; break;
                            case "dashdot": drawing.Style.ColorsAndLines.LineDash = XLDashStyle.DashDot; break;
                            case "longdash": drawing.Style.ColorsAndLines.LineDash = XLDashStyle.LongDash; break;
                            case "longdashdot": drawing.Style.ColorsAndLines.LineDash = XLDashStyle.LongDashDot; break;
                            case "longdashdotdot": drawing.Style.ColorsAndLines.LineDash = XLDashStyle.LongDashDotDot; break;
                        }
                    }
                }

                var lineStyle = stroke.Attribute("linestyle");
                if (lineStyle != null)
                {
                    var lineStyleVal = lineStyle.Value.ToLowerInvariant();
                    switch (lineStyleVal)
                    {
                        case "single": drawing.Style.ColorsAndLines.LineStyle = XLLineStyle.Single; break;
                        case "thickbetweenthin": drawing.Style.ColorsAndLines.LineStyle = XLLineStyle.ThickBetweenThin; break;
                        case "thickthin": drawing.Style.ColorsAndLines.LineStyle = XLLineStyle.ThickThin; break;
                        case "thinthick": drawing.Style.ColorsAndLines.LineStyle = XLLineStyle.ThinThick; break;
                        case "thinthin": drawing.Style.ColorsAndLines.LineStyle = XLLineStyle.ThinThin; break;
                    }
                }
            }

            // An opacity with the suffix 'f' is a fixed-point number. The unit is 1/65536.
            static double ParseOpacity(string opacity)
            {
                var span = opacity.AsSpan();
                return span.EndsWith('f')
                    ? double.Parse(span[..^1], NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture) / 65536.0
                    : double.Parse(span, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
            }
        }

        private void LoadTextBox<T>(IXLDrawing<T> xlDrawing, XElement textBox)
        {
            var attStyle = textBox.Attribute("style");
            if (attStyle != null) LoadTextBoxStyle(xlDrawing, attStyle);

            var attInset = textBox.Attribute("inset");
            if (attInset != null) LoadTextBoxInset(xlDrawing, attInset);
        }

        private void LoadTextBoxInset<T>(IXLDrawing<T> xlDrawing, XAttribute attInset)
        {
            var inset = attInset.Value.AsSpan();
            // The fifth range takes all the text after the fourth value.
            Span<Range> split = stackalloc Range[5];
            if (inset.Split(split, ',') < 4)
                throw PartStructureException.InvalidAttributeFormat("inset", attInset.Value);

            xlDrawing.Style.Margins.Left = GetInsetInInches(inset[split[0]], DpiX);
            xlDrawing.Style.Margins.Top = GetInsetInInches(inset[split[1]], DpiY);
            xlDrawing.Style.Margins.Right = GetInsetInInches(inset[split[2]], DpiX);
            xlDrawing.Style.Margins.Bottom = GetInsetInInches(inset[split[3]], DpiY);
        }

        /// <summary>
        /// List of all VML length units and their conversion. Key is a name, value is a conversion
        /// function to EMU. See <a href="https://learn.microsoft.com/en-us/windows/win32/vml/msdn-online-vml-units">documentation</a>.
        /// </summary>
        /// <remarks>
        /// OI-29500 says <em>Office also uses EMUs throughout VML as a valid unit system</em>.
        /// Relative units conversions are guesstimated by how Excel 2022 behaves for inset
        /// attribute of <c>TextBox</c> element of a note/comment. Generally speaking, Excel
        /// converts relative values to physical length (e.g. <c>px</c> to <c>pt</c>) and saves
        /// them as such. The <c>ex</c>/<c>em</c> units are not interpreted as described in the
        /// doc, but as 1/90th or an inch. The <c>%</c> seems to be always 0.
        /// </remarks>
        private static readonly Dictionary<string, Func<double, double, Emu?>> VmlLengthUnits = new()
        {
            {"in", (value, _) => Emu.From(value, AbsLengthUnit.Inch) },
            {"cm", (value, _) => Emu.From(value, AbsLengthUnit.Centimeter) },
            {"mm", (value, _) => Emu.From(value, AbsLengthUnit.Millimeter) },
            {"pt", (value, _) => Emu.From(value, AbsLengthUnit.Point) },
            {"pc", (value, _) => Emu.From(value, AbsLengthUnit.Pica) },
            {"emu", (value, _) => Emu.From(value , AbsLengthUnit.Emu) },
            {"px", (value, dpi) => Emu.From(value / dpi, AbsLengthUnit.Inch) },
            {"em", (value, _) => Emu.From(value * 72.0 / 90.0, AbsLengthUnit.Point) },
            {"ex", (value, _) => Emu.From(value * 72.0 / 90.0, AbsLengthUnit.Point) },
            {"%", (_, _) => Emu.ZeroPt },
        };

        private static double GetInsetInInches(ReadOnlySpan<char> value, double dpi)
        {
            var unit = value.Trim();
            foreach (var (unitName, conversion) in VmlLengthUnits)
            {
                if (unit.EndsWith(unitName, StringComparison.Ordinal) && Double.TryParse(unit[..^unitName.Length], NumberStyles.Float, CultureInfo.InvariantCulture, out var unitValue))
                {
                    var insetEmu = conversion(unitValue, dpi) ?? Emu.ZeroPt;
                    return insetEmu.To(AbsLengthUnit.Inch);
                }
            }

            // Excel treats no/unexpected unit as 0
            return 0;
        }

        private static void LoadTextBoxStyle<T>(IXLDrawing<T> xlDrawing, XAttribute attStyle)
        {
            var style = attStyle.Value.AsSpan();
            foreach (var pairRange in style.Split(';'))
            {
                if (!TrySplitStyleProperty(style[pairRange], out var attribute, out var value))
                    continue;

                var isVertical = false;
                if (attribute.Equals("mso-fit-shape-to-text", StringComparison.OrdinalIgnoreCase))
                {
                    xlDrawing.Style.Size.SetAutomaticSize(value is "t");
                }
                else if (attribute.Equals("mso-layout-flow-alt", StringComparison.OrdinalIgnoreCase))
                {
                    if (value is "bottom-to-top") xlDrawing.Style.Alignment.SetOrientation(XLDrawingTextOrientation.BottomToTop);
                    else if (value is "top-to-bottom") xlDrawing.Style.Alignment.SetOrientation(XLDrawingTextOrientation.Vertical);
                }
                else if (attribute.Equals("layout-flow", StringComparison.OrdinalIgnoreCase))
                {
                    isVertical = value is "vertical";
                }
                else if (attribute.Equals("mso-direction-alt", StringComparison.OrdinalIgnoreCase))
                {
                    if (value is "auto") xlDrawing.Style.Alignment.Direction = XLDrawingTextDirection.Context;
                }
                else if (attribute.Equals("direction", StringComparison.OrdinalIgnoreCase))
                {
                    if (value is "RTL") xlDrawing.Style.Alignment.Direction = XLDrawingTextDirection.RightToLeft;
                }

                if (isVertical && xlDrawing.Style.Alignment.Orientation == XLDrawingTextOrientation.LeftToRight)
                    xlDrawing.Style.Alignment.Orientation = XLDrawingTextOrientation.TopToBottom;
            }
        }

        /// <summary>
        /// Split a property of a VML style, for example <c>width:108pt</c>. The property must have
        /// exactly one colon.
        /// </summary>
        private static bool TrySplitStyleProperty(ReadOnlySpan<char> property, out ReadOnlySpan<char> name, out ReadOnlySpan<char> value)
        {
            var colonIndex = property.IndexOf(':');
            if (colonIndex < 0 || property[(colonIndex + 1)..].Contains(':'))
            {
                name = value = default;
                return false;
            }

            name = property[..colonIndex].Trim();
            value = property[(colonIndex + 1)..].Trim();
            return true;
        }

        private void LoadClientData<T>(IXLDrawing<T> drawing, XElement clientData)
        {
            var anchor = clientData.Elements().FirstOrDefault(e => e.Name.LocalName == "Anchor");
            if (anchor != null) LoadClientDataAnchor<T>(drawing, anchor);

            LoadDrawingPositioning<T>(drawing, clientData);
            LoadDrawingProtection<T>(drawing, clientData);

            drawing.Visible = IsClientDataTrue(clientData, "Visible");

            LoadDrawingHAlignment<T>(drawing, clientData);
            LoadDrawingVAlignment<T>(drawing, clientData);
        }

        /// <summary>
        /// Does the client data have the element with the value true? An empty element is true.
        /// </summary>
        private static bool IsClientDataTrue(XElement clientData, string elementName)
        {
            return clientData.Elements().FirstOrDefault(e => e.Name.LocalName == elementName) is { } element &&
                   (string.IsNullOrEmpty(element.Value) || element.Value.StartsWith("t", StringComparison.OrdinalIgnoreCase));
        }

        private void LoadDrawingHAlignment<T>(IXLDrawing<T> drawing, XElement clientData)
        {
            var textHAlign = clientData.Elements().FirstOrDefault(e => e.Name.LocalName == "TextHAlign");
            if (textHAlign != null)
                drawing.Style.Alignment.Horizontal = Enum.Parse<XLDrawingHorizontalAlignment>(textHAlign.Value, ignoreCase: true);
        }

        private void LoadDrawingVAlignment<T>(IXLDrawing<T> drawing, XElement clientData)
        {
            var textVAlign = clientData.Elements().FirstOrDefault(e => e.Name.LocalName == "TextVAlign");
            if (textVAlign != null)
                drawing.Style.Alignment.Vertical = Enum.Parse<XLDrawingVerticalAlignment>(textVAlign.Value, ignoreCase: true);
        }

        private void LoadDrawingProtection<T>(IXLDrawing<T> drawing, XElement clientData)
        {
            drawing.Style.Protection.Locked = IsClientDataTrue(clientData, "Locked");
            drawing.Style.Protection.LockText = IsClientDataTrue(clientData, "LockText");
        }

        private static void LoadDrawingPositioning<T>(IXLDrawing<T> drawing, XElement clientData)
        {
            // The value true means that the drawing does not move or does not change its size.
            var moveWithCells = !IsClientDataTrue(clientData, "MoveWithCells");
            var sizeWithCells = !IsClientDataTrue(clientData, "SizeWithCells");
            if (moveWithCells && !sizeWithCells)
                drawing.Style.Properties.Positioning = XLDrawingAnchor.MoveWithCells;
            else if (moveWithCells && sizeWithCells)
                drawing.Style.Properties.Positioning = XLDrawingAnchor.MoveAndSizeWithCells;
            else
                drawing.Style.Properties.Positioning = XLDrawingAnchor.Absolute;
        }

        private static void LoadClientDataAnchor<T>(IXLDrawing<T> drawing, XElement anchor)
        {
            var anchorValue = anchor.Value.AsSpan();
            Span<Range> location = stackalloc Range[5];
            if (anchorValue.Split(location, ',') < 4)
                throw PartStructureException.IncorrectElementFormat("Anchor");

            drawing.Position.Column = int.Parse(anchorValue[location[0]], NumberStyles.Integer, CultureInfo.InvariantCulture) + 1;
            drawing.Position.ColumnOffset = Double.Parse(anchorValue[location[1]], NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture) / 7.5;
            drawing.Position.Row = int.Parse(anchorValue[location[2]], NumberStyles.Integer, CultureInfo.InvariantCulture) + 1;
            drawing.Position.RowOffset = Double.Parse(anchorValue[location[3]], NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture);
        }

        private void LoadShapeProperties<T>(IXLDrawing<T> xlDrawing, XElement shape)
        {
            if (shape.Attribute("style") is not { } style)
                return;

            var styleValue = style.Value.AsSpan();
            foreach (var pairRange in styleValue.Split(';'))
            {
                if (!TrySplitStyleProperty(styleValue[pairRange], out var attribute, out var value))
                    continue;

                if (attribute.Equals("visibility", StringComparison.OrdinalIgnoreCase))
                {
                    xlDrawing.Visible = value.Equals("visible", StringComparison.OrdinalIgnoreCase);
                }
                else if (attribute.Equals("width", StringComparison.OrdinalIgnoreCase))
                {
                    if (TryGetPtValue(value, out var ptWidth))
                        xlDrawing.Style.Size.Width = ptWidth / 7.5;
                }
                else if (attribute.Equals("height", StringComparison.OrdinalIgnoreCase))
                {
                    if (TryGetPtValue(value, out var ptHeight))
                        xlDrawing.Style.Size.Height = ptHeight;
                }
                else if (attribute.Equals("z-index", StringComparison.OrdinalIgnoreCase))
                {
                    if (Int32.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var zOrder))
                        xlDrawing.ZOrder = zOrder;
                }
            }
        }

        private static readonly (string Unit, double PointsPerUnit)[] KnownPtUnits =
        {
            ("pt", 1.0),
            ("in", 72.0),
            ("mm", 72.0 / 25.4),
        };

        /// <summary>
        /// Parse a VML length in points. A value without a known unit is a number of points.
        /// </summary>
        private static bool TryGetPtValue(ReadOnlySpan<char> value, out double result)
        {
            value = value.Trim();
            var pointsPerUnit = 1.0;
            foreach (var (unit, unitPoints) in KnownPtUnits)
            {
                if (value.EndsWith(unit, StringComparison.Ordinal))
                {
                    value = value[..^unit.Length];
                    pointsPerUnit = unitPoints;
                    break;
                }
            }

            if (Double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out result))
            {
                result *= pointsPerUnit;
                return true;
            }

            result = 0d;
            return false;
        }

        /// <summary>
        /// A defined name that sets the print areas or the print titles.
        /// </summary>
        /// <param name="Scope">The worksheet of the name. It is <c>null</c> if no worksheet has the index of the name.</param>
        /// <param name="Name">The name.</param>
        /// <param name="Text">The formula of the name.</param>
        /// <param name="Comment">The comment of the name.</param>
        /// <param name="Visible">Is the name visible?</param>
        private readonly record struct PrintName(XLWorksheet? Scope, string Name, string Text, string? Comment, bool Visible);

        private void LoadDefinedNames(Workbook workbook)
        {
            if (workbook.DefinedNames == null) return;

            var printAreas = new List<PrintName>();
            var printTitles = new List<PrintName>();
            foreach (var definedName in workbook.DefinedNames.OfType<DefinedName>())
            {
                var name = definedName.Name?.Value ?? throw PartStructureException.MissingAttribute("name");
                var visible = true;
                if (definedName.Hidden != null) visible = !BooleanValue.ToBoolean(definedName.Hidden);

                // The text is an ST_Formula. It can contain escaped characters (_xHHHH_).
                var text = FormulaTransformation.RestoreSpillOperator(XStringConvert.Decode(definedName.Text));

                var comment = definedName.Comment;

                // The index counts all sheets. The scope can be a sheet that is not a worksheet, for example a chart sheet.
                // The index of a damaged file can be wrong. Then no sheet has the scope.
                long? position = definedName.LocalSheetId is { HasValue: true } localSheetId ? localSheetId.Value + 1L : null;
                var scope = WorksheetsInternal.FirstOrDefault<XLWorksheet>(s => s.Position == position);

                if (UnsupportedSheets.FirstOrDefault(s => s.Position == position) is { } unsupportedSheet)
                    TryKeepFormula(unsupportedSheet.DefinedNames, name, text, comment, visible);
                else if (name == XLPrintAreas.DefinedName)
                    printAreas.Add(new PrintName(scope, name, text, comment, visible));
                else if (name == XLPageSetup.PrintTitlesName)
                    printTitles.Add(new PrintName(scope, name, text, comment, visible));
                else if ((position is null ? DefinedNamesInternal : scope?.DefinedNames) is { } names && !names.TryGetScopedValue(name, out _))
                    names.Add(name, text, comment, validateName: false, validateRangeAddress: false).Visible = visible;
            }

            LoadPrintNames(printAreas, XLHelper.IsValidRangeAddress, (sheet, area) => sheet.PageSetup.PrintAreas.Add(area));
            LoadPrintNames(printTitles, IsRowsOrColumns, SetRowsOrColumnsToRepeat);
        }

        /// <summary>
        /// Keep a formula that ClosedXML cannot show in its API as a defined name of the sheet, as Excel does.
        /// </summary>
        /// <returns><c>false</c>, if a defined name cannot have the formula.</returns>
        private static bool TryKeepFormula(XLDefinedNames scope, string name, string formula, string? comment, bool visible)
        {
            if (scope.TryGetScopedValue(name, out _))
                return true;

            try
            {
                scope.Add(name, formula, comment, validateName: false, validateRangeAddress: false).Visible = visible;
                return true;
            }
            catch (Exception e) when (e is ArgumentException or ParsingException)
            {
                // The formula has a reference without a sheet or has an error. It must not stop the load.
                return false;
            }
        }

        /// <summary>
        /// Load the print areas or the print titles. In a damaged file, a name can set an area of a sheet that is not its scope.
        /// The name with the correct scope has priority, so the order of the names has no effect.
        /// </summary>
        private void LoadPrintNames(List<PrintName> names, Func<string, bool> isArea, Action<XLWorksheet, string> addArea)
        {
            var completeSheets = new HashSet<XLWorksheet>();
            var otherAreas = new List<(XLWorksheet Sheet, string Area)>();
            foreach (var (scope, name, text, comment, visible) in names)
            {
                var areas = ReadAreas(text, isArea, out var isFormula);
                if (isFormula && scope is not null && TryKeepFormula(scope.DefinedNames, name, text, comment, visible))
                {
                    completeSheets.Add(scope);
                    continue;
                }

                foreach (var (sheet, area) in areas)
                {
                    if (sheet == scope)
                    {
                        addArea(sheet, area);
                        completeSheets.Add(sheet);
                    }
                    else
                    {
                        otherAreas.Add((sheet, area));
                    }
                }
            }

            foreach (var (sheet, area) in otherAreas.Where(x => !completeSheets.Contains(x.Sheet)))
                addArea(sheet, area);
        }

        /// <summary>
        /// Read a list of areas. The method ignores a deleted area and an area without a sheet.
        /// </summary>
        /// <param name="text">The formula of a defined name.</param>
        /// <param name="isArea">Is the text without the sheet an area?</param>
        /// <param name="isFormula">
        /// Does the text have a different part? It can be a name, a function or a reference to a table column.
        /// </param>
        private List<(XLWorksheet Sheet, string Area)> ReadAreas(string text, Func<string, bool> isArea, out bool isFormula)
        {
            var areas = new List<(XLWorksheet Sheet, string Area)>();
            isFormula = false;
            foreach (var item in validateDefinedNames(text.Split(',')))
            {
                ParseReference(item, out String sheetName, out String area);
                if (area.Equals("#REF") || area.EndsWith("#REF!") || area.Length == 0)
                    continue;

                if (!isArea(area))
                    isFormula = true;
                else if (WorksheetsInternal.TryGetWorksheet(sheetName, out var sheet))
                    areas.Add((sheet, area));
                else if (sheetName.Length > 0)
                    isFormula = true;
            }

            return areas;
        }

        [GeneratedRegex(@"\A('?).*\1!.*\z")]
        private static partial Regex DefinedNameRegex { get; }

        private IEnumerable<String> validateDefinedNames(IEnumerable<String> definedNames)
        {
            var sb = new StringBuilder();
            foreach (string testName in definedNames)
            {
                if (sb.Length > 0)
                    sb.Append(',');

                sb.Append(testName);

                Match matchedValidPattern = DefinedNameRegex.Match(sb.ToString());
                if (matchedValidPattern.Success)
                {
                    yield return sb.ToString();
                    sb = new StringBuilder();
                }
            }

            if (sb.Length > 0)
                yield return sb.ToString();
        }

        /// <summary>
        /// Is the text a range of full rows or full columns? A name, for example MyTitles, also has only letters.
        /// </summary>
        private static bool IsRowsOrColumns(string area)
        {
            return area.Contains(':')
                   && XLHelper.IsValidRangeAddress(area)
                   && !(area.Any(char.IsAsciiLetter) && area.Any(char.IsAsciiDigit));
        }

        private static void SetRowsOrColumnsToRepeat(XLWorksheet sheet, string area)
        {
            var parts = area.Replace("$", "").Split(':');
            var isRows = char.IsAsciiDigit(parts[0][0]);
            var first = isRows ? int.Parse(parts[0], CultureInfo.InvariantCulture) : XLHelper.GetColumnNumberFromLetter(parts[0]);
            var last = isRows ? int.Parse(parts[1], CultureInfo.InvariantCulture) : XLHelper.GetColumnNumberFromLetter(parts[1]);

            // The parts of a range can be in any order.
            if (isRows)
                sheet.PageSetup.SetRowsToRepeatAtTop(Math.Min(first, last), Math.Max(first, last));
            else
                sheet.PageSetup.SetColumnsToRepeatAtLeft(Math.Min(first, last), Math.Max(first, last));
        }

        private static void ParseReference(string item, out string sheetName, out string sheetArea)
        {
            var sections = item.Trim().Split('!');
            if (sections.Count() == 1)
            {
                sheetName = string.Empty;
                sheetArea = item;
            }
            else
            {
                sheetName = string.Join("!", sections.Take(sections.Length - 1)).UnescapeSheetName();
                sheetArea = sections[sections.Length - 1];
            }
        }


        private static void LoadWorkbookTheme(ThemePart? tp, XLWorkbook wb)
        {
            if (tp is null)
                return;

            var colorScheme = tp.Theme?.ThemeElements?.ColorScheme;
            if (colorScheme is not null)
            {
                var background1 = colorScheme.Light1Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(background1))
                {
                    wb.Theme.Background1 = XLColor.FromHexRgb(background1);
                }
                var text1 = colorScheme.Dark1Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(text1))
                {
                    wb.Theme.Text1 = XLColor.FromHexRgb(text1);
                }
                var background2 = colorScheme.Light2Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(background2))
                {
                    wb.Theme.Background2 = XLColor.FromHexRgb(background2);
                }
                var text2 = colorScheme.Dark2Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(text2))
                {
                    wb.Theme.Text2 = XLColor.FromHexRgb(text2);
                }
                var accent1 = colorScheme.Accent1Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent1))
                {
                    wb.Theme.Accent1 = XLColor.FromHexRgb(accent1);
                }
                var accent2 = colorScheme.Accent2Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent2))
                {
                    wb.Theme.Accent2 = XLColor.FromHexRgb(accent2);
                }
                var accent3 = colorScheme.Accent3Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent3))
                {
                    wb.Theme.Accent3 = XLColor.FromHexRgb(accent3);
                }
                var accent4 = colorScheme.Accent4Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent4))
                {
                    wb.Theme.Accent4 = XLColor.FromHexRgb(accent4);
                }
                var accent5 = colorScheme.Accent5Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent5))
                {
                    wb.Theme.Accent5 = XLColor.FromHexRgb(accent5);
                }
                var accent6 = colorScheme.Accent6Color?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(accent6))
                {
                    wb.Theme.Accent6 = XLColor.FromHexRgb(accent6);
                }
                var hyperlink = colorScheme.Hyperlink?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(hyperlink))
                {
                    wb.Theme.Hyperlink = XLColor.FromHexRgb(hyperlink);
                }
                var followedHyperlink = colorScheme.FollowedHyperlinkColor?.RgbColorModelHex?.Val?.Value;
                if (!string.IsNullOrEmpty(followedHyperlink))
                {
                    wb.Theme.FollowedHyperlink = XLColor.FromHexRgb(followedHyperlink);
                }
            }
        }

        private static void LoadWorkbookProtection(WorkbookProtection? wp, XLWorkbook wb)
        {
            if (wp == null) return;

            wb.Protection.IsProtected = true;

            var algorithmName = wp.WorkbookAlgorithmName?.Value ?? string.Empty;
            if (String.IsNullOrEmpty(algorithmName))
            {
                wb.Protection.PasswordHash = wp.WorkbookPassword?.Value ?? string.Empty;
                wb.Protection.Base64EncodedSalt = string.Empty;
            }
            else if (DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.IsValidDescription(algorithmName))
            {
                wb.Protection.Algorithm = DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.FromDescription(algorithmName);
                wb.Protection.PasswordHash = wp.WorkbookHashValue?.Value ?? string.Empty;
                wb.Protection.SpinCount = wp.WorkbookSpinCount?.Value ?? 0;
                wb.Protection.Base64EncodedSalt = wp.WorkbookSaltValue?.Value ?? string.Empty;
            }

            wb.Protection.AllowElement(XLWorkbookProtectionElements.Structure, !OpenXmlHelper.GetBooleanValueAsBool(wp.LockStructure, false));
            wb.Protection.AllowElement(XLWorkbookProtectionElements.Windows, !OpenXmlHelper.GetBooleanValueAsBool(wp.LockWindows, false));
        }

        private void SetProperties(SpreadsheetDocument dSpreadsheet)
        {
            var p = dSpreadsheet.PackageProperties;
            Properties.Author = p.Creator;
            Properties.Category = p.Category;
            Properties.Comments = p.Description;
            if (p.Created != null)
                Properties.Created = p.Created.Value;
            if (p.Modified != null)
                Properties.Modified = p.Modified.Value;
            Properties.Keywords = p.Keywords;
            Properties.LastModifiedBy = p.LastModifiedBy;
            Properties.Status = p.ContentStatus;
            Properties.Subject = p.Subject;
            Properties.Title = p.Title;
        }

        private XmlTreeReader CreateTreeReader(OpenXmlPart openXmlPart)
        {
            var stream = openXmlPart.GetStream(FileMode.Open);
            return new XmlTreeReader(stream, XmlToEnumMapper.Instance, StrictAttributeParsing);
        }
    }
}
