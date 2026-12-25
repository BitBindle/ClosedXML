using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel.IO
{
    internal class WorkbookPartWriter
    {
        internal static void GenerateContent(WorkbookPart workbookPart, XLWorkbook xlWorkbook, SaveOptions options, XLWorkbook.SaveContext context)
        {
            if (workbookPart.Workbook == null)
                workbookPart.Workbook = new Workbook();

            var workbook = workbookPart.Workbook;
            if (
                !workbook.NamespaceDeclarations.Contains(new KeyValuePair<string, string>("r",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships")))
            {
                workbook.AddNamespaceDeclaration("r",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            }

            #region WorkbookProperties

            if (workbook.WorkbookProperties == null)
                workbook.WorkbookProperties = new WorkbookProperties();

            if (workbook.WorkbookProperties.CodeName == null)
                workbook.WorkbookProperties.CodeName = "ThisWorkbook";

            // The saved serial dates are in a date system of the transitional format.
            workbook.WorkbookProperties.RemoveAttribute(OpenXmlConst.DateCompatibility, string.Empty);
            workbook.WorkbookProperties.Date1904 = OpenXmlHelper.GetBooleanValue(xlWorkbook.Use1904DateSystem, false);

            if (options.FilterPrivacy.HasValue)
                workbook.WorkbookProperties.FilterPrivacy = OpenXmlHelper.GetBooleanValue(options.FilterPrivacy.Value, false);

            #endregion WorkbookProperties

            #region FileSharing

            if (workbook.FileSharing == null)
                workbook.FileSharing = new FileSharing();

            workbook.FileSharing.ReadOnlyRecommended = OpenXmlHelper.GetBooleanValue(xlWorkbook.FileSharing.ReadOnlyRecommended, false);
            workbook.FileSharing.UserName = String.IsNullOrWhiteSpace(xlWorkbook.FileSharing.UserName) ? null : StringValue.FromString(xlWorkbook.FileSharing.UserName);

            if (!workbook.FileSharing.HasChildren && !workbook.FileSharing.HasAttributes)
                workbook.FileSharing = null;

            #endregion FileSharing

            #region WorkbookProtection

            if (xlWorkbook.Protection.IsProtected)
            {
                if (workbook.WorkbookProtection == null)
                    workbook.WorkbookProtection = new WorkbookProtection();

                var workbookProtection = workbook.WorkbookProtection;

                var protection = xlWorkbook.Protection;

                workbookProtection.WorkbookPassword = null;
                workbookProtection.WorkbookAlgorithmName = null;
                workbookProtection.WorkbookHashValue = null;
                workbookProtection.WorkbookSpinCount = null;
                workbookProtection.WorkbookSaltValue = null;

                if (protection.Algorithm == XLProtectionAlgorithm.Algorithm.SimpleHash)
                {
                    if (!String.IsNullOrWhiteSpace(protection.PasswordHash))
                        workbookProtection.WorkbookPassword = protection.PasswordHash;
                }
                else
                {
                    workbookProtection.WorkbookAlgorithmName = DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.ToDescription(protection.Algorithm);
                    workbookProtection.WorkbookHashValue = protection.PasswordHash;
                    workbookProtection.WorkbookSpinCount = protection.SpinCount;
                    workbookProtection.WorkbookSaltValue = protection.Base64EncodedSalt;
                }

                workbookProtection.LockStructure = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Structure), false);
                workbookProtection.LockWindows = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLWorkbookProtectionElements.Windows), false);
            }
            else
            {
                workbook.WorkbookProtection = null;
            }

            #endregion WorkbookProtection

            if (workbook.BookViews == null)
                workbook.BookViews = new BookViews();

            if (workbook.Sheets == null)
                workbook.Sheets = new Sheets();

            var worksheets = xlWorkbook.WorksheetsInternal;

            // An element of a loaded file can have no id of a relationship. Its sheet gets an id and a new element below.
            workbook.Sheets.Elements<Sheet>().Where(s => string.IsNullOrEmpty(s.Id?.Value)).ToList().ForEach(
                s => s.Remove());

            foreach (var sheet in workbook.Sheets.Elements<Sheet>())
            {
                var sheetId = (Int32)(sheet.SheetId?.Value ?? throw PartStructureException.MissingAttribute("sheetId"));

                if (xlWorkbook.WorksheetsInternal.All<XLWorksheet>(w => w.SheetId != sheetId)) continue;

                var wks = xlWorkbook.WorksheetsInternal.Single<XLWorksheet>(w => w.SheetId == sheetId);
                wks.RelId = sheet.Id;
                sheet.Name = wks.Name;
            }

            foreach (var xlSheet in xlWorkbook.WorksheetsInternal.OrderBy<XLWorksheet, int>(w => w.Position))
            {
                string rId;
                if (String.IsNullOrWhiteSpace(xlSheet.RelId))
                {
                    // Sheet isn't from loaded file and hasn't been saved yet.
                    rId = xlSheet.RelId = context.RelIdGenerator.GetNext(XLWorkbook.RelType.Workbook);
                }
                else
                {
                    // Keep same r:id from previous file
                    rId = xlSheet.RelId;
                }

                if (workbook.Sheets.Cast<Sheet>().All(s => s.Id != rId))
                {
                    var newSheet = new Sheet
                    {
                        Name = xlSheet.Name,
                        Id = rId,
                        SheetId = xlSheet.SheetId
                    };

                    workbook.Sheets.AppendChild(newSheet);
                }
            }

            // Two sheets of a loaded file can have the same relationship id.
            var sheetElements = from sheet in workbook.Sheets.Elements<Sheet>()
                                join worksheet in ((IEnumerable<XLWorksheet>)xlWorkbook.WorksheetsInternal) on sheet.SheetId?.Value
                                    equals worksheet.SheetId
                                orderby worksheet.Position
                                select sheet;


            var totalSheets = sheetElements.Count() + xlWorkbook.UnsupportedSheets.Count;
            for (var p = 1; p <= totalSheets; p++)
            {
                if (xlWorkbook.UnsupportedSheets.All(us => us.Position != p))
                {
                    var sheet = sheetElements.ElementAt(p - xlWorkbook.UnsupportedSheets.Count(us => us.Position <= p) - 1);
                    workbook.Sheets.RemoveChild(sheet);
                    workbook.Sheets.AppendChild(sheet);
                    var xlSheet = xlWorkbook.Worksheet(sheet.Name?.Value ?? throw PartStructureException.MissingAttribute("name"));
                    if (xlSheet.Visibility != XLWorksheetVisibility.Visible)
                        sheet.State = xlSheet.Visibility.ToOpenXml();
                    else
                        sheet.State = null;
                }
                else
                {
                    var sheetId = xlWorkbook.UnsupportedSheets.First(us => us.Position == p).SheetId;
                    var sheet = workbook.Sheets.Elements<Sheet>().First(s => s.SheetId?.Value == sheetId);
                    workbook.Sheets.RemoveChild(sheet);
                    workbook.Sheets.AppendChild(sheet);
                }
            }

            var workbookView = workbook.BookViews.Elements<WorkbookView>().FirstOrDefault();

            var firstSheetVisible = (UInt32)Math.Max(0, workbook.Sheets.Elements<Sheet>().ToList()
                .FindIndex(s => s.State is null || s.State == SheetStateValues.Visible));
            var activeTab = SelectTabs(workbookPart, workbook.Sheets, xlWorkbook, firstSheetVisible, context);

            if (workbookView == null)
            {
                workbookView = new WorkbookView { ActiveTab = activeTab, FirstSheet = firstSheetVisible };
                workbook.BookViews.AppendChild(workbookView);
            }
            else
            {
                workbookView.ActiveTab = activeTab;
                workbookView.FirstSheet = firstSheetVisible;
            }

            var definedNames = new DefinedNames();
            foreach (var worksheet in xlWorkbook.WorksheetsInternal)
            {
                var wsSheetId = worksheet.SheetId;
                UInt32 sheetId = 0;
                foreach (var s in workbook.Sheets.Elements<Sheet>().TakeWhile(s => s.SheetId?.Value != wsSheetId))
                {
                    sheetId++;
                }

                if (worksheet.PageSetup.PrintAreas.Any())
                {
                    var definedName = new DefinedName { Name = XLPrintAreas.DefinedName, LocalSheetId = sheetId };
                    var worksheetName = worksheet.Name;
                    var definedNameText = worksheet.PageSetup.PrintAreas.Aggregate(String.Empty,
                        (current, printArea) =>
                            current +
                            (worksheetName.EscapeSheetName() + "!" +
                             printArea.RangeAddress.
                                 FirstAddress.ToStringFixed(
                                     XLReferenceStyle.A1) +
                             ":" +
                             printArea.RangeAddress.
                                 LastAddress.ToStringFixed(
                                     XLReferenceStyle.A1) +
                             ","));
                    definedName.Text = definedNameText.Substring(0, definedNameText.Length - 1);
                    definedNames.AppendChild(definedName);
                }

                if (worksheet.AutoFilter.IsEnabled)
                {
                    var autoFilterRange = worksheet.AutoFilter.RequiredRange;
                    var definedName = new DefinedName
                    {
                        Name = "_xlnm._FilterDatabase",
                        LocalSheetId = sheetId,
                        Text = worksheet.Name.EscapeSheetName() + "!" +
                               autoFilterRange.RangeAddress.FirstAddress.ToStringFixed(
                                   XLReferenceStyle.A1) +
                               ":" +
                               autoFilterRange.RangeAddress.LastAddress.ToStringFixed(
                                   XLReferenceStyle.A1),
                        Hidden = BooleanValue.FromBoolean(true)
                    };
                    definedNames.AppendChild(definedName);
                }

                // The areas, rows and columns of the page setup replace print areas and print titles that are a formula.
                var hasAreas = worksheet.PageSetup.PrintAreas.Any();
                var hasTitles = worksheet.PageSetup.FirstRowToRepeatAtTop > 0 || worksheet.PageSetup.FirstColumnToRepeatAtLeft > 0;
                foreach (var xlDefinedName in worksheet.DefinedNames.Where<XLDefinedName>(n => n.Name != "_xlnm._FilterDatabase"))
                {
                    var isReplaced = (hasAreas && xlDefinedName.Name == XLPrintAreas.DefinedName)
                                     || (hasTitles && xlDefinedName.Name == XLPageSetup.PrintTitlesName);
                    if (!isReplaced)
                        definedNames.AppendChild(CreateDefinedName(xlDefinedName, sheetId));
                }

                var definedNameTextRow = String.Empty;
                var definedNameTextColumn = String.Empty;
                if (worksheet.PageSetup.FirstRowToRepeatAtTop > 0)
                {
                    definedNameTextRow = worksheet.Name.EscapeSheetName() + "!" + worksheet.PageSetup.FirstRowToRepeatAtTop
                                         + ":" + worksheet.PageSetup.LastRowToRepeatAtTop;
                }
                if (worksheet.PageSetup.FirstColumnToRepeatAtLeft > 0)
                {
                    var minColumn = worksheet.PageSetup.FirstColumnToRepeatAtLeft;
                    var maxColumn = worksheet.PageSetup.LastColumnToRepeatAtLeft;
                    definedNameTextColumn = worksheet.Name.EscapeSheetName() + "!" +
                                            XLHelper.GetColumnLetterFromNumber(minColumn)
                                            + ":" + XLHelper.GetColumnLetterFromNumber(maxColumn);
                }

                string titles;
                if (definedNameTextColumn.Length > 0)
                {
                    titles = definedNameTextColumn;
                    if (definedNameTextRow.Length > 0)
                        titles += "," + definedNameTextRow;
                }
                else
                    titles = definedNameTextRow;

                if (titles.Length <= 0) continue;

                var definedName2 = new DefinedName
                {
                    Name = XLPageSetup.PrintTitlesName,
                    LocalSheetId = sheetId,
                    Text = titles
                };

                definedNames.AppendChild(definedName2);
            }

            foreach (var unsupportedSheet in xlWorkbook.UnsupportedSheets)
            {
                foreach (var xlDefinedName in unsupportedSheet.DefinedNames)
                    definedNames.AppendChild(CreateDefinedName(xlDefinedName, (UInt32)unsupportedSheet.Position - 1));
            }

            foreach (var xlDefinedName in xlWorkbook.DefinedNamesInternal)
            {
                if (!context.DefinedNamesToDelete.Contains(xlDefinedName.Name))
                    definedNames.AppendChild(CreateDefinedName(xlDefinedName, null));
            }

            // The text of a defined name is an ST_Formula. It is an ST_Xstring, so encode special characters.
            foreach (var definedName in definedNames.Elements<DefinedName>())
                definedName.Text = XmlEncoder.EncodeString(definedName.Text);

            workbook.DefinedNames = definedNames;

            if (workbook.CalculationProperties == null)
                workbook.CalculationProperties = new CalculationProperties { CalculationId = 125725U };

            if (xlWorkbook.CalculateMode == XLCalculateMode.Default)
                workbook.CalculationProperties.CalculationMode = null;
            else
                workbook.CalculationProperties.CalculationMode = xlWorkbook.CalculateMode.ToOpenXml();

            if (xlWorkbook.ReferenceStyle == XLReferenceStyle.Default)
                workbook.CalculationProperties.ReferenceMode = null;
            else
                workbook.CalculationProperties.ReferenceMode = xlWorkbook.ReferenceStyle.ToOpenXml();

            workbook.CalculationProperties.ForceFullCalculation = OpenXmlHelper.GetBooleanValue(xlWorkbook.ForceFullCalculation, false);
            workbook.CalculationProperties.FullCalculationOnLoad = OpenXmlHelper.GetBooleanValue(xlWorkbook.FullCalculationOnLoad, false);

            // The default value of these attributes is true. But the workbook has the value false if it is new or
            // if the loaded file has no attribute. So the save writes false only if the file already has the attribute.
            if (xlWorkbook.CalculationOnSave || workbook.CalculationProperties.CalculationOnSave is not null)
                workbook.CalculationProperties.CalculationOnSave = xlWorkbook.CalculationOnSave;

            if (xlWorkbook.FullPrecision || workbook.CalculationProperties.FullPrecision is not null)
                workbook.CalculationProperties.FullPrecision = xlWorkbook.FullPrecision;
        }

        /// <summary>
        /// Find the active tab and the selected tabs.
        /// </summary>
        /// <returns>The index of the active tab.</returns>
        private static UInt32 SelectTabs(WorkbookPart workbookPart, Sheets sheets, XLWorkbook xlWorkbook, UInt32 firstVisibleTab, XLWorkbook.SaveContext context)
        {
            var activeTab = FindTabs(workbookPart, sheets, xlWorkbook, firstVisibleTab, context);
            var changedSheets = ((IEnumerable<XLWorksheet>)xlWorkbook.WorksheetsInternal)
                .Where(ws => ws.TabSelected != context.SelectedTabs.Contains(ws.SheetId))
                .ToList();
            if (changedSheets.Count > 0)
                context.SourceActions.Add(() => changedSheets.ForEach(ws => ws.TabSelected = !ws.TabSelected));

            return activeTab;
        }

        private static UInt32 FindTabs(WorkbookPart workbookPart, Sheets sheets, XLWorkbook xlWorkbook, UInt32 firstVisibleTab, XLWorkbook.SaveContext context)
        {
            var visibleSheets = xlWorkbook.WorksheetsInternal.Where<XLWorksheet>(ws => ws.Visibility == XLWorksheetVisibility.Visible).ToList();
            context.SelectedTabs.UnionWith(visibleSheets.Where(ws => ws.TabSelected).Select(ws => ws.SheetId));

            if (xlWorkbook.UnsupportedSheets.FirstOrDefault(us => us.IsActive) is { } activeUnsupportedSheet)
                return (UInt32)activeUnsupportedSheet.Position - 1;

            // A hidden sheet can't be the active sheet.
            var activeSheet = visibleSheets.FirstOrDefault(ws => ws.TabActive)
                              ?? visibleSheets.LastOrDefault(ws => ws.TabSelected)
                              ?? visibleSheets.FirstOrDefault(ws => ws.Position - 1 == firstVisibleTab);
            if (activeSheet is null)
                return firstVisibleTab;

            // The active sheet is one of the selected sheets. If it is not, the selection is from the time before
            // the sheet became active. Excel applies an edit to all selected sheets, so remove the old selection.
            if (!activeSheet.TabSelected)
            {
                var hasOldSelection = ClearUnsupportedSelection(workbookPart, sheets, xlWorkbook) || context.SelectedTabs.Count > 0;
                context.SelectedTabs.Clear();
                if (hasOldSelection)
                    context.SelectedTabs.Add(activeSheet.SheetId);
            }
            else if (xlWorkbook.UnsupportedSheets.Any(us => us.IsReplaced))
            {
                ClearUnsupportedSelection(workbookPart, sheets, xlWorkbook);
            }

            return (UInt32)activeSheet.Position - 1;
        }

        private static bool ClearUnsupportedSelection(WorkbookPart workbookPart, Sheets sheets, XLWorkbook xlWorkbook)
        {
            var hasSelection = false;
            foreach (var unsupportedSheet in xlWorkbook.UnsupportedSheets)
            {
                var relId = sheets.Elements<Sheet>().First(s => s.SheetId?.Value == unsupportedSheet.SheetId).Id?.Value;
                if (relId is null)
                    continue;

                OpenXmlElement? views = workbookPart.GetPartById(relId) switch
                {
                    ChartsheetPart part => part.Chartsheet?.ChartSheetViews,
                    DialogsheetPart part => part.DialogSheet?.SheetViews,
                    MacroSheetPart part => part.Macrosheet?.SheetViews,
                    _ => null,
                };
                foreach (var view in views?.ChildElements.ToList() ?? [])
                {
                    if (view is ChartSheetView { TabSelected.Value: true } chartSheetView)
                        chartSheetView.TabSelected = null;
                    else if (view is SheetView { TabSelected.Value: true } sheetView)
                        sheetView.TabSelected = null;
                    else
                        continue;

                    hasSelection = true;
                }
            }

            return hasSelection;
        }

        private static DefinedName CreateDefinedName(XLDefinedName xlDefinedName, UInt32? localSheetId)
        {
            var definedName = new DefinedName
            {
                Name = xlDefinedName.Name,
                LocalSheetId = localSheetId,
                Text = FormulaTransformation.ReplaceDynamicArrayOperators(xlDefinedName.RefersTo)
            };

            if (!xlDefinedName.Visible)
                definedName.Hidden = BooleanValue.FromBoolean(true);

            if (!String.IsNullOrWhiteSpace(xlDefinedName.Comment))
                definedName.Comment = xlDefinedName.Comment;

            return definedName;
        }
    }
}
