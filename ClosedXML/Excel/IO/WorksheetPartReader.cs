using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Xml;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using StringItem = ClosedXML.Excel.CalcEngine.OneOf<string, ClosedXML.Excel.XLImmutableRichText>;

namespace ClosedXML.Excel.IO;

internal class WorksheetPartReader
{
    private static readonly FieldInfo OpenXmlPartXmlReaderField = typeof(OpenXmlPartReader).GetField("_xmlReader", BindingFlags.Instance | BindingFlags.NonPublic)
        ?? throw new InvalidOperationException("OpenXmlPartReader._xmlReader was not found.");

    private static readonly FieldInfo OpenXmlPartElementStateField = typeof(OpenXmlPartReader).GetField("_elementState", BindingFlags.Instance | BindingFlags.NonPublic)
        ?? throw new InvalidOperationException("OpenXmlPartReader._elementState was not found.");

    private static readonly object OpenXmlLoadEndState = Enum.Parse(OpenXmlPartElementStateField.FieldType, "LoadEnd");

    /// <summary>
    /// Load the element at the current position of the <paramref name="reader"/>.
    /// </summary>
    private static T LoadElement<T>(OpenXmlPartReader reader)
        where T : OpenXmlElement
    {
        return reader.LoadCurrentElement() as T ?? throw PartStructureException.ExpectedElementNotFound(typeof(T).Name);
    }

    /// <summary>
    /// Parse the text of an attribute that is present as a number.
    /// </summary>
    private static Int32 ParseInt32(OpenXmlSimpleType value, String attributeName)
    {
        return Int32.Parse(value.InnerText ?? throw PartStructureException.MissingAttribute(attributeName));
    }

    internal void LoadWorksheet(XLWorksheet ws, WorksheetPart worksheetPart, List<StringItem> sst, LoadContext context)
    {
        PageSetupProperties? pageSetupProperties = null;

        using (var reader = new OpenXmlPartReader(worksheetPart))
        {
            Type[] ignoredElements = new Type[]
            {
                    typeof(CustomSheetViews) // Custom sheet views contain its own auto filter data, and more, which should be ignored for now
            };

            while (reader.Read())
            {
                while (ignoredElements.Contains(reader.ElementType))
                    reader.ReadNextSibling();

                if (reader.ElementType == typeof(SheetFormatProperties))
                {
                    var sheetFormatProperties = LoadElement<SheetFormatProperties>(reader);
                    if (sheetFormatProperties != null)
                    {
                        if (sheetFormatProperties.DefaultRowHeight != null)
                            ws.RowHeight = sheetFormatProperties.DefaultRowHeight;

                        ws.RowHeightChanged = (sheetFormatProperties.CustomHeight != null &&
                                               sheetFormatProperties.CustomHeight.Value);

                        if (sheetFormatProperties.DefaultColumnWidth != null)
                            ws.ColumnWidth = XLHelper.ConvertWidthToNoC(sheetFormatProperties.DefaultColumnWidth.Value, ws.Workbook);
                        else if (sheetFormatProperties.BaseColumnWidth != null)
                            ws.ColumnWidth = XLHelper.CalculateColumnWidth(sheetFormatProperties.BaseColumnWidth.Value, ws.Workbook);
                    }
                }
                else if (reader.ElementType == typeof(SheetViews))
                    LoadSheetViews(LoadElement<SheetViews>(reader), ws);
                else if (reader.ElementType == typeof(MergeCells))
                {
                    var mergedCells = LoadElement<MergeCells>(reader);
                    if (mergedCells != null)
                    {
                        foreach (MergeCell mergeCell in mergedCells.Elements<MergeCell>())
                        {
                            var reference = mergeCell.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
                            var mergedRange = ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("ref", reference);
                            mergedRange.Merge(false);
                        }
                    }
                }
                else if (reader.ElementType == typeof(Columns))
                    LoadColumns(ws, LoadElement<Columns>(reader));
                else if (reader.ElementType == typeof(SheetData))
                    LoadSheetData(ws, sst, context, reader);
                else if (reader.ElementType == typeof(AutoFilter))
                    AutoFilterReader.LoadAutoFilter(LoadElement<AutoFilter>(reader), ws);
                else if (reader.ElementType == typeof(SortState))
                    ws.SortState = XLSortState.TryLoad(LoadElement<SortState>(reader), isInTable: false, ws.Workbook.Styles, out var sortState) ? sortState : null;
                else if (reader.ElementType == typeof(SheetProtection))
                    LoadSheetProtection(LoadElement<SheetProtection>(reader), ws);
                else if (reader.ElementType == typeof(DataValidations))
                    LoadDataValidations(LoadElement<DataValidations>(reader), ws);
                else if (reader.ElementType == typeof(ConditionalFormatting))
                    LoadConditionalFormatting(LoadElement<ConditionalFormatting>(reader), ws, context);
                else if (reader.ElementType == typeof(Hyperlinks))
                    LoadHyperlinks(LoadElement<Hyperlinks>(reader), worksheetPart, ws);
                else if (reader.ElementType == typeof(PrintOptions))
                    LoadPrintOptions(LoadElement<PrintOptions>(reader), ws);
                else if (reader.ElementType == typeof(PageMargins))
                    LoadPageMargins(LoadElement<PageMargins>(reader), ws);
                else if (reader.ElementType == typeof(PageSetup))
                    LoadPageSetup(LoadElement<PageSetup>(reader), ws, pageSetupProperties);
                else if (reader.ElementType == typeof(HeaderFooter))
                    LoadHeaderFooter(LoadElement<HeaderFooter>(reader), ws);
                else if (reader.ElementType == typeof(SheetProperties))
                    LoadSheetProperties(LoadElement<SheetProperties>(reader), ws, out pageSetupProperties);
                else if (reader.ElementType == typeof(RowBreaks))
                    LoadRowBreaks(LoadElement<RowBreaks>(reader), ws);
                else if (reader.ElementType == typeof(ColumnBreaks))
                    LoadColumnBreaks(LoadElement<ColumnBreaks>(reader), ws);
                else if (reader.ElementType == typeof(WorksheetExtensionList))
                    LoadExtensions(LoadElement<WorksheetExtensionList>(reader), ws);
                else if (reader.ElementType == typeof(LegacyDrawing))
                    ws.LegacyDrawingId = LoadElement<LegacyDrawing>(reader).Id?.Value;
            }
            reader.Close();
        }
    }

    // TODO: Replace temporary method to read <SheetData>, so it doesn't have to touch the OpenXmlPartReader internals
    private static void LoadSheetData(XLWorksheet ws, List<StringItem> sst, LoadContext context, OpenXmlPartReader reader)
    {
        var xmlReader = OpenXmlPartXmlReaderField.GetValue(reader) as XmlReader
            ?? throw new InvalidOperationException("OpenXmlPartReader has no XML reader.");

        // Empty <sheetData/> is already consumed by OpenXmlPartReader (LeafStart).
        if (xmlReader.NodeType != XmlNodeType.Element || xmlReader.IsEmptyElement)
            return;

        using (var treeReader = new XmlTreeReader(xmlReader, XmlToEnumMapper.Instance, ws.Workbook.StrictAttributeParsing, leaveOpen: true))
        {
            var sheetDataReader = new SheetDataReader(treeReader, ws, ws.Workbook.Styles, sst, context);
            sheetDataReader.ParseCtSheetData("sheetData", OpenXmlConst.Main2006SsNs);
            sheetDataReader.SetSpillRanges();
        }

        if (xmlReader.NodeType == XmlNodeType.EndElement)
            xmlReader.Read();

        OpenXmlPartElementStateField.SetValue(reader, OpenXmlLoadEndState);
    }

    private static void LoadSheetProperties(SheetProperties sheetProperty, XLWorksheet ws, out PageSetupProperties? pageSetupProperties)
    {
        pageSetupProperties = null;
        if (sheetProperty == null) return;

        if (sheetProperty.TabColor != null)
            ws.TabColor = sheetProperty.TabColor.ToClosedXMLColor();

        if (sheetProperty.OutlineProperties != null)
        {
            if (sheetProperty.OutlineProperties.SummaryBelow != null)
            {
                ws.Outline.SummaryVLocation = sheetProperty.OutlineProperties.SummaryBelow
                    ? XLOutlineSummaryVLocation.Bottom
                    : XLOutlineSummaryVLocation.Top;
            }

            if (sheetProperty.OutlineProperties.SummaryRight != null)
            {
                ws.Outline.SummaryHLocation = sheetProperty.OutlineProperties.SummaryRight
                    ? XLOutlineSummaryHLocation.Right
                    : XLOutlineSummaryHLocation.Left;
            }
        }

        if (sheetProperty.PageSetupProperties != null)
            pageSetupProperties = sheetProperty.PageSetupProperties;

        // The number of pages is in an optional element. The default is one page.
        if (OpenXmlHelper.GetBooleanValueAsBool(sheetProperty.PageSetupProperties?.FitToPage, false))
            ws.PageSetup.FitToPages(1, 1);
    }

    private static void LoadColumns(XLWorksheet ws, Columns columns)
    {
        if (columns == null) return;

        // Sheet doesn't have a format, only column spans have format. When whole sheet is selected
        // to change format, Excel will mark all cols spans as having a particular format. Format
        // is considered a sheet format when all columns have a format and it's in the last column.
        var colSpanFormats = columns.Elements<Column>().Select(c => (MinColumn: c.Min?.Value, MaxColumn: c.Max?.Value, XfId: c.Style?.Value ?? 0)).ToArray();
        var allColsHaveFormat = colSpanFormats.Sum(x => x.MaxColumn - x.MinColumn + 1) == XLHelper.MaxColumnNumber;
        var sheetHasFormatOfLastSpan = false;
        if (allColsHaveFormat)
        {
            var lastColumnXfId = colSpanFormats.Single(x => x.MaxColumn == XLHelper.MaxColumnNumber).XfId;
            sheetHasFormatOfLastSpan = lastColumnXfId != 0;
            ApplyStyle(ws, checked((int)lastColumnXfId), ws.Workbook.Styles);
        }

        var lastSpan = columns.Elements<Column>().FirstOrDefault(c => c.Max?.Value == XLHelper.MaxColumnNumber);
        if (lastSpan is not null)
        {
            var isHidden = lastSpan.Hidden?.Value ?? false;
            var collapsed = lastSpan.Collapsed?.Value ?? false;
            var outlineLevel = lastSpan.OutlineLevel?.Value ?? 0;

            // If all columns have a span, the sheet has the width of the last span, as it has its format.
            // Without a span for each column, the width belongs only to the columns of the last span.
            if (allColsHaveFormat && !isHidden && lastSpan.Width?.Value is { } lastSpanWidth)
                ws.ColumnWidth = lastSpanWidth - XLConstants.ColumnWidthOffset;

            // The sheet can't keep the other properties, or the first column of the last span.
            if (!allColsHaveFormat || isHidden || collapsed || outlineLevel > 0)
            {
                var firstColumn = lastSpan.Min?.Value ?? throw PartStructureException.MissingAttribute("min");
                var width = lastSpan.Width?.Value - XLConstants.ColumnWidthOffset ?? ws.ColumnWidth;
                ws.Internals.ColumnsCollection.Tail = new XLColumnTail(checked((int)firstColumn), width)
                {
                    IsHidden = isHidden,
                    Collapsed = collapsed,
                    OutlineLevel = outlineLevel,
                    FormatValue = lastSpan.Style?.Value is { } styleIndex ? ws.Workbook.Styles.CellFormats[checked((int)styleIndex)] : null,
                };
            }
        }

        foreach (Column col in columns.Elements<Column>())
        {
            //IXLStylized toApply;
            var minColumn = col.Min?.Value ?? throw PartStructureException.MissingAttribute("min");
            var maxColumn = col.Max?.Value ?? throw PartStructureException.MissingAttribute("max");
            if (maxColumn == XLHelper.MaxColumnNumber) continue;

            var xlColumns = (XLColumns)ws.Columns(checked((int)minColumn), checked((int)maxColumn));
            if (col.Width != null)
            {
                Double width = col.Width - XLConstants.ColumnWidthOffset;
                //if (width < 0) width = 0;
                xlColumns.Width = width;
            }
            else
                xlColumns.Width = ws.ColumnWidth;

            if (col.Hidden != null && col.Hidden)
                xlColumns.Hide();

            if (col.Collapsed != null && col.Collapsed)
                xlColumns.CollapseOnly();

            if (col.OutlineLevel != null)
            {
                var outlineLevel = Math.Min((int)col.OutlineLevel.Value, XLHelper.MaxOutlineLevel);
                xlColumns.ForEach(c => c.OutlineLevel = outlineLevel);
            }

            if (col.Style?.Value is { } styleIndex)
            {
                ApplyStyle(xlColumns, checked((int)styleIndex), ws.Workbook.Styles);
            }
            else if (sheetHasFormatOfLastSpan)
            {
                // Without the attribute, a column has the format 0 and not the format of the last span.
                ApplyStyle(xlColumns, 0, ws.Workbook.Styles);
            }
        }
    }

    private static void LoadSheetViews(SheetViews sheetViews, XLWorksheet ws)
    {
        if (sheetViews == null) return;

        var sheetView = sheetViews.Elements<SheetView>().FirstOrDefault();

        if (sheetView == null) return;

        if (sheetView.RightToLeft != null) ws.RightToLeft = sheetView.RightToLeft.Value;
        if (sheetView.ShowFormulas != null) ws.ShowFormulas = sheetView.ShowFormulas.Value;
        if (sheetView.ShowGridLines != null) ws.ShowGridLines = sheetView.ShowGridLines.Value;
        if (sheetView.ShowOutlineSymbols != null)
            ws.ShowOutlineSymbols = sheetView.ShowOutlineSymbols.Value;
        if (sheetView.ShowRowColHeaders != null) ws.ShowRowColHeaders = sheetView.ShowRowColHeaders.Value;
        if (sheetView.ShowRuler != null) ws.ShowRuler = sheetView.ShowRuler.Value;
        if (sheetView.ShowWhiteSpace != null) ws.ShowWhiteSpace = sheetView.ShowWhiteSpace.Value;
        if (sheetView.ShowZeros != null) ws.ShowZeros = sheetView.ShowZeros.Value;
        if (sheetView.TabSelected != null) ws.TabSelected = sheetView.TabSelected.Value;

        var selection = sheetView.Elements<Selection>().FirstOrDefault();
        if (selection != null)
        {
            if (selection.SequenceOfReferences?.InnerText is { } selectedReferences)
                ws.Ranges(selectedReferences.Replace(" ", ",")).Select();

            if (selection.ActiveCell?.Value is { } activeCell)
            {
                var activeXLCell = ws.Cell(activeCell) ?? throw PartStructureException.InvalidAttributeFormat("activeCell", activeCell);
                activeXLCell.SetActive();
            }
        }

        // The zoom scale is for the view, so set the view first.
        if (sheetView.View != null)
            ws.SheetView.View = sheetView.View.Value.ToClosedXml();
        if (sheetView.ZoomScale != null)
            ws.SheetView.ZoomScale = (int)UInt32Value.ToUInt32(sheetView.ZoomScale);
        if (sheetView.ZoomScaleNormal != null)
            ws.SheetView.ZoomScaleNormal = (int)UInt32Value.ToUInt32(sheetView.ZoomScaleNormal);
        if (sheetView.ZoomScalePageLayoutView != null)
            ws.SheetView.ZoomScalePageLayoutView = (int)UInt32Value.ToUInt32(sheetView.ZoomScalePageLayoutView);
        if (sheetView.ZoomScaleSheetLayoutView != null)
            ws.SheetView.ZoomScaleSheetLayoutView = (int)UInt32Value.ToUInt32(sheetView.ZoomScaleSheetLayoutView);

        var pane = sheetView.Elements<Pane>().FirstOrDefault();
        if (pane is not null && new[] { PaneStateValues.Frozen, PaneStateValues.FrozenSplit }.Contains(pane.State?.Value ?? PaneStateValues.Split))
        {
            if (pane.HorizontalSplit != null)
                ws.SheetView.SplitColumn = (Int32)pane.HorizontalSplit.Value;
            if (pane.VerticalSplit != null)
                ws.SheetView.SplitRow = (Int32)pane.VerticalSplit.Value;
        }

        if (sheetView.TopLeftCell?.Value is { } topLeftCell && XLHelper.IsValidA1Address(topLeftCell) && ws.Cell(topLeftCell) is { } topLeftXLCell)
            ws.SheetView.TopLeftCellAddress = topLeftXLCell.Address;
    }

    private static void LoadSheetProtection(SheetProtection sp, XLWorksheet ws)
    {
        if (sp == null) return;

        ws.Protection.IsProtected = OpenXmlHelper.GetBooleanValueAsBool(sp.Sheet, false);

        var algorithmName = sp.AlgorithmName?.Value ?? string.Empty;
        if (String.IsNullOrEmpty(algorithmName))
        {
            ws.Protection.PasswordHash = sp.Password?.Value ?? string.Empty;
            ws.Protection.Base64EncodedSalt = string.Empty;
        }
        else if (DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.IsValidDescription(algorithmName))
        {
            ws.Protection.Algorithm = DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.FromDescription(algorithmName);
            ws.Protection.PasswordHash = sp.HashValue?.Value ?? string.Empty;
            ws.Protection.SpinCount = sp.SpinCount?.Value ?? 0;
            ws.Protection.Base64EncodedSalt = sp.SaltValue?.Value ?? string.Empty;
        }

        ws.Protection.AllowElement(XLSheetProtectionElements.FormatCells, !OpenXmlHelper.GetBooleanValueAsBool(sp.FormatCells, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.FormatColumns, !OpenXmlHelper.GetBooleanValueAsBool(sp.FormatColumns, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.FormatRows, !OpenXmlHelper.GetBooleanValueAsBool(sp.FormatRows, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.InsertColumns, !OpenXmlHelper.GetBooleanValueAsBool(sp.InsertColumns, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.InsertHyperlinks, !OpenXmlHelper.GetBooleanValueAsBool(sp.InsertHyperlinks, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.InsertRows, !OpenXmlHelper.GetBooleanValueAsBool(sp.InsertRows, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.DeleteColumns, !OpenXmlHelper.GetBooleanValueAsBool(sp.DeleteColumns, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.DeleteRows, !OpenXmlHelper.GetBooleanValueAsBool(sp.DeleteRows, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.AutoFilter, !OpenXmlHelper.GetBooleanValueAsBool(sp.AutoFilter, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.PivotTables, !OpenXmlHelper.GetBooleanValueAsBool(sp.PivotTables, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.Sort, !OpenXmlHelper.GetBooleanValueAsBool(sp.Sort, true));
        ws.Protection.AllowElement(XLSheetProtectionElements.EditScenarios, !OpenXmlHelper.GetBooleanValueAsBool(sp.Scenarios, true));

        ws.Protection.AllowElement(XLSheetProtectionElements.EditObjects, !OpenXmlHelper.GetBooleanValueAsBool(sp.Objects, false));
        ws.Protection.AllowElement(XLSheetProtectionElements.SelectLockedCells, !OpenXmlHelper.GetBooleanValueAsBool(sp.SelectLockedCells, false));
        ws.Protection.AllowElement(XLSheetProtectionElements.SelectUnlockedCells, !OpenXmlHelper.GetBooleanValueAsBool(sp.SelectUnlockedCells, false));
    }

    /// <summary>
    /// Loads the conditional formatting.
    /// </summary>
    // https://msdn.microsoft.com/en-us/library/documentformat.openxml.spreadsheet.conditionalformattingrule%28v=office.15%29.aspx?f=255&MSPPError=-2147217396
    private static void LoadConditionalFormatting(ConditionalFormatting conditionalFormatting, XLWorksheet ws, LoadContext context)
    {
        if (conditionalFormatting == null) return;

        var differentialFormats = ws.Workbook.Styles.DifferentialFormats;
        foreach (var fr in conditionalFormatting.Elements<ConditionalFormattingRule>())
        {
            var references = conditionalFormatting.SequenceOfReferences?.Items ?? throw PartStructureException.MissingAttribute("sqref");
            var ranges = references.Select(sor => sor.Value is { } reference
                ? ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("sqref", reference)
                : throw PartStructureException.MissingAttribute("sqref"));
            var conditionalFormat = new XLConditionalFormat(ws, XLAreaList.FromRanges(ws, ranges));

            conditionalFormat.StopIfTrue = OpenXmlHelper.GetBooleanValueAsBool(fr.StopIfTrue, false);

            // TODO Styles: CF with empty format is technically legal, but seriously suss. Investigate.
            if (fr.FormatId is not null)
            {
                conditionalFormat.FormatValue = differentialFormats[checked((int)fr.FormatId.Value)];
            }

            // The conditional formatting type is compulsory. If it doesn't exist, skip the entire rule.
            if (fr.Type == null) continue;
            conditionalFormat.ConditionalFormatType = fr.Type.Value.ToClosedXml();
            conditionalFormat.Priority = Math.Min(fr.Priority?.Value ?? int.MaxValue, XLConditionalFormat.MaxLoadedPriority);

            // Although formulas are directly used only by CellIs and Expression type, other
            // format types also write them for evaluation to the workbook, e.g. rule to
            // IsBlank writes `LEN(TRIM(A2))=0` or ContainsText writes `NOT(ISERROR(SEARCH("hello",A2)))`.
            if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.CellIs)
            {
                conditionalFormat.Operator = (fr.Operator?.Value ?? throw PartStructureException.MissingAttribute("operator")).ToClosedXml();

                // The XML schema allows up to three <formula> tags, but at most two are used.
                // Some producers emit empty <formula> tags that should be ignored and extra
                // non-empty formulas should also be ignored (Excel behavior).
                var nonEmptyFormulas = fr.Elements<Formula>()
                    .Where(static f => !String.IsNullOrEmpty(f.Text))
                    .Select<Formula, XLFormula>(f => GetFormula(DecodeFormula(f.Text)))
                    .ToList();
                if (conditionalFormat.Operator is XLCFOperator.Between or XLCFOperator.NotBetween)
                {
                    var formulas = nonEmptyFormulas.Take(2).ToList();
                    if (formulas.Count != 2)
                        throw PartStructureException.IncorrectElementsCount();

                    conditionalFormat.Values.Add(formulas[0]);
                    conditionalFormat.Values.Add(formulas[1]);
                }
                else
                {
                    // Other XLCFOperators expect one argument.
                    var operatorArg = nonEmptyFormulas.FirstOrDefault();
                    if (operatorArg is null)
                        throw PartStructureException.IncorrectElementsCount();

                    conditionalFormat.Values.Add(operatorArg);
                }
            }
            else if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.Expression)
            {
                var formula = fr.Elements<Formula>()
                    .Where(static f => !String.IsNullOrEmpty(f.Text))
                    .FirstOrDefault();

                if (formula is null)
                    throw PartStructureException.IncorrectElementsCount();

                conditionalFormat.Values.Add(GetFormula(DecodeFormula(formula.Text)));
            }
            else if (conditionalFormat.ConditionalFormatType is
                     XLConditionalFormatType.ContainsText or
                     XLConditionalFormatType.NotContainsText or
                     XLConditionalFormatType.StartsWith or
                     XLConditionalFormatType.EndsWith)
            {
                conditionalFormat.Values.Add(XLFormula.Text(XStringConvert.Decode(fr.Text?.Value)));
            }
            else if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.Top10)
            {
                if (fr.Percent != null)
                    conditionalFormat.Percent = fr.Percent.Value;
                if (fr.Bottom != null)
                    conditionalFormat.Bottom = fr.Bottom.Value;
                if (fr.Rank != null)
                    conditionalFormat.Values.Add(GetFormula(fr.Rank.Value.ToString()));
            }
            else if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.TimePeriod)
            {
                if (fr.TimePeriod != null)
                    conditionalFormat.TimePeriod = fr.TimePeriod.Value.ToClosedXml();
                else
                    conditionalFormat.TimePeriod = XLTimePeriod.Yesterday;
            }
            else if (conditionalFormat.ConditionalFormatType == XLConditionalFormatType.AboveAverage)
            {
                conditionalFormat.AverageOptions = new XLCFAverageOptions
                {
                    AboveAverage = OpenXmlHelper.GetBooleanValueAsBool(fr.AboveAverage, true),
                    EqualAverage = OpenXmlHelper.GetBooleanValueAsBool(fr.EqualAverage, false),
                    StdDev = fr.StdDev?.Value,
                };
            }

            if (fr.Elements<ColorScale>().Any())
            {
                var colorScale = fr.Elements<ColorScale>().First();
                ExtractConditionalFormatValueObjects(conditionalFormat, colorScale);
            }
            else if (fr.Elements<DataBar>().Any())
            {
                var dataBar = fr.Elements<DataBar>().First();
                if (dataBar.ShowValue != null)
                    conditionalFormat.ShowBarOnly = !dataBar.ShowValue.Value;

                var id = fr.Descendants<X14.Id>().FirstOrDefault();
                if (id != null && id.Text != null && !String.IsNullOrWhiteSpace(id.Text))
                    conditionalFormat.Id = new Guid(id.Text.Substring(1, id.Text.Length - 2));

                ExtractConditionalFormatValueObjects(conditionalFormat, dataBar);
            }
            else if (fr.Elements<IconSet>().Any())
            {
                var iconSet = fr.Elements<IconSet>().First();
                if (iconSet.ShowValue != null)
                    conditionalFormat.ShowIconOnly = !iconSet.ShowValue.Value;
                if (iconSet.Reverse != null)
                    conditionalFormat.ReverseIconOrder = iconSet.Reverse.Value;

                if (iconSet.IconSetValue != null)
                    conditionalFormat.IconSetStyle = iconSet.IconSetValue.Value.ToClosedXml();
                else
                    conditionalFormat.IconSetStyle = XLIconSetStyle.ThreeTrafficLights1;

                ExtractConditionalFormatValueObjects(conditionalFormat, iconSet);
            }

            var isPivotTableFormatting = conditionalFormatting.Pivot?.Value ?? false;
            if (isPivotTableFormatting)
                context.AddPivotTableCf(ws.Name, conditionalFormat);
            else
                ws.ConditionalFormats.Add(conditionalFormat);
        }
    }

    /// <summary>
    /// Get the text of an <c>ST_Formula</c>. It can contain escaped characters (<c>_xHHHH_</c>).
    /// </summary>
    private static string DecodeFormula(string text) => FormulaTransformation.RestoreSpillOperator(XStringConvert.Decode(text));

    private static XLFormula GetFormula(String value)
    {
        var formula = new XLFormula();
        formula._value = value;
        formula.IsFormula = !(value[0] == '"' && value.EndsWith("\""));
        return formula;
    }

    private static void ExtractConditionalFormatValueObjects(XLConditionalFormat conditionalFormat, OpenXmlElement element)
    {
        foreach (var c in element.Elements<ConditionalFormatValueObject>())
        {
            if (c.Type != null)
                conditionalFormat.ContentTypes.Add(c.Type.Value.ToClosedXml());
            if (c.Val?.Value is { } threshold)
                conditionalFormat.Values.Add(XLFormula.CreateThreshold(c.Type?.Value.ToClosedXml(), FormulaTransformation.RestoreSpillOperator(threshold)));
            else
                conditionalFormat.Values.Add(null);

            if (c.GreaterThanOrEqual != null)
                conditionalFormat.IconSetOperators.Add(c.GreaterThanOrEqual.Value ? XLCFIconSetOperator.EqualOrGreaterThan : XLCFIconSetOperator.GreaterThan);
            else
                conditionalFormat.IconSetOperators.Add(XLCFIconSetOperator.EqualOrGreaterThan);
        }
        foreach (var c in element.Elements<Color>())
        {
            conditionalFormat.Colors.Add(c.ToClosedXMLColor());
        }
    }

    private static void LoadDataValidations(DataValidations dataValidations, XLWorksheet ws)
    {
        if (dataValidations == null) return;

        foreach (DataValidation dvs in dataValidations.Elements<DataValidation>())
        {
            String? txt = dvs.SequenceOfReferences?.InnerText;
            if (String.IsNullOrWhiteSpace(txt)) continue;
            var dvt = CreateDataValidation(ws, txt, out var firstArea);
            if (dvs.AllowBlank != null) dvt.IgnoreBlanks = dvs.AllowBlank;
            if (dvs.ShowDropDown != null) dvt.InCellDropdown = !dvs.ShowDropDown.Value;
            if (dvs.ShowErrorMessage != null) dvt.ShowErrorMessage = dvs.ShowErrorMessage;
            if (dvs.ShowInputMessage != null) dvt.ShowInputMessage = dvs.ShowInputMessage;
            if (dvs.PromptTitle?.Value is { } promptTitle) dvt.InputTitle = XStringConvert.Decode(promptTitle);
            if (dvs.Prompt?.Value is { } prompt) dvt.InputMessage = XStringConvert.Decode(prompt);
            if (dvs.ErrorTitle?.Value is { } errorTitle) dvt.ErrorTitle = XStringConvert.Decode(errorTitle);
            if (dvs.Error?.Value is { } error) dvt.ErrorMessage = XStringConvert.Decode(error);
            if (dvs.ErrorStyle != null) dvt.ErrorStyle = dvs.ErrorStyle.Value.ToClosedXml();
            if (dvs.Type != null) dvt.AllowedValues = dvs.Type.Value.ToClosedXml();
            if (dvs.Operator != null) dvt.Operator = dvs.Operator.Value.ToClosedXml();
            SetFormulas(
                dvt,
                firstArea,
                dvs.Formula1 is { } formula1 ? DecodeFormula(formula1.Text) : null,
                dvs.Formula2 is { } formula2 ? DecodeFormula(formula2.Text) : null);
        }
    }

    /// <summary>
    /// Create one data validation for all areas, because the formulas are relative to the first cell of the first area.
    /// </summary>
    /// <param name="ws">The sheet of the data validation.</param>
    /// <param name="sequenceOfReferences">The areas in the file.</param>
    /// <param name="firstArea">The first area in the file.</param>
    private static XLDataValidation CreateDataValidation(XLWorksheet ws, string sequenceOfReferences, out Area firstArea)
    {
        var areas = sequenceOfReferences.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        firstArea = Area.Parse(areas[0]);
        var dataValidation = ws.DataValidations.Create(firstArea);
        foreach (var area in areas.Skip(1))
            ws.DataValidations.AddArea(dataValidation, Area.Parse(area));

        return dataValidation;
    }

    /// <summary>
    /// Set the formulas from the file. They are relative to the first cell of the first area in the file.
    /// </summary>
    private static void SetFormulas(XLDataValidation dataValidation, Area firstArea, string? formula1, string? formula2)
    {
        dataValidation.SetLoadedFormulas(formula1, formula2);
        var areas = dataValidation.Areas;
        if (areas[0].FirstPoint == firstArea.FirstPoint)
            return;

        // Another area contains the first cell. Move the formulas only if they keep all references.
        dataValidation.Areas = new XLAreaList([firstArea, .. areas.DeleteWithoutShift(firstArea)]);
        if (dataValidation.CanMoveFormulas(areas[0].FirstPoint))
            dataValidation.SetAreas(areas);
    }

    private static void LoadHyperlinks(Hyperlinks hyperlinks, WorksheetPart worksheetPart, XLWorksheet ws)
    {
        var hyperlinkDictionary = new Dictionary<String, Uri>();
        if (worksheetPart.HyperlinkRelationships != null)
            hyperlinkDictionary = worksheetPart.HyperlinkRelationships.ToDictionary(hr => hr.Id, hr => hr.Uri);

        if (hyperlinks == null) return;

        foreach (Hyperlink hl in hyperlinks.Elements<Hyperlink>())
        {
            var reference = hl.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
            if (reference.Equals("#REF")) continue;
            String tooltip = hl.Tooltip?.Value ?? String.Empty;
            var xlRange = ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("ref", reference);
            foreach (XLCell xlCell in xlRange.Cells())
            {
                if (hl.Id?.Value is { } relId)
                    xlCell.SetCellHyperlink(new XLHyperlink(hyperlinkDictionary[relId], tooltip) { ExternalLocation = hl.Location?.Value });
                else if (hl.Location?.Value is { } location)
                    xlCell.SetCellHyperlink(new XLHyperlink(location, tooltip));
                else
                    xlCell.SetCellHyperlink(new XLHyperlink(reference, tooltip));
            }
        }
    }

    private static void LoadPrintOptions(PrintOptions printOptions, XLWorksheet ws)
    {
        if (printOptions == null) return;

        if (printOptions.GridLines != null)
            ws.PageSetup.ShowGridlines = printOptions.GridLines;
        if (printOptions.HorizontalCentered != null)
            ws.PageSetup.CenterHorizontally = printOptions.HorizontalCentered;
        if (printOptions.VerticalCentered != null)
            ws.PageSetup.CenterVertically = printOptions.VerticalCentered;
        if (printOptions.Headings != null)
            ws.PageSetup.ShowRowAndColumnHeadings = printOptions.Headings;
    }

    private static void LoadPageMargins(PageMargins pageMargins, XLWorksheet ws)
    {
        if (pageMargins == null) return;

        if (pageMargins.Bottom != null)
            ws.PageSetup.Margins.Bottom = pageMargins.Bottom;
        if (pageMargins.Footer != null)
            ws.PageSetup.Margins.Footer = pageMargins.Footer;
        if (pageMargins.Header != null)
            ws.PageSetup.Margins.Header = pageMargins.Header;
        if (pageMargins.Left != null)
            ws.PageSetup.Margins.Left = pageMargins.Left;
        if (pageMargins.Right != null)
            ws.PageSetup.Margins.Right = pageMargins.Right;
        if (pageMargins.Top != null)
            ws.PageSetup.Margins.Top = pageMargins.Top;
    }

    private static void LoadPageSetup(PageSetup pageSetup, XLWorksheet ws, PageSetupProperties? pageSetupProperties)
    {
        if (pageSetup == null) return;

        if (pageSetup.PaperSize != null)
            ws.PageSetup.PaperSize = (XLPaperSize)ParseInt32(pageSetup.PaperSize, "paperSize");
        if (pageSetup.Scale != null)
            ws.PageSetup.Scale = ParseInt32(pageSetup.Scale, "scale");
        if (pageSetupProperties != null && pageSetupProperties.FitToPage != null && pageSetupProperties.FitToPage.Value)
        {
            // The sheet does not use the scale, so the method also removes it.
            ws.PageSetup.FitToPages(
                pageSetup.FitToWidth == null ? 1 : ParseInt32(pageSetup.FitToWidth, "fitToWidth"),
                pageSetup.FitToHeight == null ? 1 : ParseInt32(pageSetup.FitToHeight, "fitToHeight"));
        }
        if (pageSetup.PageOrder != null)
            ws.PageSetup.PageOrder = pageSetup.PageOrder.Value.ToClosedXml();
        if (pageSetup.Orientation != null)
            ws.PageSetup.PageOrientation = pageSetup.Orientation.Value.ToClosedXml();
        if (pageSetup.BlackAndWhite != null)
            ws.PageSetup.BlackAndWhite = pageSetup.BlackAndWhite;
        if (pageSetup.Draft != null)
            ws.PageSetup.DraftQuality = pageSetup.Draft;
        if (pageSetup.CellComments != null)
            ws.PageSetup.ShowComments = pageSetup.CellComments.Value.ToClosedXml();
        if (pageSetup.Errors != null)
            ws.PageSetup.PrintErrorValue = pageSetup.Errors.Value.ToClosedXml();
        if (pageSetup.HorizontalDpi != null) ws.PageSetup.HorizontalDpi = (Int32)pageSetup.HorizontalDpi.Value;
        if (pageSetup.VerticalDpi != null) ws.PageSetup.VerticalDpi = (Int32)pageSetup.VerticalDpi.Value;
        if (pageSetup.FirstPageNumber?.HasValue ?? false)
            ws.PageSetup.FirstPageNumber = (int)pageSetup.FirstPageNumber.Value;
    }

    private static void LoadHeaderFooter(HeaderFooter headerFooter, XLWorksheet ws)
    {
        if (headerFooter == null) return;

        if (headerFooter.AlignWithMargins != null)
            ws.PageSetup.AlignHFWithMargins = headerFooter.AlignWithMargins;
        if (headerFooter.ScaleWithDoc != null)
            ws.PageSetup.ScaleHFWithDocument = headerFooter.ScaleWithDoc;

        if (headerFooter.DifferentFirst != null)
            ws.PageSetup.DifferentFirstPageOnHF = headerFooter.DifferentFirst;
        if (headerFooter.DifferentOddEven != null)
            ws.PageSetup.DifferentOddEvenPagesOnHF = headerFooter.DifferentOddEven;

        // Footers
        var xlFooter = (XLHeaderFooter)ws.PageSetup.Footer;
        var evenFooter = headerFooter.EvenFooter;
        if (evenFooter != null)
            xlFooter.SetInnerText(XLHFOccurrence.EvenPages, evenFooter.Text);
        var oddFooter = headerFooter.OddFooter;
        if (oddFooter != null)
            xlFooter.SetInnerText(XLHFOccurrence.OddPages, oddFooter.Text);
        var firstFooter = headerFooter.FirstFooter;
        if (firstFooter != null)
            xlFooter.SetInnerText(XLHFOccurrence.FirstPage, firstFooter.Text);
        // Headers
        var xlHeader = (XLHeaderFooter)ws.PageSetup.Header;
        var evenHeader = headerFooter.EvenHeader;
        if (evenHeader != null)
            xlHeader.SetInnerText(XLHFOccurrence.EvenPages, evenHeader.Text);
        var oddHeader = headerFooter.OddHeader;
        if (oddHeader != null)
            xlHeader.SetInnerText(XLHFOccurrence.OddPages, oddHeader.Text);
        var firstHeader = headerFooter.FirstHeader;
        if (firstHeader != null)
            xlHeader.SetInnerText(XLHFOccurrence.FirstPage, firstHeader.Text);

        ((XLHeaderFooter)ws.PageSetup.Header).SetAsInitial();
        ((XLHeaderFooter)ws.PageSetup.Footer).SetAsInitial();
    }

    private static void LoadRowBreaks(RowBreaks rowBreaks, XLWorksheet ws)
    {
        if (rowBreaks == null) return;

        // The reader skips a break without an id, because the break has no position.
        foreach (Break rowBreak in rowBreaks.Elements<Break>())
        {
            if (rowBreak.Id is { } id)
                ws.PageSetup.RowBreaks.Add(ParseInt32(id, "id"));
        }
    }

    private static void LoadColumnBreaks(ColumnBreaks columnBreaks, XLWorksheet ws)
    {
        if (columnBreaks == null) return;

        // The reader skips a break without an id, because the break has no position.
        foreach (Break columnBreak in columnBreaks.Elements<Break>())
        {
            if (columnBreak.Id is { } id)
                ws.PageSetup.ColumnBreaks.Add(ParseInt32(id, "id"));
        }
    }

    private static void LoadExtensions(WorksheetExtensionList extensions, XLWorksheet ws)
    {
        if (extensions == null)
        {
            return;
        }

        foreach (var dvs in extensions
                     .Descendants<X14.DataValidations>()
                     .SelectMany(dataValidations => dataValidations.Descendants<X14.DataValidation>()))
        {
            String? txt = dvs.ReferenceSequence?.InnerText;
            if (String.IsNullOrWhiteSpace(txt)) continue;
            var dvt = CreateDataValidation(ws, txt, out var firstArea);
            if (dvs.AllowBlank != null) dvt.IgnoreBlanks = dvs.AllowBlank;
            if (dvs.ShowDropDown != null) dvt.InCellDropdown = !dvs.ShowDropDown.Value;
            if (dvs.ShowErrorMessage != null) dvt.ShowErrorMessage = dvs.ShowErrorMessage;
            if (dvs.ShowInputMessage != null) dvt.ShowInputMessage = dvs.ShowInputMessage;
            if (dvs.PromptTitle?.Value is { } promptTitle) dvt.InputTitle = XStringConvert.Decode(promptTitle);
            if (dvs.Prompt?.Value is { } prompt) dvt.InputMessage = XStringConvert.Decode(prompt);
            if (dvs.ErrorTitle?.Value is { } errorTitle) dvt.ErrorTitle = XStringConvert.Decode(errorTitle);
            if (dvs.Error?.Value is { } error) dvt.ErrorMessage = XStringConvert.Decode(error);
            if (dvs.ErrorStyle != null) dvt.ErrorStyle = dvs.ErrorStyle.Value.ToClosedXml();
            if (dvs.Type != null) dvt.AllowedValues = dvs.Type.Value.ToClosedXml();
            if (dvs.Operator != null) dvt.Operator = dvs.Operator.Value.ToClosedXml();
            SetFormulas(
                dvt,
                firstArea,
                dvs.DataValidationForumla1 is { } formula1 ? FormulaTransformation.RestoreSpillOperator(formula1.InnerText) : null,
                dvs.DataValidationForumla2 is { } formula2 ? FormulaTransformation.RestoreSpillOperator(formula2.InnerText) : null);
        }

        ExtensionRules.Load(extensions, ws);
        foreach (var conditionalFormattingRule in extensions
                     .Descendants<X14.ConditionalFormattingRule>()
                     .Where(cf =>
                         cf.Type != null
                         && cf.Type.HasValue
                         && cf.Type.Value == ConditionalFormatValues.DataBar))
        {
            var xlConditionalFormat = ws.ConditionalFormats
                .Cast<XLConditionalFormat>()
                .SingleOrDefault(cf => String.Equals(cf.Id.WrapInBraces(), conditionalFormattingRule.Id, StringComparison.OrdinalIgnoreCase));
            if (xlConditionalFormat != null)
            {
                // The negative fill color is optional. Without it, a negative bar has the positive color.
                var negativeFillColor = conditionalFormattingRule.Descendants<X14.NegativeFillColor>().SingleOrDefault();
                if (negativeFillColor is not null)
                    xlConditionalFormat.Colors.Add(negativeFillColor.ToClosedXMLColor());

                // The schema default of the gradient attribute is true. Excel writes the attribute only for a solid fill.
                var dataBar = conditionalFormattingRule.Elements<X14.DataBar>().FirstOrDefault();
                xlConditionalFormat.Gradient = dataBar?.Gradient?.Value ?? true;
                if (dataBar is not null)
                    xlConditionalFormat.DataBarOptions = LoadDataBarOptions(dataBar);
            }
        }

        foreach (var slg in extensions
                     .Descendants<X14.SparklineGroups>()
                     .SelectMany(sparklineGroups => sparklineGroups.Descendants<X14.SparklineGroup>()))
        {
            var xlSparklineGroup = ws.SparklineGroupsInternal.Add();

            if (slg.Formula != null)
                xlSparklineGroup.DateRange = ws.Workbook.Range(slg.Formula.Text);

            var xlSparklineStyle = xlSparklineGroup.Style;
            if (slg.FirstMarkerColor != null) xlSparklineStyle.FirstMarkerColor = slg.FirstMarkerColor.ToClosedXMLColor();
            if (slg.LastMarkerColor != null) xlSparklineStyle.LastMarkerColor = slg.LastMarkerColor.ToClosedXMLColor();
            if (slg.HighMarkerColor != null) xlSparklineStyle.HighMarkerColor = slg.HighMarkerColor.ToClosedXMLColor();
            if (slg.LowMarkerColor != null) xlSparklineStyle.LowMarkerColor = slg.LowMarkerColor.ToClosedXMLColor();
            if (slg.SeriesColor != null) xlSparklineStyle.SeriesColor = slg.SeriesColor.ToClosedXMLColor();
            if (slg.NegativeColor != null) xlSparklineStyle.NegativeColor = slg.NegativeColor.ToClosedXMLColor();
            if (slg.MarkersColor != null) xlSparklineStyle.MarkersColor = slg.MarkersColor.ToClosedXMLColor();
            xlSparklineGroup.Style = xlSparklineStyle;

            if (slg.DisplayHidden != null) xlSparklineGroup.DisplayHidden = slg.DisplayHidden;
            if (slg.LineWeight != null) xlSparklineGroup.LineWeight = slg.LineWeight;
            if (slg.Type != null) xlSparklineGroup.Type = slg.Type.Value.ToClosedXml();
            if (slg.DisplayEmptyCellsAs != null) xlSparklineGroup.DisplayEmptyCellsAs = slg.DisplayEmptyCellsAs.Value.ToClosedXml();

            xlSparklineGroup.ShowMarkers = XLSparklineMarkers.None;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.Markers, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.Markers;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.High, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.HighPoint;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.Low, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.LowPoint;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.First, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.FirstPoint;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.Last, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.LastPoint;
            if (OpenXmlHelper.GetBooleanValueAsBool(slg.Negative, false)) xlSparklineGroup.ShowMarkers |= XLSparklineMarkers.NegativePoints;

            if (slg.AxisColor?.Rgb?.Value is { } axisColor) xlSparklineGroup.HorizontalAxis.Color = XLColor.FromHtml(axisColor);
            if (slg.DisplayXAxis != null) xlSparklineGroup.HorizontalAxis.IsVisible = slg.DisplayXAxis;
            if (slg.RightToLeft != null) xlSparklineGroup.HorizontalAxis.RightToLeft = slg.RightToLeft;

            if (slg.ManualMax != null) xlSparklineGroup.VerticalAxis.ManualMax = slg.ManualMax;
            if (slg.ManualMin != null) xlSparklineGroup.VerticalAxis.ManualMin = slg.ManualMin;
            if (slg.MinAxisType != null) xlSparklineGroup.VerticalAxis.MinAxisType = slg.MinAxisType.Value.ToClosedXml();
            if (slg.MaxAxisType != null) xlSparklineGroup.VerticalAxis.MaxAxisType = slg.MaxAxisType.Value.ToClosedXml();

            foreach (var sparkline in slg.Descendants<X14.Sparklines>().SelectMany(sparklines => sparklines.Descendants<X14.Sparkline>()))
            {
                // The sqlref must contain exactly one ref [MS-XLSX]. Excel ignores everything after the first one.
                var refText = (sparkline.ReferenceSequence?.Text ?? string.Empty).Trim().Split(' ')[0];
                var location = Point.Parse(refText);

                // Technically, there could be more than one sparkline per cell, so use Set instead of Add.
                xlSparklineGroup.SetSparkline(location, sparkline.Formula?.Text);
            }
        }
    }

    private static XLCFDataBarOptions LoadDataBarOptions(X14.DataBar dataBar)
    {
        var thresholdTypes = dataBar.Elements<X14.ConditionalFormattingValueObject>().Select(t => t.Type?.Value).ToList();

        // The defaults are the schema defaults of [MS-XLSX] CT_DataBar.
        return new XLCFDataBarOptions
        {
            MinLength = dataBar.MinLength?.Value ?? 10,
            MaxLength = dataBar.MaxLength?.Value ?? 90,
            Border = dataBar.Border?.Value ?? false,
            BorderColor = dataBar.GetFirstChild<X14.BorderColor>()?.ToClosedXMLColor(),
            NegativeBarColorSameAsPositive = dataBar.NegativeBarColorSameAsPositive?.Value ?? false,
            NegativeBarBorderColorSameAsPositive = dataBar.NegativeBarBorderColorSameAsPositive?.Value ?? true,
            NegativeBorderColor = dataBar.GetFirstChild<X14.NegativeBorderColor>()?.ToClosedXMLColor(),
            AutomaticMinimum = thresholdTypes.Contains(X14.ConditionalFormattingValueObjectTypeValues.AutoMin),
            AutomaticMaximum = thresholdTypes.Contains(X14.ConditionalFormattingValueObjectTypeValues.AutoMax),
            Direction = dataBar.Direction?.Value.ToClosedXml() ?? XLCFDataBarDirection.Context,
            AxisPosition = dataBar.AxisPosition?.Value.ToClosedXml() ?? XLCFDataBarAxisPosition.Automatic,
            AxisColor = dataBar.GetFirstChild<X14.BarAxisColor>()?.ToClosedXMLColor(),
        };
    }

    private static void ApplyStyle(IXLFormatContainer container, Int32 styleIndex, XLWorkbookStyles styles)
    {
        container.FormatValue = styles.CellFormats[styleIndex];
    }

    private static void ApplyStyle(XLColumns columns, Int32 styleIndex, XLWorkbookStyles styles)
    {
        // When loading columns we must propagate style to each column but not deeper. In other cases we do not propagate at all.
        foreach (XLColumn col in columns)
            ApplyStyle(col, styleIndex, styles);
    }
}
