using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.ContentManagers;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Extensions;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using Break = DocumentFormat.OpenXml.Spreadsheet.Break;
using Column = DocumentFormat.OpenXml.Spreadsheet.Column;
using Columns = DocumentFormat.OpenXml.Spreadsheet.Columns;
using Drawing = DocumentFormat.OpenXml.Spreadsheet.Drawing;
using Hyperlink = DocumentFormat.OpenXml.Spreadsheet.Hyperlink;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using System.Reflection;
using System.Xml;
using static ClosedXML.Excel.XLWorkbook;
using static ClosedXML.Excel.IO.OpenXmlConst;

namespace ClosedXML.Excel.IO
{
    internal class WorksheetPartWriter
    {
        internal static void GenerateWorksheetPartContent(
            bool partIsEmpty,
            WorksheetPart worksheetPart,
            XLWorksheet xlWorksheet,
            SaveOptions options,
            SaveContext context)
        {
            var worksheetDom = GetWorksheetDom(partIsEmpty, worksheetPart, xlWorksheet, options, context);
            DrawingReferenceWriter.UpdateControls(worksheetDom, worksheetPart, xlWorksheet, context);
            StreamToPart(worksheetDom, worksheetPart, xlWorksheet, context, options);
            var partUri = worksheetPart.Uri;
            context.SourceActions.Add(() => xlWorksheet.Workbook.DrawingReferences.SetApplied(partUri));
        }

        /// <summary>
        /// Get the rules of the extension list that the load does not read, sorted by the priority. The save keeps them.
        /// </summary>
        /// <param name="worksheet">The element with the extension list.</param>
        /// <param name="conditionalFormats">The rules of the sheet and of its pivot tables.</param>
        private static List<X14.ConditionalFormattingRule> GetExtensionRules(Worksheet worksheet, IEnumerable<XLConditionalFormat> conditionalFormats)
        {
            // An extension of a rule, for example of a data bar, has the id of the rule. It is not a rule of its own.
            var ids = conditionalFormats.Select(cf => cf.Id.WrapInBraces()).ToHashSet(StringComparer.OrdinalIgnoreCase);
            return worksheet.Elements<WorksheetExtensionList>()
                .SelectMany(list => list.Descendants<X14.ConditionalFormattingRule>())
                .Where(rule => rule.Priority is { HasValue: true } && !(rule.Id?.Value is { } id && ids.Contains(id)))
                .OrderBy(rule => rule.Priority!.Value)
                .ToList();
        }

        /// <summary>
        /// Get the areas of a rule of the extension list. If the text of the areas is not valid, the rule gets the full sheet.
        /// </summary>
        private static XLAreaList GetAreas(X14.ConditionalFormattingRule rule)
        {
            var areas = new List<Area>();
            var references = rule.Parent?.GetFirstChild<OfficeExcel.ReferenceSequence>()?.Text ?? string.Empty;
            foreach (var reference in references.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
            {
                if (!Area.TryParse(reference, out var area))
                    return new XLAreaList(Area.Full);

                areas.Add(area);
            }

            return new XLAreaList(areas);
        }

        /// <summary>
        /// Give the rules of a sheet the priorities 1, 2, 3 and so on. The rules keep their order.
        /// </summary>
        /// <param name="conditionalFormats">The rules for the file: the consolidated rules of the sheet and the rules of its pivot tables, sorted by the priority.</param>
        /// <param name="sheetFormats">The rules of the sheet. The file does not have each of them.</param>
        /// <param name="extensionRules">The rules from <see cref="GetExtensionRules"/>. They share the priorities with the other rules.</param>
        /// <param name="context">The method adds the priorities of the <paramref name="conditionalFormats"/> to it.</param>
        private static void SetUniquePriorities(List<XLConditionalFormat> conditionalFormats, XLConditionalFormats sheetFormats, List<X14.ConditionalFormattingRule> extensionRules, SaveContext context)
        {
            var priority = 0;
            var extensionIndex = 0;
            var oldPriorities = conditionalFormats.Select(cf => cf.Priority)
                .Concat(extensionRules.Select(rule => rule.Priority!.Value))
                .Order()
                .ToList();
            foreach (var conditionalFormat in conditionalFormats)
            {
                while (extensionIndex < extensionRules.Count && extensionRules[extensionIndex].Priority!.Value < conditionalFormat.Priority)
                    extensionRules[extensionIndex++].Priority = ++priority;

                context.ConditionalFormatPriorities.Add(conditionalFormat, ++priority);
            }

            while (extensionIndex < extensionRules.Count)
                extensionRules[extensionIndex++].Priority = ++priority;

            // A rule of the sheet gets the new priority of the first written rule with the same or a higher old priority. At
            // an equal priority, the rules of the sheet keep their order, and the other rules are after them.
            var newPriorities = new List<(XLConditionalFormat Format, int Priority)>();
            var oldIndex = 0;
            foreach (XLConditionalFormat sheetFormat in sheetFormats)
            {
                while (oldIndex < oldPriorities.Count && oldPriorities[oldIndex] < sheetFormat.Priority)
                    oldIndex++;

                newPriorities.Add((sheetFormat, oldIndex + 1));
            }

            // After a failed save, the source still has the old priorities of the extension list. The next save compares
            // them with the priorities of the formats.
            context.SourceActions.Add(() =>
            {
                conditionalFormats.ForEach(cf => cf.Priority = context.ConditionalFormatPriorities[cf]);
                newPriorities.ForEach(item => item.Format.Priority = item.Priority);
            });
        }

        /// <summary>
        /// Remove the extensions of the data bars that the user deleted. A rule of the extension list with a priority is
        /// not an extension of a different rule, so it stays.
        /// </summary>
        private static void RemoveExtensionsOfDeletedDataBars(Worksheet worksheet, List<XLConditionalFormat> conditionalFormats, XLWorksheetContentManager cm)
        {
            if (worksheet.Elements<WorksheetExtensionList>().FirstOrDefault() is not { } extensionList)
                return;

            var ids = conditionalFormats.Select(cf => cf.Id.WrapInBraces()).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var deletedRules = extensionList.Descendants<X14.ConditionalFormattingRule>()
                .Where(rule => rule.Type?.Value == ConditionalFormatValues.DataBar && rule.Priority is null && rule.Id?.Value is { } id && !ids.Contains(id))
                .ToList();
            foreach (var rule in deletedRules)
                RemoveExtensionRule(rule);

            if (deletedRules.Count == 0)
                return;

            foreach (var extension in extensionList.Elements<WorksheetExtension>().ToList())
            {
                if (extension.GetFirstChild<X14.ConditionalFormattings>() is { HasChildren: false })
                    extension.Remove();
            }

            if (!extensionList.HasChildren)
            {
                extensionList.Remove();
                cm.SetElement(XLWorksheetContents.WorksheetExtensionList, null);
            }
        }

        /// <summary>
        /// Remove a rule of the extension list. Other rules can have the same areas, so the parent element can also
        /// contain them. Remove the parent element only if it has no other rule.
        /// </summary>
        private static void RemoveExtensionRule(X14.ConditionalFormattingRule rule)
        {
            var parent = rule.Parent;
            rule.Remove();
            if (parent?.Elements<X14.ConditionalFormattingRule>().Any() is false)
                parent.Remove();
        }

        private static Worksheet GetWorksheetDom(
            bool partIsEmpty,
            WorksheetPart worksheetPart,
            XLWorksheet xlWorksheet,
            SaveOptions options,
            SaveContext context)
        {
            #region Worksheet

            var worksheet = partIsEmpty ? new Worksheet() : LoadWorksheetWithoutCells(worksheetPart);
            TableSlicerWriter.DeleteSlicerReferences(worksheet, worksheetPart, context);

            if (worksheet.NamespaceDeclarations.All(ns => ns.Value != RelationshipsNs))
                worksheet.AddNamespaceDeclaration("r", RelationshipsNs);

            // We store the x14ac:dyDescent attribute (if set by a xlRow) in a row element. It's an optional attribute and it
            // needs a declared namespace. To avoid writing namespace to each <x:row> element during streaming, write it to
            // every sheet part ahead of time. The namespace has to be marked as ignorable, because OpenXML SDK validator will
            // refuse to validate it because it's an optional extension (see ISO29500 part 3).
            if (worksheet.NamespaceDeclarations.All(ns => ns.Value != X14Ac2009SsNs))
            {
                worksheet.AddNamespaceDeclaration("x14ac", X14Ac2009SsNs);

                // Keep the other namespaces that the worksheet ignores.
                var ignorable = worksheet.MCAttributes?.Ignorable?.Value;
                worksheet.MCAttributes ??= new MarkupCompatibilityAttributes();
                worksheet.MCAttributes.Ignorable = String.IsNullOrWhiteSpace(ignorable) ? "x14ac" : ignorable + " x14ac";
            }

            #endregion Worksheet

            var cm = new XLWorksheetContentManager(worksheet);

            #region SheetProperties

            if (worksheet.SheetProperties == null)
                worksheet.SheetProperties = new SheetProperties();

            worksheet.SheetProperties.TabColor = xlWorksheet.TabColor.HasValue
                ? new TabColor().FromClosedXMLColor<TabColor>(xlWorksheet.TabColor)
                : null;

            cm.SetElement(XLWorksheetContents.SheetProperties, worksheet.SheetProperties);

            if (worksheet.SheetProperties.OutlineProperties == null)
                worksheet.SheetProperties.OutlineProperties = new OutlineProperties();

            worksheet.SheetProperties.OutlineProperties.SummaryBelow =
                (xlWorksheet.Outline.SummaryVLocation ==
                 XLOutlineSummaryVLocation.Bottom);
            worksheet.SheetProperties.OutlineProperties.SummaryRight =
                (xlWorksheet.Outline.SummaryHLocation ==
                 XLOutlineSummaryHLocation.Right);

            if (xlWorksheet.PageSetup.PagesTall > 0 || xlWorksheet.PageSetup.PagesWide > 0)
            {
                worksheet.SheetProperties.PageSetupProperties ??= new PageSetupProperties();
                worksheet.SheetProperties.PageSetupProperties.FitToPage = true;
            }
            else if (xlWorksheet.PageSetup.Scale > 0 && worksheet.SheetProperties.PageSetupProperties is { } pageSetupProperties)
            {
                pageSetupProperties.FitToPage = null;
                if (!pageSetupProperties.HasAttributes)
                    worksheet.SheetProperties.PageSetupProperties = null;
            }

            #endregion SheetProperties

            // Empty worksheets have dimension A1 (not A1:A1)
            var sheetDimensionReference = "A1";
            if (!xlWorksheet.Internals.CellsCollection.IsEmpty)
            {
                var maxColumn = xlWorksheet.Internals.CellsCollection.MaxColumnUsed;
                var maxRow = xlWorksheet.Internals.CellsCollection.MaxRowUsed;
                sheetDimensionReference = "A1:" + XLHelper.GetColumnLetterFromNumber(maxColumn) +
                                          maxRow.ToInvariantString();
            }

            #region SheetViews

            if (worksheet.SheetDimension == null)
                worksheet.SheetDimension = new SheetDimension { Reference = sheetDimensionReference };

            cm.SetElement(XLWorksheetContents.SheetDimension, worksheet.SheetDimension);

            if (worksheet.SheetViews == null)
                worksheet.SheetViews = new SheetViews();

            cm.SetElement(XLWorksheetContents.SheetViews, worksheet.SheetViews);

            var sheetView = (SheetView?)worksheet.SheetViews.FirstOrDefault();
            if (sheetView == null)
            {
                sheetView = new SheetView { WorkbookViewId = 0U };
                worksheet.SheetViews.AppendChild(sheetView);
            }

            var svcm = new XLSheetViewContentManager(sheetView);

            if (context.SelectedTabs.Contains(xlWorksheet.SheetId))
                sheetView.TabSelected = true;
            else
                sheetView.TabSelected = null;

            if (xlWorksheet.RightToLeft)
                sheetView.RightToLeft = true;
            else
                sheetView.RightToLeft = null;

            if (xlWorksheet.ShowFormulas)
                sheetView.ShowFormulas = true;
            else
                sheetView.ShowFormulas = null;

            if (xlWorksheet.ShowGridLines)
                sheetView.ShowGridLines = null;
            else
                sheetView.ShowGridLines = false;

            if (xlWorksheet.ShowOutlineSymbols)
                sheetView.ShowOutlineSymbols = null;
            else
                sheetView.ShowOutlineSymbols = false;

            if (xlWorksheet.ShowRowColHeaders)
                sheetView.ShowRowColHeaders = null;
            else
                sheetView.ShowRowColHeaders = false;

            if (xlWorksheet.ShowRuler)
                sheetView.ShowRuler = null;
            else
                sheetView.ShowRuler = false;

            if (xlWorksheet.ShowWhiteSpace)
                sheetView.ShowWhiteSpace = null;
            else
                sheetView.ShowWhiteSpace = false;

            if (xlWorksheet.ShowZeros)
                sheetView.ShowZeros = null;
            else
                sheetView.ShowZeros = false;

            if (xlWorksheet.RightToLeft)
                sheetView.RightToLeft = true;
            else
                sheetView.RightToLeft = null;

            if (xlWorksheet.SheetView.View == XLSheetViewOptions.Normal)
                sheetView.View = null;
            else
                sheetView.View = xlWorksheet.SheetView.View.ToOpenXml();

            var pane = sheetView.Elements<Pane>().FirstOrDefault();
            if (pane == null)
            {
                pane = new Pane();
                sheetView.InsertAt(pane, 0);
            }

            svcm.SetElement(XLSheetViewContents.Pane, pane);

            pane.State = PaneStateValues.FrozenSplit;
            int hSplit = xlWorksheet.SheetView.SplitColumn;
            int ySplit = xlWorksheet.SheetView.SplitRow;

            pane.HorizontalSplit = hSplit;
            pane.VerticalSplit = ySplit;

            // When panes are frozen, which part should move.
            PaneValues split;
            if (ySplit == 0 && hSplit == 0)
                split = PaneValues.TopLeft;
            else if (ySplit == 0 && hSplit != 0)
                split = PaneValues.TopRight;
            else if (ySplit != 0 && hSplit == 0)
                split = PaneValues.BottomLeft;
            else
                split = PaneValues.BottomRight;

            pane.ActivePane = split;

            pane.TopLeftCell = XLHelper.GetColumnLetterFromNumber(xlWorksheet.SheetView.SplitColumn + 1)
                               + (xlWorksheet.SheetView.SplitRow + 1);

            if (hSplit == 0 && ySplit == 0)
            {
                // We don't have a pane. Just a regular sheet.
                pane = null;
                sheetView.RemoveAllChildren<Pane>();
                svcm.SetElement(XLSheetViewContents.Pane, null);
            }

            // Do sheet view. Whether it's for a regular sheet or for the bottom-right pane
            if (!xlWorksheet.SheetView.TopLeftCellAddress.IsValid
                || xlWorksheet.SheetView.TopLeftCellAddress == new XLAddress(1, 1, fixedRow: false, fixedColumn: false))
                sheetView.TopLeftCell = null;
            else
                sheetView.TopLeftCell = xlWorksheet.SheetView.TopLeftCellAddress.ToString();

            if (xlWorksheet.SelectedRanges.Any() || xlWorksheet.ActiveCell is not null)
            {
                sheetView.RemoveAllChildren<Selection>();
                svcm.SetElement(XLSheetViewContents.Selection, null);

                var firstSelection = xlWorksheet.SelectedRanges.FirstOrDefault();

                Action<Selection> populateSelection = (Selection selection) =>
                {
                    if (xlWorksheet.ActiveCell is not null)
                        selection.ActiveCell = xlWorksheet.ActiveCell.Value.ToString();
                    else if (firstSelection != null)
                        selection.ActiveCell = firstSelection.RangeAddress.FirstAddress.ToStringRelative(false);

                    var seqRef = new List<String>();
                    if (selection.ActiveCell?.Value is { } activeCell)
                        seqRef.Add(activeCell);
                    seqRef.AddRange(xlWorksheet.SelectedRanges
                        .Select(range =>
                        {
                            if (range.RangeAddress.FirstAddress.Equals(range.RangeAddress.LastAddress))
                                return range.RangeAddress.FirstAddress.ToStringRelative(false);
                            else
                                return range.RangeAddress.ToStringRelative(false);
                        })
                    );

                    selection.SequenceOfReferences = new ListValue<StringValue> { InnerText = String.Join(" ", seqRef.Distinct().ToArray()) };

                    sheetView.InsertAfter(selection, svcm.GetPreviousElementFor(XLSheetViewContents.Selection));
                    svcm.SetElement(XLSheetViewContents.Selection, selection);
                };

                // If a pane exists, we need to set the active pane too
                // Yes, this might lead to 2 Selection elements!
                if (pane != null)
                {
                    populateSelection(new Selection()
                    {
                        Pane = pane.ActivePane
                    });
                }
                populateSelection(new Selection());
            }

            if (xlWorksheet.SheetView.ZoomScale == 100)
                sheetView.ZoomScale = null;
            else
                sheetView.ZoomScale = (UInt32)Math.Max(10, Math.Min(400, xlWorksheet.SheetView.ZoomScale));

            if (xlWorksheet.SheetView.ZoomScaleNormal == 100)
                sheetView.ZoomScaleNormal = null;
            else
                sheetView.ZoomScaleNormal = (UInt32)Math.Max(10, Math.Min(400, xlWorksheet.SheetView.ZoomScaleNormal));

            if (xlWorksheet.SheetView.ZoomScalePageLayoutView == 100)
                sheetView.ZoomScalePageLayoutView = null;
            else
                sheetView.ZoomScalePageLayoutView = (UInt32)Math.Max(10, Math.Min(400, xlWorksheet.SheetView.ZoomScalePageLayoutView));

            if (xlWorksheet.SheetView.ZoomScaleSheetLayoutView == 100)
                sheetView.ZoomScaleSheetLayoutView = null;
            else
                sheetView.ZoomScaleSheetLayoutView = (UInt32)Math.Max(10, Math.Min(400, xlWorksheet.SheetView.ZoomScaleSheetLayoutView));

            #endregion SheetViews

            var maxOutlineColumn = 0;
            if (xlWorksheet.ColumnCount() > 0)
                maxOutlineColumn = Math.Max(xlWorksheet.GetMaxColumnOutline(), xlWorksheet.Internals.ColumnsCollection.Tail?.OutlineLevel ?? 0);

            var maxOutlineRow = 0;
            if (xlWorksheet.RowCount() > 0)
                maxOutlineRow = xlWorksheet.GetMaxRowOutline();

            #region SheetFormatProperties

            if (worksheet.SheetFormatProperties == null)
                worksheet.SheetFormatProperties = new SheetFormatProperties();

            cm.SetElement(XLWorksheetContents.SheetFormatProperties,
                worksheet.SheetFormatProperties);

            worksheet.SheetFormatProperties.DefaultRowHeight = xlWorksheet.RowHeight.SaveRound();

            if (xlWorksheet.RowHeightChanged)
                worksheet.SheetFormatProperties.CustomHeight = true;
            else
                worksheet.SheetFormatProperties.CustomHeight = null;

            var worksheetColumnWidth = GetColumnWidth(xlWorksheet.ColumnWidth).SaveRound();
            if (xlWorksheet.ColumnWidthChanged)
                worksheet.SheetFormatProperties.DefaultColumnWidth = worksheetColumnWidth;
            else
                worksheet.SheetFormatProperties.DefaultColumnWidth = null;

            if (maxOutlineColumn > 0)
                worksheet.SheetFormatProperties.OutlineLevelColumn = (byte)maxOutlineColumn;
            else
                worksheet.SheetFormatProperties.OutlineLevelColumn = null;

            if (maxOutlineRow > 0)
                worksheet.SheetFormatProperties.OutlineLevelRow = (byte)maxOutlineRow;
            else
                worksheet.SheetFormatProperties.OutlineLevelRow = null;

            #endregion SheetFormatProperties

            #region Columns

            var worksheetStyleId = context.GetStyleId(xlWorksheet.FormatValue);
            var columnTail = xlWorksheet.Internals.ColumnsCollection.Tail;
            if (xlWorksheet.Internals.CellsCollection.IsEmpty &&
                xlWorksheet.Internals.ColumnsCollection.Count == 0
                && columnTail is null
                && worksheetStyleId == 0)
                worksheet.RemoveAllChildren<Columns>();
            else
            {
                if (!worksheet.Elements<Columns>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.Columns);
                    worksheet.InsertAfter(new Columns(), previousElement);
                }

                var columns = worksheet.Elements<Columns>().First();
                cm.SetElement(XLWorksheetContents.Columns, columns);

                var sheetColumnsByMin = columns.Elements<Column>().ToDictionary(MinOf, c => c);
                //Dictionary<UInt32, Column> sheetColumnsByMax = columns.Elements<Column>().ToDictionary(c => c.Max.Value, c => c);

                Int32 minInColumnsCollection;
                Int32 maxInColumnsCollection;
                if (xlWorksheet.Internals.ColumnsCollection.Count > 0)
                {
                    minInColumnsCollection = xlWorksheet.Internals.ColumnsCollection.Keys.Min();
                    maxInColumnsCollection = xlWorksheet.Internals.ColumnsCollection.Keys.Max();
                }
                else
                {
                    minInColumnsCollection = 1;
                    maxInColumnsCollection = 0;
                }

                if (minInColumnsCollection > 1)
                {
                    UInt32Value min = 1;
                    UInt32Value max = (UInt32)(minInColumnsCollection - 1);

                    for (var co = min; co <= max; co++)
                    {
                        var column = columnTail is not null && columnTail.Contains((Int32)co.Value)
                            ? CreateTailColumn(columnTail, co, co)
                            : new Column
                            {
                                Min = co,
                                Max = co,
                                Style = worksheetStyleId,
                                Width = worksheetColumnWidth,
                                CustomWidth = true
                            };

                        UpdateColumn(column, columns, sheetColumnsByMin); //, sheetColumnsByMax);
                    }
                }

                for (var co = minInColumnsCollection; co <= maxInColumnsCollection; co++)
                {
                    UInt32 styleId;
                    Double columnWidth;
                    var isHidden = false;
                    var collapsed = false;
                    var outlineLevel = 0;
                    if (xlWorksheet.Internals.ColumnsCollection.TryGetValue(co, out XLColumn? col))
                    {
                        styleId = col.FormatValue is null ? worksheetStyleId : context.GetStyleId(col.FormatValue);
                        columnWidth = GetColumnWidth(col.Width).SaveRound();
                        isHidden = col.IsHidden;
                        collapsed = col.Collapsed;
                        outlineLevel = col.OutlineLevel;
                    }
                    else if (columnTail is not null && columnTail.Contains(co))
                    {
                        UpdateColumn(CreateTailColumn(columnTail, (UInt32)co, (UInt32)co), columns, sheetColumnsByMin);
                        continue;
                    }
                    else
                    {
                        styleId = worksheetStyleId;
                        columnWidth = worksheetColumnWidth;
                    }

                    var column = new Column
                    {
                        Min = (UInt32)co,
                        Max = (UInt32)co,
                        Style = styleId,
                        Width = columnWidth,
                        CustomWidth = true
                    };

                    if (isHidden)
                        column.Hidden = true;
                    if (collapsed)
                        column.Collapsed = true;
                    if (outlineLevel > 0)
                        column.OutlineLevel = (byte)outlineLevel;

                    UpdateColumn(column, columns, sheetColumnsByMin); //, sheetColumnsByMax);
                }

                // The load creates a column object for each column of a span, except for a span that ends at
                // the last column. So the other spans after the last column object are from deleted columns.
                Column? lastSpan = null;
                foreach (var col in columns.Elements<Column>().Where(c => MinOf(c) > (UInt32)maxInColumnsCollection).ToList())
                {
                    columns.RemoveChild(col);
                    sheetColumnsByMin.Remove(MinOf(col));
                    if (MaxOf(col) == XLHelper.MaxColumnNumber)
                        lastSpan = col;
                }

                var firstUnusedColumn = (UInt32)maxInColumnsCollection + 1;
                var firstTailColumn = Math.Max(firstUnusedColumn, (UInt32)(columnTail?.FirstColumn ?? XLHelper.MaxColumnNumber + 1));
                if (firstUnusedColumn < firstTailColumn && (worksheetStyleId != 0 || (lastSpan is not null && columnTail is null)))
                {
                    var column = new Column
                    {
                        Min = firstUnusedColumn,
                        Max = firstTailColumn - 1,
                        Style = worksheetStyleId,
                        Width = worksheetColumnWidth,
                        CustomWidth = true
                    };

                    // If the sheet has a tail, the attributes of the last span belong to the tail.
                    if (columnTail is null)
                        CopyUnsupportedAttributes(lastSpan, column);

                    columns.AppendChild(column);
                    sheetColumnsByMin.Add(firstUnusedColumn, column);
                }

                if (columnTail is not null && firstTailColumn <= XLHelper.MaxColumnNumber)
                {
                    var column = CreateTailColumn(columnTail, firstTailColumn, XLHelper.MaxColumnNumber);
                    CopyUnsupportedAttributes(lastSpan, column);
                    columns.AppendChild(column);
                    sheetColumnsByMin.Add(firstTailColumn, column);
                }

                Column CreateTailColumn(XLColumnTail tail, UInt32 min, UInt32 max) => new()
                {
                    Min = min,
                    Max = max,
                    Style = tail.FormatValue is null ? worksheetStyleId : context.GetStyleId(tail.FormatValue),
                    Width = GetColumnWidth(tail.Width).SaveRound(),
                    CustomWidth = true,
                    Hidden = OpenXmlHelper.GetBooleanValue(tail.IsHidden, false),
                    Collapsed = OpenXmlHelper.GetBooleanValue(tail.Collapsed, false),
                    OutlineLevel = tail.OutlineLevel > 0 ? (byte)tail.OutlineLevel : null,
                };

                CollapseColumns(columns, sheetColumnsByMin);

                if (!columns.Any())
                {
                    worksheet.RemoveAllChildren<Columns>();
                    cm.SetElement(XLWorksheetContents.Columns, null);
                }
            }

            #endregion Columns

            #region SheetData

            if (!worksheet.Elements<SheetData>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.SheetData);
                worksheet.InsertAfter(new SheetData(), previousElement);
            }

            var sheetData = worksheet.Elements<SheetData>().First();
            cm.SetElement(XLWorksheetContents.SheetData, sheetData);

            // Sheet data is not updated in the Worksheet DOM here, because it is later being streamed directly to the file
            // without an intermediate DOM representation. This is done to save memory, which is especially problematic
            // for large sheets.

            #endregion SheetData

            #region SheetProtection

            if (xlWorksheet.Protection.IsProtected)
            {
                if (!worksheet.Elements<SheetProtection>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.SheetProtection);
                    worksheet.InsertAfter(new SheetProtection(), previousElement);
                }

                var sheetProtection = worksheet.Elements<SheetProtection>().First();
                cm.SetElement(XLWorksheetContents.SheetProtection, sheetProtection);

                var protection = xlWorksheet.Protection;
                sheetProtection.Sheet = OpenXmlHelper.GetBooleanValue(protection.IsProtected, false);

                sheetProtection.Password = null;
                sheetProtection.AlgorithmName = null;
                sheetProtection.HashValue = null;
                sheetProtection.SpinCount = null;
                sheetProtection.SaltValue = null;

                if (protection.Algorithm == XLProtectionAlgorithm.Algorithm.SimpleHash)
                {
                    if (!String.IsNullOrWhiteSpace(protection.PasswordHash))
                        sheetProtection.Password = protection.PasswordHash;
                }
                else
                {
                    sheetProtection.AlgorithmName = DescribedEnumParser<XLProtectionAlgorithm.Algorithm>.ToDescription(protection.Algorithm);
                    sheetProtection.HashValue = protection.PasswordHash;
                    sheetProtection.SpinCount = protection.SpinCount;
                    sheetProtection.SaltValue = protection.Base64EncodedSalt;
                }

                // default value of "1"
                sheetProtection.FormatCells = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.FormatCells), true);
                sheetProtection.FormatColumns = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.FormatColumns), true);
                sheetProtection.FormatRows = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.FormatRows), true);
                sheetProtection.InsertColumns = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.InsertColumns), true);
                sheetProtection.InsertRows = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.InsertRows), true);
                sheetProtection.InsertHyperlinks = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.InsertHyperlinks), true);
                sheetProtection.DeleteColumns = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.DeleteColumns), true);
                sheetProtection.DeleteRows = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.DeleteRows), true);
                sheetProtection.Sort = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.Sort), true);
                sheetProtection.AutoFilter = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.AutoFilter), true);
                sheetProtection.PivotTables = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.PivotTables), true);
                sheetProtection.Scenarios = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.EditScenarios), true);

                // default value of "0"
                sheetProtection.Objects = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.EditObjects), false);
                sheetProtection.SelectLockedCells = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.SelectLockedCells), false);
                sheetProtection.SelectUnlockedCells = OpenXmlHelper.GetBooleanValue(!protection.AllowedElements.HasFlag(XLSheetProtectionElements.SelectUnlockedCells), false);
            }
            else
            {
                worksheet.RemoveAllChildren<SheetProtection>();
                cm.SetElement(XLWorksheetContents.SheetProtection, null);
            }

            #endregion SheetProtection

            #region AutoFilter

            worksheet.RemoveAllChildren<AutoFilter>();
            if (xlWorksheet.AutoFilter.IsEnabled)
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.AutoFilter);
                worksheet.InsertAfter(new AutoFilter(), previousElement);

                var autoFilter = worksheet.Elements<AutoFilter>().First();
                cm.SetElement(XLWorksheetContents.AutoFilter, autoFilter);

                PopulateAutoFilter(xlWorksheet.AutoFilter, autoFilter, context);
            }
            else
            {
                cm.SetElement(XLWorksheetContents.AutoFilter, null);
            }

            #endregion AutoFilter

            #region SortState

            worksheet.RemoveAllChildren<SortState>();
            var sheetSortState = xlWorksheet.SortState?.ToElement(context);
            if (sheetSortState is not null)
                worksheet.InsertAfter(sheetSortState, cm.GetPreviousElementFor(XLWorksheetContents.SortState));

            cm.SetElement(XLWorksheetContents.SortState, sheetSortState);

            #endregion SortState

            #region MergeCells

            if (xlWorksheet.Internals.MergedRanges.Count > 0)
            {
                if (!worksheet.Elements<MergeCells>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.MergeCells);
                    worksheet.InsertAfter(new MergeCells(), previousElement);
                }

                var mergeCells = worksheet.Elements<MergeCells>().First();
                cm.SetElement(XLWorksheetContents.MergeCells, mergeCells);
                mergeCells.RemoveAllChildren<MergeCell>();

                Span<char> reference = stackalloc char[XLRangeAddress.MaxTextLength];
                foreach (var mergedRange in xlWorksheet.Internals.MergedRanges)
                {
                    var length = mergedRange.RangeAddress.FormatCells(reference);
                    mergeCells.AppendChild(new MergeCell { Reference = reference[..length].ToString() });
                }

                mergeCells.Count = (UInt32)mergeCells.Count();
            }
            else
            {
                worksheet.RemoveAllChildren<MergeCells>();
                cm.SetElement(XLWorksheetContents.MergeCells, null);
            }

            #endregion MergeCells

            #region Conditional Formatting

            var xlSheetPivotCfs = xlWorksheet.PivotTables
                .SelectMany<XLPivotTable, XLConditionalFormat>(pt => pt.ConditionalFormats.Select(cf => cf.Format))
                .ToHashSet();

            // Elements in sheet.ConditionalFormats were sorted according to priority during load.
            // A new one has the priority 0, and one that the user adds again or adds from another
            // sheet has its old priority. The order of the collection is the correct order, so an
            // element goes after the element before it. The sort is stable, so the same priority
            // keeps the order.
            var lastPriority = 0;
            foreach (XLConditionalFormat sheetCf in xlWorksheet.ConditionalFormats)
            {
                if (sheetCf.Priority < lastPriority)
                    sheetCf.Priority = lastPriority;

                lastPriority = sheetCf.Priority;
            }

            var extensionRules = GetExtensionRules(worksheet, xlWorksheet.ConditionalFormats.Concat<XLConditionalFormat>(xlSheetPivotCfs));
            var sheetFormats = xlWorksheet.ConditionalFormats;
            if (options.ConsolidateConditionalFormatRanges)
            {
                var otherRules = xlSheetPivotCfs.Select(cf => (cf.Priority, cf.Areas))
                    .Concat(extensionRules.Select(rule => (Priority: rule.Priority!.Value, Areas: GetAreas(rule))))
                    .OrderBy(rule => rule.Priority)
                    .ToList();
                sheetFormats = sheetFormats.GetConsolidated(otherRules);
            }

            // Pivot CFs are also interleaved with sheet CF. To deal with this situation, set
            // correct unique priority (also required for pivot CF).
            var xlConditionalFormats = sheetFormats.Cast<XLConditionalFormat>()
                .Concat(xlSheetPivotCfs)
                .OrderBy(x => x.Priority)
                .ToList();
            SetUniquePriorities(xlConditionalFormats, xlWorksheet.ConditionalFormats, extensionRules, context);
            foreach (var extensionRule in extensionRules)
            {
                if (extensionRule.Id?.Value is { } ruleId)
                    context.ExtensionRulePriorities[(xlWorksheet, ruleId.ToUpperInvariant())] = extensionRule.Priority!.Value;
            }

            RemoveExtensionsOfDeletedDataBars(worksheet, xlConditionalFormats, cm);

            if (!xlConditionalFormats.Any())
            {
                worksheet.RemoveAllChildren<ConditionalFormatting>();
                cm.SetElement(XLWorksheetContents.ConditionalFormatting, null);
            }
            else
            {
                worksheet.RemoveAllChildren<ConditionalFormatting>();
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.ConditionalFormatting);

                foreach (var cfGroup in xlConditionalFormats
                    .GroupBy(
                        c => new
                        {
                            SeqRefs = GetSequenceOfReferences(xlWorksheet, c.Areas, relative: true),
                            IsPivot = xlSheetPivotCfs.Contains(c),
                        },
                        c => c,
                        (key, g) => new { key.SeqRefs, key.IsPivot, CfList = g.ToList() }
                    )
                    )
                {
                    var conditionalFormatting = new ConditionalFormatting
                    {
                        SequenceOfReferences =
                            new ListValue<StringValue> { InnerText = cfGroup.SeqRefs },
                        Pivot = cfGroup.IsPivot ? true : null,
                    };
                    foreach (var cf in cfGroup.CfList)
                    {
                        var xlCf = XLCFConverters.Convert(cf, context.ConditionalFormatPriorities[cf], context);

                        // A formula of a rule is an ST_Formula. It is an ST_Xstring, so encode special characters.
                        foreach (var formula in xlCf.Elements<Formula>())
                            formula.Text = XmlEncoder.EncodeString(formula.Text);

                        // The file format defines the text of a rule as ST_Xstring.
                        if (xlCf.Text?.Value is { } ruleText)
                            xlCf.Text = XmlEncoder.EncodeString(ruleText);

                        conditionalFormatting.Append(xlCf);
                    }
                    worksheet.InsertAfter(conditionalFormatting, previousElement);
                    previousElement = conditionalFormatting;
                    cm.SetElement(XLWorksheetContents.ConditionalFormatting, conditionalFormatting);
                }
            }

            var exlst = sheetFormats.Where<XLConditionalFormat>(c => c.ConditionalFormatType == XLConditionalFormatType.DataBar).ToArray();
            if (exlst.Any())
            {
                if (!worksheet.Elements<WorksheetExtensionList>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
                    worksheet.InsertAfter<WorksheetExtensionList>(new WorksheetExtensionList(), previousElement);
                }

                WorksheetExtensionList worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().First();
                cm.SetElement(XLWorksheetContents.WorksheetExtensionList, worksheetExtensionList);

                var conditionalFormattings = worksheetExtensionList.Descendants<DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattings>().SingleOrDefault();
                if (conditionalFormattings == null || !conditionalFormattings.Any())
                {
                    WorksheetExtension worksheetExtension1 = new WorksheetExtension { Uri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}" };
                    worksheetExtension1.AddNamespaceDeclaration("x14", X14Main2009SsNs);
                    worksheetExtensionList.Append(worksheetExtension1);

                    conditionalFormattings = new DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattings();
                    worksheetExtension1.Append(conditionalFormattings);
                }

                foreach (var cfGroup in exlst
                    .GroupBy(
                        c => GetSequenceOfReferences(xlWorksheet, c.Areas, relative: true),
                        c => c,
                        (key, g) => new { RangeId = key, CfList = g.ToList<IXLConditionalFormat>() }
                        )
                    )
                {
                    foreach (var xlConditionalFormat in cfGroup.CfList.Cast<XLConditionalFormat>())
                    {
                        var conditionalFormattingRule = conditionalFormattings.Descendants<DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattingRule>()
                                .SingleOrDefault(r => String.Equals(r.Id?.Value, xlConditionalFormat.Id.WrapInBraces(), StringComparison.OrdinalIgnoreCase));
                        if (conditionalFormattingRule != null)
                            RemoveExtensionRule(conditionalFormattingRule);

                        var conditionalFormatting = new DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormatting();
                        conditionalFormatting.AddNamespaceDeclaration("xm", XmMain2006);
                        conditionalFormatting.Append(XLCFConvertersExtension.Convert(xlConditionalFormat, context));
                        var referenceSequence = new DocumentFormat.OpenXml.Office.Excel.ReferenceSequence { Text = cfGroup.RangeId };
                        conditionalFormatting.Append(referenceSequence);

                        conditionalFormattings.Append(conditionalFormatting);
                    }
                }
            }

            #endregion Conditional Formatting

            #region Sparklines

            const string sparklineGroupsExtensionUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

            if (!xlWorksheet.SparklineGroups.Any())
            {
                var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
                var worksheetExtension = worksheetExtensionList?.Elements<WorksheetExtension>()
                    .FirstOrDefault(ext => string.Equals(ext.Uri, sparklineGroupsExtensionUri, StringComparison.InvariantCultureIgnoreCase));

                worksheetExtension?.RemoveAllChildren<X14.SparklineGroups>();

                if (worksheetExtensionList != null)
                {
                    if (worksheetExtension != null && !worksheetExtension.HasChildren)
                    {
                        worksheetExtensionList.RemoveChild(worksheetExtension);
                    }

                    if (!worksheetExtensionList.HasChildren)
                    {
                        worksheet.RemoveChild(worksheetExtensionList);
                        cm.SetElement(XLWorksheetContents.WorksheetExtensionList, null);
                    }
                }
            }
            else
            {
                if (!worksheet.Elements<WorksheetExtensionList>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
                    worksheet.InsertAfter(new WorksheetExtensionList(), previousElement);
                }

                var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().First();
                cm.SetElement(XLWorksheetContents.WorksheetExtensionList, worksheetExtensionList);

                var sparklineGroups = worksheetExtensionList.Descendants<X14.SparklineGroups>().SingleOrDefault();

                if (sparklineGroups == null || !sparklineGroups.Any())
                {
                    var worksheetExtension1 = new WorksheetExtension() { Uri = sparklineGroupsExtensionUri };
                    worksheetExtension1.AddNamespaceDeclaration("x14", X14Main2009SsNs);
                    worksheetExtensionList.Append(worksheetExtension1);

                    sparklineGroups = new X14.SparklineGroups();
                    sparklineGroups.AddNamespaceDeclaration("xm", XmMain2006);
                    worksheetExtension1.Append(sparklineGroups);
                }
                else
                {
                    sparklineGroups.RemoveAllChildren();
                }

                foreach (var xlSparklineGroup in xlWorksheet.SparklineGroupsInternal)
                {
                    // Do not create an empty Sparkline group
                    if (!xlSparklineGroup.Sparklines.Any())
                        continue;

                    var sparklineGroup = new X14.SparklineGroup();
                    sparklineGroup.SetAttribute(new OpenXmlAttribute("xr2", "uid", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2", "{A98FF5F8-AE60-43B5-8001-AD89004F45D3}"));

                    sparklineGroup.FirstMarkerColor = new X14.FirstMarkerColor().FromClosedXMLColor<X14.FirstMarkerColor>(xlSparklineGroup.Style.FirstMarkerColor);
                    sparklineGroup.LastMarkerColor = new X14.LastMarkerColor().FromClosedXMLColor<X14.LastMarkerColor>(xlSparklineGroup.Style.LastMarkerColor);
                    sparklineGroup.HighMarkerColor = new X14.HighMarkerColor().FromClosedXMLColor<X14.HighMarkerColor>(xlSparklineGroup.Style.HighMarkerColor);
                    sparklineGroup.LowMarkerColor = new X14.LowMarkerColor().FromClosedXMLColor<X14.LowMarkerColor>(xlSparklineGroup.Style.LowMarkerColor);
                    sparklineGroup.SeriesColor = new X14.SeriesColor().FromClosedXMLColor<X14.SeriesColor>(xlSparklineGroup.Style.SeriesColor);
                    sparklineGroup.NegativeColor = new X14.NegativeColor().FromClosedXMLColor<X14.NegativeColor>(xlSparklineGroup.Style.NegativeColor);
                    sparklineGroup.MarkersColor = new X14.MarkersColor().FromClosedXMLColor<X14.MarkersColor>(xlSparklineGroup.Style.MarkersColor);

                    sparklineGroup.High = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.HighPoint);
                    sparklineGroup.Low = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.LowPoint);
                    sparklineGroup.First = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.FirstPoint);
                    sparklineGroup.Last = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.LastPoint);
                    sparklineGroup.Negative = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.NegativePoints);
                    sparklineGroup.Markers = xlSparklineGroup.ShowMarkers.HasFlag(XLSparklineMarkers.Markers);

                    sparklineGroup.DisplayHidden = xlSparklineGroup.DisplayHidden;
                    sparklineGroup.LineWeight = xlSparklineGroup.LineWeight;
                    sparklineGroup.Type = xlSparklineGroup.Type.ToOpenXml();
                    sparklineGroup.DisplayEmptyCellsAs = xlSparklineGroup.DisplayEmptyCellsAs.ToOpenXml();

                    sparklineGroup.AxisColor = new X14.AxisColor() { Rgb = xlSparklineGroup.HorizontalAxis.Color.Color.ToHex() };
                    sparklineGroup.DisplayXAxis = xlSparklineGroup.HorizontalAxis.IsVisible;
                    sparklineGroup.RightToLeft = xlSparklineGroup.HorizontalAxis.RightToLeft;
                    sparklineGroup.DateAxis = xlSparklineGroup.HorizontalAxis.DateAxis;
                    if (xlSparklineGroup.DateRange is { } dateRange)
                        sparklineGroup.Formula = new OfficeExcel.Formula(
                            dateRange.RangeAddress.ToString(XLReferenceStyle.A1, true));

                    sparklineGroup.MinAxisType = xlSparklineGroup.VerticalAxis.MinAxisType.ToOpenXml();
                    if (xlSparklineGroup.VerticalAxis.MinAxisType == XLSparklineAxisMinMax.Custom)
                        sparklineGroup.ManualMin = xlSparklineGroup.VerticalAxis.ManualMin;

                    sparklineGroup.MaxAxisType = xlSparklineGroup.VerticalAxis.MaxAxisType.ToOpenXml();
                    if (xlSparklineGroup.VerticalAxis.MaxAxisType == XLSparklineAxisMinMax.Custom)
                        sparklineGroup.ManualMax = xlSparklineGroup.VerticalAxis.ManualMax;

                    var sparklines = new X14.Sparklines(xlSparklineGroup.Sparklines
                        .Select(xlSparkline => new X14.Sparkline
                        {
                            // After a delete of the sheet with the source data, Excel writes a sparkline without a formula.
                            Formula = xlSparkline.SourceDataFormula is { } sourceData ? new OfficeExcel.Formula(sourceData) : null,
                            ReferenceSequence = new OfficeExcel.ReferenceSequence(xlSparkline.Location.ToString())
                        })
                        );

                    sparklineGroup.Append(sparklines);
                    sparklineGroups.Append(sparklineGroup);
                }

                // if all Sparkline groups had no Sparklines, remove the entire SparklineGroup element
                if (sparklineGroups.ChildElements.Count == 0)
                {
                    sparklineGroups.Remove();
                }
            }

            #endregion Sparklines

            #region DataValidations

            // Saving of data validations happens in 2 phases because depending on the data validation
            // content, it gets saved into 1 of 2 possible locations in the XML structure.
            // First phase, save all the data validations that aren't references to other sheets into
            // the standard data validations section.
            var dataValidationsStandard = new List<(XLDataValidation DataValidation, string MinValue, string MaxValue)>();
            var dataValidationsExtension = new List<(XLDataValidation DataValidation, string MinValue, string MaxValue)>();
            var sheetValidations = options.ConsolidateDataValidationRanges
                ? xlWorksheet.DataValidations.GetConsolidated()
                : xlWorksheet.DataValidations;
            foreach (var dv in sheetValidations)
            {
                // The user can remove all areas of a data validation, but a rule in the file must have one.
                if (dv.Areas.Count == 0)
                    continue;

                var (minReferencesAnotherSheet, minValue) = UsesExternalSheet(xlWorksheet, dv.MinValue);
                var (maxReferencesAnotherSheet, maxValue) = UsesExternalSheet(xlWorksheet, dv.MaxValue);

                static (bool, string) UsesExternalSheet(XLWorksheet sheet, string value)
                {
                    if (!XLHelper.IsValidRangeAddress(value))
                        return (false, value);

                    var separatorIndex = value.LastIndexOf('!');
                    var hasSheet = separatorIndex >= 0;
                    if (!hasSheet)
                        return (false, value);

                    var sheetName = value[..separatorIndex].UnescapeSheetName();
                    if (XLHelper.SheetComparer.Equals(sheet.Name, sheetName))
                    {
                        // The spec wants us to include references to ranges on the same worksheet without the sheet name
                        return (false, value.Substring(separatorIndex + 1));
                    }

                    return (true, value);
                }

                if (minReferencesAnotherSheet || maxReferencesAnotherSheet)
                {
                    // We're dealing with a data validation that references another sheet so has to be saved to extensions
                    dataValidationsExtension.Add((dv, minValue, maxValue));
                }
                else
                {
                    // We're dealing with a standard data validation
                    dataValidationsStandard.Add((dv, minValue, maxValue));
                }
            }

            static string GetDataValidationText(string value)
            {
                return XmlEncoder.EncodeString(FormulaTransformation.ReplaceDynamicArrayOperators(value));
            }

            // Save validations that don't use another sheet. It must have at least 1 child, XML doesn't allow 0.
            if (!dataValidationsStandard.Any(d => d.DataValidation.IsDirty()))
            {
                worksheet.RemoveAllChildren<DataValidations>();
                cm.SetElement(XLWorksheetContents.DataValidations, null);
            }
            else
            {
                if (!worksheet.Elements<DataValidations>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.DataValidations);
                    worksheet.InsertAfter(new DataValidations(), previousElement);
                }

                var dataValidations = worksheet.Elements<DataValidations>().First();
                cm.SetElement(XLWorksheetContents.DataValidations, dataValidations);
                dataValidations.RemoveAllChildren<DataValidation>();

                foreach (var (dv, minValue, maxValue) in dataValidationsStandard)
                {
                    var sequence = GetSequenceOfReferences(xlWorksheet, dv.Areas, relative: false);
                    var dataValidation = new DataValidation
                    {
                        AllowBlank = dv.IgnoreBlanks,
                        Formula1 = new Formula1(GetDataValidationText(minValue)),
                        Formula2 = new Formula2(GetDataValidationText(maxValue)),
                        Type = dv.AllowedValues.ToOpenXml(),
                        ShowErrorMessage = dv.ShowErrorMessage,
                        Prompt = XmlEncoder.EncodeString(dv.InputMessage),
                        PromptTitle = XmlEncoder.EncodeString(dv.InputTitle),
                        ErrorTitle = XmlEncoder.EncodeString(dv.ErrorTitle),
                        Error = XmlEncoder.EncodeString(dv.ErrorMessage),
                        ShowDropDown = !dv.InCellDropdown,
                        ShowInputMessage = dv.ShowInputMessage,
                        ErrorStyle = dv.ErrorStyle.ToOpenXml(),
                        Operator = dv.Operator.ToOpenXml(),
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = sequence }
                    };

                    dataValidations.AppendChild(dataValidation);
                }
                dataValidations.Count = (UInt32)dataValidationsStandard.Count;
            }

            // Second phase, save all the data validations that reference other sheets into the worksheet extensions.
            const string dataValidationsExtensionUri = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
            if (dataValidationsExtension.Count == 0)
            {
                var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().FirstOrDefault();
                var worksheetExtension = worksheetExtensionList?.Elements<WorksheetExtension>()
                    .FirstOrDefault(ext => string.Equals(ext.Uri, dataValidationsExtensionUri, StringComparison.OrdinalIgnoreCase));

                worksheetExtension?.RemoveAllChildren<X14.DataValidations>();

                if (worksheetExtensionList != null)
                {
                    if (worksheetExtension != null && !worksheetExtension.HasChildren)
                    {
                        worksheetExtensionList.RemoveChild(worksheetExtension);
                    }

                    if (!worksheetExtensionList.HasChildren)
                    {
                        worksheet.RemoveChild(worksheetExtensionList);
                        cm.SetElement(XLWorksheetContents.WorksheetExtensionList, null);
                    }
                }
            }
            else
            {
                if (!worksheet.Elements<WorksheetExtensionList>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.WorksheetExtensionList);
                    worksheet.InsertAfter(new WorksheetExtensionList(), previousElement);
                }

                var worksheetExtensionList = worksheet.Elements<WorksheetExtensionList>().First();
                cm.SetElement(XLWorksheetContents.WorksheetExtensionList, worksheetExtensionList);

                var extensionDataValidations = worksheetExtensionList.Descendants<X14.DataValidations>().SingleOrDefault();

                if (extensionDataValidations == null || !extensionDataValidations.Any())
                {
                    var worksheetExtension = new WorksheetExtension() { Uri = dataValidationsExtensionUri };
                    worksheetExtension.AddNamespaceDeclaration("x14", X14Main2009SsNs);
                    worksheetExtensionList.Append(worksheetExtension);

                    extensionDataValidations = new X14.DataValidations();
                    extensionDataValidations.AddNamespaceDeclaration("xm", XmMain2006);
                    worksheetExtension.Append(extensionDataValidations);
                }
                else
                {
                    extensionDataValidations.RemoveAllChildren();
                }

                foreach (var (dv, minValue, maxValue) in dataValidationsExtension)
                {
                    var sequence = GetSequenceOfReferences(xlWorksheet, dv.Areas, relative: false);
                    var dataValidation = new X14.DataValidation
                    {
                        AllowBlank = dv.IgnoreBlanks,
                        DataValidationForumla1 = !string.IsNullOrWhiteSpace(minValue) ? new X14.DataValidationForumla1(new OfficeExcel.Formula(FormulaTransformation.ReplaceDynamicArrayOperators(minValue))) : null,
                        DataValidationForumla2 = !string.IsNullOrWhiteSpace(maxValue) ? new X14.DataValidationForumla2(new OfficeExcel.Formula(FormulaTransformation.ReplaceDynamicArrayOperators(maxValue))) : null,
                        Type = dv.AllowedValues.ToOpenXml(),
                        ShowErrorMessage = dv.ShowErrorMessage,
                        Prompt = XmlEncoder.EncodeString(dv.InputMessage),
                        PromptTitle = XmlEncoder.EncodeString(dv.InputTitle),
                        ErrorTitle = XmlEncoder.EncodeString(dv.ErrorTitle),
                        Error = XmlEncoder.EncodeString(dv.ErrorMessage),
                        ShowDropDown = !dv.InCellDropdown,
                        ShowInputMessage = dv.ShowInputMessage,
                        ErrorStyle = dv.ErrorStyle.ToOpenXml(),
                        Operator = dv.Operator.ToOpenXml(),
                        ReferenceSequence = new OfficeExcel.ReferenceSequence() { Text = sequence }
                    };
                    extensionDataValidations.AppendChild(dataValidation);
                }
                extensionDataValidations.Count = (UInt32)dataValidationsExtension.Count;
            }

            #endregion DataValidations

            #region Hyperlinks

            var relToRemove = worksheetPart.HyperlinkRelationships.ToList();
            relToRemove.ForEach(worksheetPart.DeleteReferenceRelationship);
            if (!xlWorksheet.Hyperlinks.Any())
            {
                worksheet.RemoveAllChildren<Hyperlinks>();
                cm.SetElement(XLWorksheetContents.Hyperlinks, null);
            }
            else
            {
                if (!worksheet.Elements<Hyperlinks>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.Hyperlinks);
                    worksheet.InsertAfter(new Hyperlinks(), previousElement);
                }

                var hyperlinks = worksheet.Elements<Hyperlinks>().First();
                cm.SetElement(XLWorksheetContents.Hyperlinks, hyperlinks);
                hyperlinks.RemoveAllChildren<Hyperlink>();
                foreach (var hl in xlWorksheet.Hyperlinks)
                {
                    Hyperlink hyperlink;
                    var hyperlinkCell = hl.Cell ?? throw new InvalidOperationException("The hyperlink has no cell.");
                    if (hl.IsExternal)
                    {
                        var externalAddress = hl.ExternalAddress ?? throw new InvalidOperationException("The external hyperlink has no address.");
                        var rId = context.RelIdGenerator.GetNext(XLWorkbook.RelType.Workbook);
                        hyperlink = new Hyperlink { Reference = hyperlinkCell.Address.ToString(), Id = rId };
                        if (hl.ExternalLocation is not null)
                            hyperlink.Location = hl.ExternalLocation;

                        worksheetPart.AddHyperlinkRelationship(externalAddress, true, rId);
                    }
                    else
                    {
                        hyperlink = new Hyperlink
                        {
                            Reference = hyperlinkCell.Address.ToString(),
                            Location = hl.InternalAddress,
                            Display = hyperlinkCell.GetFormattedString()
                        };
                    }
                    if (!String.IsNullOrWhiteSpace(hl.Tooltip))
                        hyperlink.Tooltip = hl.Tooltip;
                    hyperlinks.AppendChild(hyperlink);
                }
            }

            #endregion Hyperlinks

            #region PrintOptions

            if (!worksheet.Elements<PrintOptions>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.PrintOptions);
                worksheet.InsertAfter(new PrintOptions(), previousElement);
            }

            var printOptions = worksheet.Elements<PrintOptions>().First();
            cm.SetElement(XLWorksheetContents.PrintOptions, printOptions);

            printOptions.HorizontalCentered = xlWorksheet.PageSetup.CenterHorizontally;
            printOptions.VerticalCentered = xlWorksheet.PageSetup.CenterVertically;
            printOptions.Headings = xlWorksheet.PageSetup.ShowRowAndColumnHeadings;
            printOptions.GridLines = xlWorksheet.PageSetup.ShowGridlines;

            #endregion PrintOptions

            #region PageMargins

            if (!worksheet.Elements<PageMargins>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.PageMargins);
                worksheet.InsertAfter(new PageMargins(), previousElement);
            }

            var pageMargins = worksheet.Elements<PageMargins>().First();
            cm.SetElement(XLWorksheetContents.PageMargins, pageMargins);
            pageMargins.Left = xlWorksheet.PageSetup.Margins.Left;
            pageMargins.Right = xlWorksheet.PageSetup.Margins.Right;
            pageMargins.Top = xlWorksheet.PageSetup.Margins.Top;
            pageMargins.Bottom = xlWorksheet.PageSetup.Margins.Bottom;
            pageMargins.Header = xlWorksheet.PageSetup.Margins.Header;
            pageMargins.Footer = xlWorksheet.PageSetup.Margins.Footer;

            #endregion PageMargins

            #region PageSetup

            if (!worksheet.Elements<PageSetup>().Any())
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.PageSetup);
                worksheet.InsertAfter(new PageSetup(), previousElement);
            }

            var pageSetup = worksheet.Elements<PageSetup>().First();
            cm.SetElement(XLWorksheetContents.PageSetup, pageSetup);

            pageSetup.Orientation = xlWorksheet.PageSetup.PageOrientation.ToOpenXml();
            pageSetup.PaperSize = (UInt32)xlWorksheet.PageSetup.PaperSize;
            pageSetup.BlackAndWhite = xlWorksheet.PageSetup.BlackAndWhite;
            pageSetup.Draft = xlWorksheet.PageSetup.DraftQuality;
            pageSetup.PageOrder = xlWorksheet.PageSetup.PageOrder.ToOpenXml();
            pageSetup.CellComments = xlWorksheet.PageSetup.ShowComments.ToOpenXml();
            pageSetup.Errors = xlWorksheet.PageSetup.PrintErrorValue.ToOpenXml();

            if (xlWorksheet.PageSetup.FirstPageNumber.HasValue)
            {
                // Negative first page numbers are written as uint, e.g. -1 is 4294967295.
                pageSetup.FirstPageNumber = UInt32Value.FromUInt32((uint)xlWorksheet.PageSetup.FirstPageNumber.Value);
                pageSetup.UseFirstPageNumber = true;
            }
            else
            {
                pageSetup.FirstPageNumber = null;
                pageSetup.UseFirstPageNumber = null;
            }

            if (xlWorksheet.PageSetup.HorizontalDpi > 0)
                pageSetup.HorizontalDpi = (UInt32)xlWorksheet.PageSetup.HorizontalDpi;
            else
                pageSetup.HorizontalDpi = null;

            if (xlWorksheet.PageSetup.VerticalDpi > 0)
                pageSetup.VerticalDpi = (UInt32)xlWorksheet.PageSetup.VerticalDpi;
            else
                pageSetup.VerticalDpi = null;

            if (xlWorksheet.PageSetup.Scale > 0)
            {
                pageSetup.Scale = (UInt32)xlWorksheet.PageSetup.Scale;
                pageSetup.FitToWidth = null;
                pageSetup.FitToHeight = null;
            }
            else
            {
                pageSetup.Scale = null;

                // One page is the default value of both attributes.
                pageSetup.FitToWidth = xlWorksheet.PageSetup.PagesWide is >= 0 and not 1 ? (UInt32)xlWorksheet.PageSetup.PagesWide : null;
                pageSetup.FitToHeight = xlWorksheet.PageSetup.PagesTall is >= 0 and not 1 ? (UInt32)xlWorksheet.PageSetup.PagesTall : null;
            }

            // For some reason some Excel files already contains pageSetup.Copies = 0
            // The validation fails for this
            // Let's remove the attribute of that's the case.
            if ((pageSetup.Copies?.Value ?? 0) <= 0)
                pageSetup.Copies = null;

            #endregion PageSetup

            #region HeaderFooter

            var headerFooter = worksheet.Elements<HeaderFooter>().FirstOrDefault();
            if (headerFooter == null)
                headerFooter = new HeaderFooter();
            else
                worksheet.RemoveAllChildren<HeaderFooter>();

            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.HeaderFooter);
                worksheet.InsertAfter(headerFooter, previousElement);
                cm.SetElement(XLWorksheetContents.HeaderFooter, headerFooter);
            }
            if (((XLHeaderFooter)xlWorksheet.PageSetup.Header).Changed
                || ((XLHeaderFooter)xlWorksheet.PageSetup.Footer).Changed)
            {
                headerFooter.RemoveAllChildren();

                headerFooter.ScaleWithDoc = xlWorksheet.PageSetup.ScaleHFWithDocument;
                headerFooter.AlignWithMargins = xlWorksheet.PageSetup.AlignHFWithMargins;
                headerFooter.DifferentFirst = xlWorksheet.PageSetup.DifferentFirstPageOnHF;
                headerFooter.DifferentOddEven = xlWorksheet.PageSetup.DifferentOddEvenPagesOnHF;

                var oddHeader = new OddHeader(xlWorksheet.PageSetup.Header.GetText(XLHFOccurrence.OddPages));
                headerFooter.AppendChild(oddHeader);
                var oddFooter = new OddFooter(xlWorksheet.PageSetup.Footer.GetText(XLHFOccurrence.OddPages));
                headerFooter.AppendChild(oddFooter);

                var evenHeader = new EvenHeader(xlWorksheet.PageSetup.Header.GetText(XLHFOccurrence.EvenPages));
                headerFooter.AppendChild(evenHeader);
                var evenFooter = new EvenFooter(xlWorksheet.PageSetup.Footer.GetText(XLHFOccurrence.EvenPages));
                headerFooter.AppendChild(evenFooter);

                var firstHeader = new FirstHeader(xlWorksheet.PageSetup.Header.GetText(XLHFOccurrence.FirstPage));
                headerFooter.AppendChild(firstHeader);
                var firstFooter = new FirstFooter(xlWorksheet.PageSetup.Footer.GetText(XLHFOccurrence.FirstPage));
                headerFooter.AppendChild(firstFooter);
            }

            #endregion HeaderFooter

            #region RowBreaks

            var rowBreakCount = xlWorksheet.PageSetup.RowBreaks.Count;
            if (rowBreakCount > 0)
            {
                if (!worksheet.Elements<RowBreaks>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.RowBreaks);
                    worksheet.InsertAfter(new RowBreaks(), previousElement);
                }

                var rowBreaks = worksheet.Elements<RowBreaks>().First();

                var existingBreaks = rowBreaks.ChildElements.OfType<Break>().ToArray();
                var rowBreaksToDelete = existingBreaks
                    .Where(rb => rb.Id?.Value is not { } id ||
                                 !xlWorksheet.PageSetup.RowBreaks.Contains((int)id))
                    .ToList();

                foreach (var rb in rowBreaksToDelete)
                {
                    rowBreaks.RemoveChild(rb);
                }

                var rowBreaksToAdd = xlWorksheet.PageSetup.RowBreaks
                    .Where(xlRb => !existingBreaks.Any(rb => rb.Id?.Value == xlRb));

                rowBreaks.Count = (UInt32)rowBreakCount;
                rowBreaks.ManualBreakCount = (UInt32)rowBreakCount;
                var lastRowNum = (UInt32)xlWorksheet.RangeAddress.LastAddress.RowNumber;
                foreach (var break1 in rowBreaksToAdd.Select(rb => new Break
                {
                    Id = (UInt32)rb,
                    Max = lastRowNum,
                    ManualPageBreak = true
                }))
                    rowBreaks.AppendChild(break1);
                cm.SetElement(XLWorksheetContents.RowBreaks, rowBreaks);
            }
            else
            {
                worksheet.RemoveAllChildren<RowBreaks>();
                cm.SetElement(XLWorksheetContents.RowBreaks, null);
            }

            #endregion RowBreaks

            #region ColumnBreaks

            var columnBreakCount = xlWorksheet.PageSetup.ColumnBreaks.Count;
            if (columnBreakCount > 0)
            {
                if (!worksheet.Elements<ColumnBreaks>().Any())
                {
                    var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.ColumnBreaks);
                    worksheet.InsertAfter(new ColumnBreaks(), previousElement);
                }

                var columnBreaks = worksheet.Elements<ColumnBreaks>().First();

                var existingBreaks = columnBreaks.ChildElements.OfType<Break>().ToArray();
                var columnBreaksToDelete = existingBreaks
                    .Where(cb => cb.Id?.Value is not { } id ||
                                 !xlWorksheet.PageSetup.ColumnBreaks.Contains((int)id))
                    .ToList();

                foreach (var rb in columnBreaksToDelete)
                {
                    columnBreaks.RemoveChild(rb);
                }

                var columnBreaksToAdd = xlWorksheet.PageSetup.ColumnBreaks
                    .Where(xlCb => !existingBreaks.Any(cb => cb.Id?.Value == xlCb));

                columnBreaks.Count = (UInt32)columnBreakCount;
                columnBreaks.ManualBreakCount = (UInt32)columnBreakCount;
                var maxColumnNumber = (UInt32)xlWorksheet.RangeAddress.LastAddress.ColumnNumber;
                foreach (var break1 in columnBreaksToAdd.Select(cb => new Break
                {
                    Id = (UInt32)cb,
                    Max = maxColumnNumber,
                    ManualPageBreak = true
                }))
                    columnBreaks.AppendChild(break1);
                cm.SetElement(XLWorksheetContents.ColumnBreaks, columnBreaks);
            }
            else
            {
                worksheet.RemoveAllChildren<ColumnBreaks>();
                cm.SetElement(XLWorksheetContents.ColumnBreaks, null);
            }

            #endregion ColumnBreaks

            #region Tables

            PopulateTablePartReferences((XLTables)xlWorksheet.Tables, worksheet, cm);

            #endregion Tables

            #region Drawings

            WritePictures(worksheetPart, xlWorksheet.Pictures, context);

            var tableParts = worksheet.Elements<TableParts>().First();
            if (xlWorksheet.Pictures.Count > 0 && !worksheet.OfType<Drawing>().Any())
            {
                var drawingsPart = worksheetPart.DrawingsPart ?? throw new InvalidOperationException("The worksheet part has no drawings part.");
                var worksheetDrawing = new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) };
                worksheetDrawing.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                worksheet.InsertBefore(worksheetDrawing, tableParts);
                cm.SetElement(XLWorksheetContents.Drawing, worksheet.Elements<Drawing>().First());
            }

            // Instead of saving a file with an empty Drawings.xml file, rather remove the .xml file
            if (worksheetPart.DrawingsPart is not null && // There is a drawing part for the sheet that could be deleted
                xlWorksheet.LegacyDrawingId is null && // and sheet doesn't contain any form controls or comments or other shapes
                xlWorksheet.Pictures.Count == 0 && // and also no pictures.
                !worksheetPart.DrawingsPart.Parts.Any() && // and no charts
                !HasAnchors(worksheetPart.DrawingsPart)) // and no shapes or other anchors.
            {
                var id = worksheetPart.GetIdOfPart(worksheetPart.DrawingsPart);
                worksheet.RemoveChild(worksheet.OfType<Drawing>().FirstOrDefault(p => p.Id == id));
                worksheetPart.DeletePart(worksheetPart.DrawingsPart);
                cm.SetElement(XLWorksheetContents.Drawing, null);
            }

            #endregion Drawings

            #region LegacyDrawing

            // Does worksheet have any comments (stored in legacy VML drawing)
            if (!String.IsNullOrEmpty(xlWorksheet.LegacyDrawingId))
            {
                worksheet.RemoveAllChildren<LegacyDrawing>();
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.LegacyDrawing);
                worksheet.InsertAfter(new LegacyDrawing { Id = xlWorksheet.LegacyDrawingId },
                    previousElement);

                cm.SetElement(XLWorksheetContents.LegacyDrawing, worksheet.Elements<LegacyDrawing>().First());
            }
            else
            {
                worksheet.RemoveAllChildren<LegacyDrawing>();
                cm.SetElement(XLWorksheetContents.LegacyDrawing, null);
            }

            #endregion LegacyDrawing

            #region LegacyDrawingHeaderFooter

            //LegacyDrawingHeaderFooter legacyHeaderFooter = worksheetPart.Worksheet.Elements<LegacyDrawingHeaderFooter>().FirstOrDefault();
            //if (legacyHeaderFooter != null)
            //{
            //    worksheetPart.Worksheet.RemoveAllChildren<LegacyDrawingHeaderFooter>();
            //    {
            //            var previousElement = cm.GetPreviousElementFor(XLWSContentManager.XLWSContents.LegacyDrawingHeaderFooter);
            //            worksheetPart.Worksheet.InsertAfter(new LegacyDrawingHeaderFooter { Id = xlWorksheet.LegacyDrawingId },
            //                                                previousElement);
            //    }
            //}

            #endregion LegacyDrawingHeaderFooter

            return worksheet;
        }

        /// <summary>
        /// Get the text of a sequence of references (<c>sqref</c>). A space separates the areas. The text keeps the
        /// order of the areas, because the formulas of a rule belong to the first area.
        /// </summary>
        /// <param name="worksheet">The sheet of the areas.</param>
        /// <param name="areas">The areas.</param>
        /// <param name="relative">Write the areas without a <c>$</c> before a fixed row or column.</param>
        private static string GetSequenceOfReferences(XLWorksheet worksheet, XLAreaList areas, bool relative)
        {
            var sequence = new StringBuilder();
            Span<char> address = stackalloc char[XLRangeAddress.MaxTextLength];
            foreach (var area in areas)
            {
                var rangeAddress = XLRangeAddress.FromSheetRange(worksheet, area);

                // The relative text has no sheet prefix. The ranges are on the sheet that the writer
                // saves, so the sheet is not deleted and the text needs no "#REF!" prefix.
                Debug.Assert(!relative || rangeAddress.Worksheet is not { IsDeleted: true }, "The sheet of the range is deleted.");
                var length = relative ? rangeAddress.FormatRelative(address) : rangeAddress.Format(address);
                if (sequence.Length > 0)
                    sequence.Append(' ');

                sequence.Append(address[..length]);
            }

            return sequence.ToString();
        }

        private static void WriteCellValue(XmlWriter w, XLCell xlCell, SaveContext context)
        {
            var dataType = xlCell.DataType;
            if (dataType == XLDataType.Blank)
                return;

            if (dataType == XLDataType.Text)
            {
                var text = xlCell.GetText();
                if (xlCell.HasFormula || xlCell.SpillOwner is not null)
                {
                    WriteStringValue(w, text);
                }
                else
                {
                    if (xlCell.ShareString)
                    {
                        var sharedStringId = context.GetSharedStringId(xlCell, text);
                        w.WriteStartElement("v", Main2006SsNs);
                        w.WriteNumberValue(sharedStringId);
                        w.WriteEndElement();
                    }
                    else
                    {
                        w.WriteStartElement("is", Main2006SsNs);
                        var richText = xlCell.RichText;
                        if (richText is not null)
                        {
                            TextSerializer.WriteRichTextElements(w, richText, context);
                        }
                        else
                        {
                            w.WriteStartElement("t", Main2006SsNs);
                            if (text.PreserveSpaces())
                                w.WritePreserveSpaceAttr();

                            w.WriteString(XmlEncoder.EncodeString(text));
                            w.WriteEndElement();
                        }

                        w.WriteEndElement(); // is
                    }
                }
            }
            else if (dataType == XLDataType.TimeSpan)
            {
                WriteNumberValue(w, xlCell.Value.GetUnifiedNumber());
            }
            else if (dataType == XLDataType.Number)
            {
                var number = xlCell.Value.GetNumber();

                // A number and the result of a formula are dates of the 1900 date system. The reader changes each number
                // with a date format, so the writer must do the opposite. A smaller number is not a date of the 1904 date
                // system, but e.g. a time or the zero of a blank cell.
                if (xlCell.Worksheet.Workbook.Use1904DateSystem && number >= XLHelper.Calendar1904Offset &&
                    xlCell.GetFormat().NumberFormat.GetNumberDataType() == XLDataType.DateTime)
                    number -= XLHelper.Calendar1904Offset;

                WriteNumberValue(w, number);
            }
            else if (dataType == XLDataType.DateTime)
            {
                // OpenXML SDK validator requires a specific format, in addition to the spec, but can reads many more
                var date = xlCell.GetDateTime();

                // The 1904 date system has no day 1900-02-29, so its serial date needs no correction.
                WriteNumberValue(w, xlCell.Worksheet.Workbook.Use1904DateSystem
                    ? date.AddDays(-XLHelper.Calendar1904Offset).ToOADate()
                    : date.ToSerialDateTime());
            }
            else if (dataType == XLDataType.Boolean)
            {
                WriteStringValue(w, xlCell.GetBoolean() ? TrueValue : FalseValue);
            }
            else if (dataType == XLDataType.Error)
            {
                WriteStringValue(w, xlCell.Value.GetError().ToFileString());
            }
            else
            {
                throw new InvalidOperationException();
            }

            static void WriteStringValue(XmlWriter w, String text)
            {
                w.WriteStartElement("v", Main2006SsNs);
                w.WriteString(XmlEncoder.EncodeString(text));
                w.WriteEndElement();
            }

            static void WriteNumberValue(XmlWriter w, Double value)
            {
                w.WriteStartElement("v", Main2006SsNs);
                w.WriteNumberValue(value);
                w.WriteEndElement();
            }
        }

        /// <summary>
        /// Load a detached worksheet DOM from the part, but without the rows in the sheet data.
        /// The writer writes the rows from the workbook, so the rows in the part are not necessary.
        /// For a large worksheet, the DOM of the rows is the largest part of the memory that a save uses.
        /// </summary>
        private static Worksheet LoadWorksheetWithoutCells(WorksheetPart worksheetPart)
        {
            // The worksheetPart.Worksheet property creates an attached DOM. The package tracks
            // this DOM and saves it to the part on save. The reader gives a detached DOM.
            // The OpenXmlReader.Create method reads only the XML declaration, not the content.
            using var reader = OpenXmlReader.Create(worksheetPart);
            if (!reader.Read())
                throw new ArgumentException("Worksheet part should contain worksheet xml, but is empty.");

            if (reader.ElementType != typeof(Worksheet))
                throw new ArgumentException("Worksheet part should contain worksheet xml.");

            var worksheet = new Worksheet();
            foreach (var (prefix, namespaceUri) in reader.NamespaceDeclarations)
            {
                // The DOM writes each element with a prefix, so the default namespace is not necessary.
                // A load of the full worksheet element also removes the default namespace.
                if (prefix.Length > 0)
                    worksheet.AddNamespaceDeclaration(prefix, namespaceUri);
            }

            worksheet.SetAttributes(reader.Attributes.Where(attr => attr.NamespaceUri != XmlnsNs));

            // The reader is on the first child or on the end of the worksheet.
            reader.Read();
            while (!(reader.IsEndElement && reader.Depth == 0))
            {
                if (reader.IsStartElement && reader.Depth == 1)
                {
                    if (reader.ElementType == typeof(SheetData))
                    {
                        var sheetData = new SheetData();
                        sheetData.SetAttributes(reader.Attributes);
                        worksheet.AppendChild(sheetData);

                        // The reader moves to the next sibling or to the end of the worksheet.
                        reader.Skip();
                        continue;
                    }

                    // The reader stays on the end of the loaded element.
                    var child = reader.LoadCurrentElement()!;

                    if (child is AlternateContent)
                    {
                        // The SDK uses the parent element to get the types of the elements in the
                        // alternate content. Without a parent, the elements are unknown elements.
                        // A parse of the XML after the append gives the correct types. The
                        // constructor keeps the XML, and the SDK parses it when
                        // RemoveRedundantNamespaceDeclarations reads the descendants.
                        child = new AlternateContent(child.OuterXml);
                        worksheet.AppendChild(child);
                        RemoveRedundantNamespaceDeclarations(child);
                    }
                    else
                    {
                        worksheet.AppendChild(child);
                    }
                }

                if (!reader.Read())
                    break;
            }

            return worksheet;
        }

        /// <summary>
        /// The XML of an element without a parent declares each namespace that the element uses.
        /// The worksheet declares most of these namespaces, so remove the declarations that an
        /// ancestor has too. A load of the full worksheet element doesn't have these declarations.
        /// </summary>
        private static void RemoveRedundantNamespaceDeclarations(OpenXmlElement element)
        {
            foreach (var descendant in element.Descendants())
            {
                // The SDK keeps the declaration of the markup compatibility namespace on each
                // alternate content element.
                if (descendant is AlternateContent)
                    continue;

                foreach (var (prefix, namespaceUri) in descendant.NamespaceDeclarations.ToList())
                {
                    if (descendant.Parent?.LookupNamespace(prefix) == namespaceUri)
                        descendant.RemoveNamespaceDeclaration(prefix);
                }
            }
        }

        internal static void PopulateAutoFilter(XLAutoFilter xlAutoFilter, AutoFilter autoFilter, SaveContext context)
        {
            var filterRange = xlAutoFilter.RequiredRange;
            autoFilter.Reference = filterRange.RangeAddress.ToString();

            foreach (var (columnNumber, xlFilterColumn) in xlAutoFilter.Columns)
            {
                var hasButtonSetting = xlFilterColumn.HiddenButton || !xlFilterColumn.ShowButton;

                // A smaller range can have fewer columns. ClosedXML has no data to save for a column without settings.
                var hasSettings = xlFilterColumn.FilterType != XLFilterType.None || hasButtonSetting || xlFilterColumn.Extensions is not null;
                if (columnNumber > filterRange.ColumnCount() || !hasSettings)
                    continue;

                var filterColumn = new FilterColumn
                {
                    ColumnId = (UInt32)columnNumber - 1,
                    HiddenButton = OpenXmlHelper.GetBooleanValue(xlFilterColumn.HiddenButton, false),
                    ShowButton = OpenXmlHelper.GetBooleanValue(xlFilterColumn.ShowButton, true)
                };

                switch (xlFilterColumn.FilterType)
                {
                    case var _ when xlFilterColumn.OtherFilter is { } otherFilter:
                        filterColumn.Append(otherFilter.ToElement(context));
                        break;

                    case XLFilterType.Custom:
                        var customFilters = new CustomFilters();
                        foreach (var xlFilter in xlFilterColumn)
                        {
                            // Since OOXML allows only string, the operand for custom filter must be serialized.
                            // A number gets the round-trip text with the fewest significant digits from 15 to 17.
                            var customValue = xlFilter.CustomValue;
                            var filterValue = customValue.IsNumber
                                ? ObjectExtensions.ToRoundTripString(customValue.GetNumber())
                                : customValue.ToString(CultureInfo.InvariantCulture);
                            var customFilter = new CustomFilter { Val = filterValue };

                            if (xlFilter.Operator != XLFilterOperator.Equal)
                                customFilter.Operator = xlFilter.Operator.ToOpenXml();

                            if (xlFilter.Connector == XLConnector.And)
                                customFilters.And = true;

                            customFilters.Append(customFilter);
                        }
                        filterColumn.Append(customFilters);
                        break;

                    case XLFilterType.TopBottom:
                        // The filter value is optional, so the load can't rely on it. Write only a value of
                        // the file, and only if it is still correct for the cells.
                        var top101 = new Top10
                        {
                            Val = xlFilterColumn.TopBottomValue,
                            Percent = OpenXmlHelper.GetBooleanValue(xlFilterColumn.TopBottomType == XLTopBottomType.Percent, false),
                            Top = OpenXmlHelper.GetBooleanValue(xlFilterColumn.TopBottomPart == XLTopBottomPart.Top, true),
                            FilterValue = xlFilterColumn.OptionalValue is { } filterVal && xlFilterColumn.HasCurrentValues() ? filterVal : null
                        };
                        filterColumn.Append(top101);
                        break;

                    case XLFilterType.Dynamic:
                        var dynamicFilter = new DynamicFilter { Type = xlFilterColumn.DynamicType.ToOpenXml() };

                        // The values are optional. After a change of the cells, they are not correct.
                        if (xlFilterColumn.HasCurrentValues())
                        {
                            // NaN is an average that the file does not have.
                            dynamicFilter.Val = Double.IsNaN(xlFilterColumn.DynamicValue) ? null : xlFilterColumn.DynamicValue;
                            dynamicFilter.MaxVal = xlFilterColumn.OptionalValue is { } maxVal ? maxVal : null;
                        }

                        filterColumn.Append(dynamicFilter);
                        break;

                    case XLFilterType.Regular:
                        var filters = new Filters { CalendarType = xlFilterColumn.CalendarType is { } calendarType ? calendarType : null };
                        foreach (var filter in xlFilterColumn)
                        {
                            // The file has an attribute for blank cells and empty texts.
                            if (filter.Value is string { Length: 0 })
                                filters.Blank = true;
                            else if (filter.Value is string s)
                                filters.Append(new Filter { Val = s });
                        }

                        foreach (var filter in xlFilterColumn)
                        {
                            if (filter.Value is DateTime)
                            {
                                var d = (DateTime)filter.Value;
                                var dgi = new DateGroupItem
                                {
                                    Year = (UInt16)d.Year,
                                    DateTimeGrouping = filter.DateTimeGrouping.ToOpenXml()
                                };

                                if (filter.DateTimeGrouping >= XLDateTimeGrouping.Month) dgi.Month = (UInt16)d.Month;
                                if (filter.DateTimeGrouping >= XLDateTimeGrouping.Day) dgi.Day = (UInt16)d.Day;
                                if (filter.DateTimeGrouping >= XLDateTimeGrouping.Hour) dgi.Hour = (UInt16)d.Hour;
                                if (filter.DateTimeGrouping >= XLDateTimeGrouping.Minute) dgi.Minute = (UInt16)d.Minute;
                                if (filter.DateTimeGrouping >= XLDateTimeGrouping.Second) dgi.Second = (UInt16)d.Second;

                                filters.Append(dgi);
                            }
                        }

                        filterColumn.Append(filters);
                        break;

                    case XLFilterType.None:
                        if (xlFilterColumn.Extensions is { } columnExtensions)
                            filterColumn.Append(columnExtensions.ToElement(context));

                        break;

                    default:
                        throw new NotSupportedException();
                }

                autoFilter.Append(filterColumn);
            }

            if (xlAutoFilter.SortState is { } sortStateOfFile)
            {
                // The table has the element if the autofilter does not.
                if (!sortStateOfFile.IsInTable)
                    autoFilter.Append(sortStateOfFile.ToElement(context));
            }
            else if (xlAutoFilter.Sorted)
            {
                string? reference;

                if (filterRange.FirstCell().Address.RowNumber < filterRange.LastCell().Address.RowNumber)
                    reference = filterRange.Range(filterRange.FirstCell().CellBelow(), filterRange.LastCell()).RangeAddress.ToString();
                else
                    reference = filterRange.RangeAddress.ToString();

                var sortState = new SortState
                {
                    Reference = reference
                };

                var sortCondition = new SortCondition
                {
                    Reference =
                        filterRange.Range(1, xlAutoFilter.SortColumn, filterRange.RowCount(),
                            xlAutoFilter.SortColumn).RangeAddress.ToString()
                };
                if (xlAutoFilter.SortOrder == XLSortOrder.Descending)
                    sortCondition.Descending = true;

                sortState.Append(sortCondition);
                autoFilter.Append(sortState);
            }

            if (xlAutoFilter.Extensions is { } extensions)
                autoFilter.Append(extensions.ToElement(context));
        }

        private static void CollapseColumns(Columns columns, Dictionary<uint, Column> sheetColumns)
        {
            var count = sheetColumns.Count;
            var arr = sheetColumns.OrderBy(kp => kp.Key).ToArray();
            UInt32? firstMin = null;
            for (var i = 0; i < count; i++)
            {
                var kp = arr[i];
                var min = firstMin ??= kp.Key;
                var max = MaxOf(kp.Value);

                // Columns without a record can be between two spans, so an equal span must also be adjacent.
                if (i + 1 != count && max + 1 == arr[i + 1].Key && ColumnsAreEqual(kp.Value, arr[i + 1].Value)) continue;

                var newColumn = (Column)kp.Value.CloneNode(true);
                newColumn.Min = min;
                var columnsToRemove =
                    columns.Elements<Column>().Where(co => MinOf(co) >= min && MaxOf(co) <= max).ToList();
                columnsToRemove.ForEach(c => columns.RemoveChild(c));

                columns.AppendChild(newColumn);
                firstMin = null;
            }
        }

        /// <summary>
        /// Copy the attributes that the model does not have from a loaded span.
        /// </summary>
        private static void CopyUnsupportedAttributes(Column? source, Column target)
        {
            target.BestFit = source?.BestFit?.Value;
            target.Phonetic = source?.Phonetic?.Value;
        }

        private static double GetColumnWidth(double columnWidth)
        {
            return Math.Min(255.0, Math.Max(0.0, columnWidth + XLConstants.ColumnWidthOffset));
        }

        private static void UpdateColumn(Column column, Columns columns, Dictionary<uint, Column> sheetColumnsByMin)
        {
            var columnMin = MinOf(column);
            if (!sheetColumnsByMin.TryGetValue(columnMin, out Column? newColumn))
            {
                newColumn = (Column)column.CloneNode(true);
                columns.AppendChild(newColumn);
                sheetColumnsByMin.Add(columnMin, newColumn);
            }
            else
            {
                var existingColumn = sheetColumnsByMin[columnMin];
                newColumn = (Column)existingColumn.CloneNode(true);
                newColumn.Min = column.Min;
                newColumn.Max = column.Max;
                newColumn.Style = column.Style;
                newColumn.Width = column.Width?.Value is { } width ? width.SaveRound() : null;
                newColumn.CustomWidth = column.CustomWidth;

                if (column.Hidden != null)
                    newColumn.Hidden = true;
                else
                    newColumn.Hidden = null;

                if (column.Collapsed != null)
                    newColumn.Collapsed = true;
                else
                    newColumn.Collapsed = null;

                if (column.OutlineLevel != null && column.OutlineLevel > 0)
                    newColumn.OutlineLevel = (byte)column.OutlineLevel;
                else
                    newColumn.OutlineLevel = null;

                sheetColumnsByMin.Remove(columnMin);
                if (MinOf(existingColumn) + 1 > MaxOf(existingColumn))
                {
                    //existingColumn.Min = existingColumn.Min + 1;
                    //columns.InsertBefore(existingColumn, newColumn);
                    //existingColumn.Remove();
                    columns.RemoveChild(existingColumn);
                    columns.AppendChild(newColumn);
                    sheetColumnsByMin.Add(MinOf(newColumn), newColumn);
                }
                else
                {
                    //columns.InsertBefore(existingColumn, newColumn);
                    columns.AppendChild(newColumn);
                    sheetColumnsByMin.Add(MinOf(newColumn), newColumn);
                    var existingColumnMin = MinOf(existingColumn) + 1;
                    existingColumn.Min = existingColumnMin;
                    sheetColumnsByMin.Add(existingColumnMin, existingColumn);
                }
            }
        }

        /// <summary>
        /// Get the first column of a column span. The attribute is required.
        /// </summary>
        private static UInt32 MinOf(Column column) => column.Min?.Value ?? throw PartStructureException.MissingAttribute("min");

        /// <summary>
        /// Get the last column of a column span. The attribute is required.
        /// </summary>
        private static UInt32 MaxOf(Column column) => column.Max?.Value ?? throw PartStructureException.MissingAttribute("max");

        private static bool ColumnsAreEqual(Column left, Column right)
        {
            return
                ((left.Style == null && right.Style == null)
                 || (left.Style != null && right.Style != null && left.Style.Value == right.Style.Value))
                && ((left.Width == null && right.Width == null)
                    || (left.Width != null && right.Width != null && (Math.Abs(left.Width.Value - right.Width.Value) < XLHelper.Epsilon)))
                && ((left.Hidden == null && right.Hidden == null)
                    || (left.Hidden != null && right.Hidden != null && left.Hidden.Value == right.Hidden.Value))
                && ((left.Collapsed == null && right.Collapsed == null)
                    ||
                    (left.Collapsed != null && right.Collapsed != null && left.Collapsed.Value == right.Collapsed.Value))
                && ((left.OutlineLevel == null && right.OutlineLevel == null)
                    ||
                    (left.OutlineLevel != null && right.OutlineLevel != null &&
                     left.OutlineLevel.Value == right.OutlineLevel.Value));
        }

        // http://polymathprogrammer.com/2009/10/22/english-metric-units-and-open-xml/
        // http://archive.oreilly.com/pub/post/what_is_an_emu.html
        // https://en.wikipedia.org/wiki/Office_Open_XML_file_formats#DrawingML
        private static Int64 ConvertToEnglishMetricUnits(Int32 pixels, Double resolution)
        {
            return Convert.ToInt64(914400L * pixels / resolution);
        }

        /// <summary>
        /// Check if the drawing part has an anchor. ClosedXML does not load shapes, and a shape has no child part.
        /// </summary>
        private static bool HasAnchors(DrawingsPart drawingsPart)
        {
            if (drawingsPart.IsRootElementLoaded)
                return drawingsPart.WorksheetDrawing?.HasChildren ?? false;

            // Use a reader, because a loaded DOM makes the save write the part again.
            using var reader = OpenXmlReader.Create(drawingsPart);
            return reader.Read() && reader.ReadFirstChild();
        }

        private static void WritePictures(WorksheetPart worksheetPart, Drawings.XLPictures pictures, SaveContext context)
        {
            // Do not load the DOM of the drawing part without a need. A loaded DOM makes the save write the part again.
            var shapesToDelete = TableSlicerWriter.GetShapesToDelete(worksheetPart, context);
            if (pictures.Count == 0 && pictures.Deleted.Count == 0 && shapesToDelete is { Slicers.Count: 0, Timelines.Count: 0 })
                return;

            // Find the anchors before the first change, because a change of the part can change the index of an anchor.
            var anchors = GetSavedAnchors(worksheetPart.DrawingsPart, pictures);
            var writtenPictures = new HashSet<Drawings.XLPicture>();
            var shapeIds = new DrawingShapeIds();
            try
            {
                if (worksheetPart.DrawingsPart is { } drawingsPart)
                {
                    DeletePictures(drawingsPart, pictures.Deleted, anchors);
                    TableSlicerWriter.DeleteShapes(drawingsPart, shapesToDelete);
                }

                foreach (var picture in pictures)
                {
                    anchors[picture] = WritePictureAnchor(worksheetPart, picture, anchors.GetValueOrDefault(picture), shapeIds, context);
                    writtenPictures.Add(picture);
                }

                if (pictures.Count > 0 && worksheetPart.DrawingsPart?.WorksheetDrawing is { } worksheetDrawing)
                    shapeIds.SetUniqueIds(worksheetDrawing);

                // The ids of the shapes are unique now. Two sheets can have the same drawing part.
                foreach (var picture in pictures.Cast<Drawings.XLPicture>().Where(picture => picture.LinkChangeCount > 0))
                {
                    if (!context.PictureLinkChangeCounts.TryGetValue(worksheetPart.DrawingsPart!, out var linkChangeCounts))
                        context.PictureLinkChangeCounts.Add(worksheetPart.DrawingsPart!, linkChangeCounts = []);

                    linkChangeCounts[GetPictureFromAnchor(anchors[picture])!.NonVisualPictureProperties!.NonVisualDrawingProperties!.Id!.Value] = picture.LinkChangeCount;
                }
            }
            finally
            {
                // After an exception, the package still gets the changes that the drawing part has now.
                AddSavedAnchors(pictures, anchors, writtenPictures, context);
            }
        }

        /// <summary>
        /// Set the state of the pictures in the drawing part, when this part is in the source of the workbook. The next
        /// save starts from that source.
        /// </summary>
        private static void AddSavedAnchors(Drawings.XLPictures pictures, Dictionary<Drawings.XLPicture, OpenXmlElement> anchors, HashSet<Drawings.XLPicture> writtenPictures, SaveContext context)
        {
            // An anchor without a parent is not in the drawing part.
            var deletedPictures = pictures.Deleted.Where(picture => !anchors.TryGetValue(picture, out var anchor) || anchor.Parent is null).ToList();
            context.SourceActions.Add(() => deletedPictures.ForEach(picture => pictures.Deleted.Remove(picture)));

            var anchorIndexes = anchors.Values.FirstOrDefault(anchor => anchor.Parent is not null)?.Parent!.ChildElements
                .Select((anchor, index) => (anchor, index))
                .ToDictionary(x => x.anchor, x => x.index) ?? [];
            foreach (var (picture, anchor) in anchors)
            {
                if (!anchorIndexes.TryGetValue(anchor, out var index))
                    continue;

                // A picture that the save did not write has its old layout, but its anchor can have a new index.
                var savedAnchor = writtenPictures.Contains(picture)
                    ? new Drawings.XLSavedAnchor(index, picture.GetLayout(), Drawings.XLAnchorCellSizes.Create((XLWorksheet)picture.Worksheet, anchor))
                    : picture.SavedAnchor! with { Index = index };
                var relId = GetImageRelIdFromAnchor(anchor);
                context.SourceActions.Add(() =>
                {
                    picture.RelId = relId;
                    picture.SavedAnchor = savedAnchor;
                });
            }
        }

        /// <summary>
        /// Get the anchors that the pictures had in the drawing part at the last load or save. Two pictures can use one
        /// image, so the relationship of the image does not identify the anchor.
        /// </summary>
        private static Dictionary<Drawings.XLPicture, OpenXmlElement> GetSavedAnchors(DrawingsPart? drawingsPart, Drawings.XLPictures pictures)
        {
            var anchors = new Dictionary<Drawings.XLPicture, OpenXmlElement>();
            if (drawingsPart?.WorksheetDrawing is not { } worksheetDrawing)
                return anchors;

            var elements = worksheetDrawing.ChildElements.ToArray();
            foreach (var picture in pictures.Concat(pictures.Deleted))
            {
                if (picture.SavedAnchor is { Index: var index } &&
                    index < elements.Length &&
                    GetImageRelIdFromAnchor(elements[index]) == picture.RelId)
                    anchors.Add(picture, elements[index]);
            }

            return anchors;
        }

        private static void DeletePictures(DrawingsPart drawingsPart, IEnumerable<Drawings.XLPicture> deletedPictures, Dictionary<Drawings.XLPicture, OpenXmlElement> anchors)
        {
            foreach (var picture in deletedPictures)
            {
                var relIds = new HashSet<String>();
                if (picture.RelId is { } imageRelId)
                    relIds.Add(imageRelId);

                // A picture can also have a link or more images, for example an SVG image.
                if (anchors.TryGetValue(picture, out var anchor))
                {
                    relIds.UnionWith(Drawings.XLPictureTemplate.GetRelationshipAttributes(anchor).Select(x => x.Attribute.Value).OfType<String>());
                    anchor.Remove();
                }

                // An anchor that refers to a deleted image part makes a corrupt file for Excel. A different picture,
                // a group shape or the fill of a shape can use the same image.
                foreach (var relId in relIds.Where(relId => !IsRelationshipUsed(drawingsPart, relId)))
                {
                    if (drawingsPart.HasPartWithId(relId))
                        drawingsPart.DeletePart(relId);
                    else if (drawingsPart.HyperlinkRelationships.Any(r => r.Id == relId) || drawingsPart.ExternalRelationships.Any(r => r.Id == relId))
                        drawingsPart.DeleteReferenceRelationship(relId);
                }
            }

            static bool IsRelationshipUsed(DrawingsPart drawingsPart, String relId)
            {
                return drawingsPart.WorksheetDrawing is { } worksheetDrawing &&
                       worksheetDrawing.Descendants().Any(e => e.GetAttributes().Any(a => a.Value == relId && a.NamespaceUri == RelationshipsNs));
            }
        }

        /// <summary>
        /// Write the picture to its existing anchor or to a new anchor.
        /// </summary>
        /// <returns>The anchor of the picture.</returns>
        private static OpenXmlElement WritePictureAnchor(WorksheetPart worksheetPart, Drawings.XLPicture pic, OpenXmlElement? existingAnchor, DrawingShapeIds shapeIds, SaveContext context)
        {
            var drawingsPart = worksheetPart.DrawingsPart ??
                               worksheetPart.AddNewPart<DrawingsPart>(context.RelIdGenerator.GetNext(RelType.Workbook));

            if (drawingsPart.WorksheetDrawing == null)
                drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing();

            var worksheetDrawing = drawingsPart.WorksheetDrawing;

            // Add namespaces
            if (!worksheetDrawing.NamespaceDeclarations.Any(nd => nd.Value.Equals("http://schemas.openxmlformats.org/drawingml/2006/main")))
                worksheetDrawing.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");

            if (!worksheetDrawing.NamespaceDeclarations.Any(nd => nd.Value.Equals("http://schemas.openxmlformats.org/officeDocument/2006/relationships")))
                worksheetDrawing.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            /////////

            // The part copies the data from the current position of the stream, and doesn't close the
            // stream. A copy of the stream is not necessary. A closed stream throws here, before the save adds a part.
            pic.ImageStream.Position = 0;

            // Overwrite actual image binary data
            String relId;
            ImagePart imagePart;
            // Without an anchor, the id is not from this drawing part. A different picture can have the same id.
            if (existingAnchor is not null && pic.RelId is { } existingRelId && drawingsPart.HasPartWithId(existingRelId))
            {
                relId = existingRelId;
                imagePart = drawingsPart.GetPartById(relId) as ImagePart ?? throw PartStructureException.ExpectedElementNotFound("image part");
            }
            else
            {
                relId = context.RelIdGenerator.GetNext(RelType.Workbook);
                imagePart = drawingsPart.AddImagePart(pic.Format.ToOpenXml(), relId);
            }

            imagePart.FeedData(pic.ImageStream);
            /////////

            var existingPicture = existingAnchor is not null ? GetPictureFromAnchor(existingAnchor) : null;
            if (existingPicture?.NonVisualPictureProperties?.NonVisualDrawingProperties is { } existingProperties && existingProperties.Name?.Value != pic.Name)
                existingProperties.Name = pic.Name;

            var layout = pic.GetLayout();
            var savedLayout = pic.SavedAnchor?.Layout;
            if (existingAnchor is not null &&
                savedLayout == layout &&
                Equals(pic.SavedAnchor?.CellSizes, Drawings.XLAnchorCellSizes.Create((XLWorksheet)pic.Worksheet, existingAnchor)))
                return existingAnchor;

            var wb = pic.Worksheet.Workbook;
            var extentsCx = ConvertToEnglishMetricUnits(pic.Width, wb.DpiX);
            var extentsCy = ConvertToEnglishMetricUnits(pic.Height, wb.DpiY);

            // Keep the properties that ClosedXML does not load, for example a crop, a rotation or a link.
            var template = existingPicture is null ? pic.Template : null;
            var hasSavedSize = template is not null
                ? template.Width == layout.Width && template.Height == layout.Height
                : existingAnchor is not null && savedLayout?.Width == layout.Width && savedLayout.Height == layout.Height;
            Xdr.Picture xdrPicture;
            if (existingPicture is not null || template is not null)
            {
                xdrPicture = existingPicture is not null ? (Xdr.Picture)existingPicture.CloneNode(true) : CreatePictureFromTemplate(template!);
                if (!hasSavedSize)
                    SetPictureSize(xdrPicture, extentsCx, extentsCy);
            }
            else
            {
                xdrPicture = CreatePicture();
            }

            var clientData = (Xdr.ClientData?)existingAnchor?.GetFirstChild<Xdr.ClientData>()?.CloneNode(true) ?? template?.CreateClientData() ?? new Xdr.ClientData();
            var extent = new Xdr.Extent { Cx = extentsCx, Cy = extentsCy };
            if (hasSavedSize && existingAnchor?.GetFirstChild<Xdr.Extent>() is { } existingExtent)
                extent = (Xdr.Extent)existingExtent.CloneNode(true);
            else if (hasSavedSize && xdrPicture.ShapeProperties?.Transform2D?.Extents is { Cx.HasValue: true, Cy.HasValue: true } pictureExtents)
                extent = new Xdr.Extent { Cx = pictureExtents.Cx.Value, Cy = pictureExtents.Cy.Value };

            OpenXmlElement newAnchor;
            Xdr.FromMarker fMark;
            Xdr.ToMarker tMark;
            switch (layout.Placement)
            {
                case Drawings.XLPicturePlacement.FreeFloating:
                    newAnchor = new Xdr.AbsoluteAnchor(
                        new Xdr.Position
                        {
                            X = ConvertToEnglishMetricUnits(pic.Left, wb.DpiX),
                            Y = ConvertToEnglishMetricUnits(pic.Top, wb.DpiY)
                        },
                        extent,
                        xdrPicture,
                        clientData
                    );
                    break;

                case Drawings.XLPicturePlacement.MoveAndSize:
                    var moveAndSizeFromMarker = pic.Markers[Drawings.XLMarkerPosition.TopLeft];
                    if (moveAndSizeFromMarker == null) moveAndSizeFromMarker = new Drawings.XLMarker(pic.Worksheet.Cell("A1"));
                    fMark = new Xdr.FromMarker
                    {
                        ColumnId = new Xdr.ColumnId((moveAndSizeFromMarker.ColumnNumber - 1).ToInvariantString()),
                        RowId = new Xdr.RowId((moveAndSizeFromMarker.RowNumber - 1).ToInvariantString()),
                        ColumnOffset = new Xdr.ColumnOffset(ConvertToEnglishMetricUnits(moveAndSizeFromMarker.Offset.X, wb.DpiX).ToInvariantString()),
                        RowOffset = new Xdr.RowOffset(ConvertToEnglishMetricUnits(moveAndSizeFromMarker.Offset.Y, wb.DpiY).ToInvariantString())
                    };

                    var moveAndSizeToMarker = pic.Markers[Drawings.XLMarkerPosition.BottomRight];
                    if (moveAndSizeToMarker == null) moveAndSizeToMarker = new Drawings.XLMarker(pic.Worksheet.Cell("A1"), new System.Drawing.Point(pic.Width, pic.Height));
                    tMark = new Xdr.ToMarker
                    {
                        ColumnId = new Xdr.ColumnId((moveAndSizeToMarker.ColumnNumber - 1).ToInvariantString()),
                        RowId = new Xdr.RowId((moveAndSizeToMarker.RowNumber - 1).ToInvariantString()),
                        ColumnOffset = new Xdr.ColumnOffset(ConvertToEnglishMetricUnits(moveAndSizeToMarker.Offset.X, wb.DpiX).ToInvariantString()),
                        RowOffset = new Xdr.RowOffset(ConvertToEnglishMetricUnits(moveAndSizeToMarker.Offset.Y, wb.DpiY).ToInvariantString())
                    };

                    newAnchor = new Xdr.TwoCellAnchor(
                        fMark,
                        tMark,
                        xdrPicture,
                        clientData
                    );
                    break;

                case Drawings.XLPicturePlacement.Move:
                default:
                    var moveFromMarker = pic.Markers[Drawings.XLMarkerPosition.TopLeft];
                    if (moveFromMarker == null) moveFromMarker = new Drawings.XLMarker(pic.Worksheet.Cell("A1"));
                    fMark = new Xdr.FromMarker
                    {
                        ColumnId = new Xdr.ColumnId((moveFromMarker.ColumnNumber - 1).ToInvariantString()),
                        RowId = new Xdr.RowId((moveFromMarker.RowNumber - 1).ToInvariantString()),
                        ColumnOffset = new Xdr.ColumnOffset(ConvertToEnglishMetricUnits(moveFromMarker.Offset.X, wb.DpiX).ToInvariantString()),
                        RowOffset = new Xdr.RowOffset(ConvertToEnglishMetricUnits(moveFromMarker.Offset.Y, wb.DpiY).ToInvariantString())
                    };

                    newAnchor = new Xdr.OneCellAnchor(
                        fMark,
                        extent,
                        xdrPicture,
                        clientData
                    );
                    break;
            }

            if (existingAnchor is not null)
                worksheetDrawing.ReplaceChild(newAnchor, existingAnchor);
            else
                worksheetDrawing.Append(newAnchor);

            return newAnchor;

            Xdr.Picture CreatePictureFromTemplate(Drawings.XLPictureTemplate template)
            {
                var picture = template.CreatePicture(drawingsPart, relId, () => context.RelIdGenerator.GetNext(RelType.Workbook));

                // The load needs the element, so it exists.
                var properties = picture.NonVisualPictureProperties!.NonVisualDrawingProperties!;
                properties.Id = shapeIds.GetNewId(worksheetDrawing);
                properties.Name = pic.Name;
                return picture;
            }

            Xdr.Picture CreatePicture()
            {
                return new Xdr.Picture(
                    new Xdr.NonVisualPictureProperties(
                        new Xdr.NonVisualDrawingProperties { Id = shapeIds.GetNewId(worksheetDrawing), Name = pic.Name },
                        new Xdr.NonVisualPictureDrawingProperties(new PictureLocks { NoChangeAspect = true })
                    ),
                    new Xdr.BlipFill(
                        new Blip { Embed = relId, CompressionState = BlipCompressionValues.Print },
                        new Stretch(new FillRectangle())
                    ),
                    new Xdr.ShapeProperties(
                        new Transform2D(
                            new Offset { X = 0, Y = 0 },
                            new Extents { Cx = extentsCx, Cy = extentsCy }
                        ),
                        new PresetGeometry { Preset = ShapeTypeValues.Rectangle }
                    )
                );
            }

            static void SetPictureSize(Xdr.Picture picture, Int64 cx, Int64 cy)
            {
                // The load needs the element, so it exists.
                var shapeProperties = picture.ShapeProperties!;
                shapeProperties.Transform2D ??= new Transform2D(new Offset { X = 0, Y = 0 });
                shapeProperties.Transform2D.Extents = new Extents { Cx = cx, Cy = cy };
            }
        }

        private static void PopulateTablePartReferences(XLTables xlTables, Worksheet worksheet, XLWorksheetContentManager cm)
        {
            var emptyTable = xlTables.FirstOrDefault<XLTable>(t => t.DataRange is null && !t.IsLoadedWithoutData);
            if (emptyTable != null)
                throw new EmptyTableException($"Table '{emptyTable.Name}' should have at least 1 row.");

            TableParts tableParts;
            if (worksheet.Elements<TableParts>().Any())
            {
                tableParts = worksheet.Elements<TableParts>().First();
            }
            else
            {
                var previousElement = cm.GetPreviousElementFor(XLWorksheetContents.TableParts);
                tableParts = new TableParts();
                worksheet.InsertAfter(tableParts, previousElement);
            }
            cm.SetElement(XLWorksheetContents.TableParts, tableParts);

            xlTables.Deleted.Clear();
            tableParts.RemoveAllChildren();
            foreach (var xlTable in xlTables.Cast<XLTable>())
            {
                tableParts.AppendChild(new TablePart { Id = xlTable.RelId });
            }

            tableParts.Count = (UInt32)xlTables.Count<XLTable>();
        }

        /// <summary>
        /// Stream detached worksheet DOM to the worksheet part stream.
        /// Replaces the content of the part.
        /// </summary>
        private static void StreamToPart(Worksheet worksheet, WorksheetPart worksheetPart, XLWorksheet xlWorksheet, SaveContext context, SaveOptions options)
        {
            // Worksheet part might have some data, but the writer truncates everything upon creation.
            using var writer = OpenXmlWriter.Create(worksheetPart);
            using var reader = OpenXmlReader.Create(worksheet);

            writer.WriteStartDocument(true);

            while (reader.Read())
            {
                if (reader.ElementType == typeof(SheetData))
                {
                    StreamSheetData(writer, xlWorksheet, context, options);

                    // Skip whole SheetData elements from original file, already written
                    reader.Skip();
                }

                if (reader.IsStartElement)
                {
                    writer.WriteStartElement(reader);
                    var canContainText = typeof(OpenXmlLeafTextElement).IsAssignableFrom(reader.ElementType);
                    if (canContainText)
                    {
                        var text = reader.GetText();
                        if (text.Length > 0)
                        {
                            writer.WriteString(text);
                        }
                    }
                }
                else if (reader.IsEndElement)
                {
                    writer.WriteEndElement();
                }
            }
            writer.Close();
        }

        private static void StreamSheetData(OpenXmlWriter writer, XLWorksheet xlWorksheet, SaveContext context, SaveOptions options)
        {
            // Steal through reflection for now, whole OpenXmlPartWriter will be replaced by XmlWriter soon. OpenXmlPartWriter has basically
            // no inner state, unless it is in a string leaf node. By writing SheetData through XmlWriter only, we bypass all that.
            var xmlWriterFieldInfo = typeof(OpenXmlPartWriter).GetField("_xmlWriter", BindingFlags.Instance | BindingFlags.NonPublic)
                ?? throw new InvalidOperationException("OpenXmlPartWriter._xmlWriter was not found.");
            var xml = xmlWriterFieldInfo.GetValue(writer) as XmlWriter
                ?? throw new InvalidOperationException("OpenXmlPartWriter has no XML writer.");

            var maxColumn = GetMaxColumn(xlWorksheet);

            xml.WriteStartElement("sheetData", Main2006SsNs);

            // A point is a struct, so a check for each cell doesn't allocate memory. An address is
            // a struct too, but the IXLAddress key boxes the address of each cell.
            var tableTotalCells = new HashSet<Point>(
                xlWorksheet.Tables
                .Where<XLTable>(table => table.ShowTotalsRow)
                .SelectMany<XLTable, IXLCell>(table =>
                    table.ShownTotalsRow().CellsUsed())
                .Select(cell => ((XLCell)cell).Point));

            // A rather complicated state machine, so rows and cells can be written in a single loop
            var openedRowNumber = 0;
            var isRowOpened = false;
            var cellRef = new char[10]; // Buffer, must be enough to hold span and rowNumber as strings
            var rows = xlWorksheet.Internals.RowsCollection.Keys.ToList();
            rows.Sort();
            var rowPropIndex = 0;

            // The value is null if the row has no format.
            uint? rowStyleId = null;
            foreach (var xlCell in xlWorksheet.Internals.CellsCollection.GetCells())
            {
                var currentRowNumber = xlCell.Point.Row;

                // A space between cells can have several rows that don't contain cells,
                // but have custom properties (e.g. height). Write them out.
                while (rowPropIndex < rows.Count && rows[rowPropIndex] < currentRowNumber)
                {
                    if (isRowOpened)
                    {
                        xml.WriteEndElement(); // row
                        isRowOpened = false;
                    }

                    var rowNumber = rows[rowPropIndex];
                    var xlRow = xlWorksheet.Internals.RowsCollection[rowNumber];
                    if (RowHasCustomProps(xlRow))
                    {
                        WriteStartRow(xml, xlRow, rowNumber, maxColumn, context);

                        isRowOpened = true;
                        openedRowNumber = rowNumber;
                    }

                    rowPropIndex++;
                }

                // For saving cells to file, ignore conditional formatting, data validation rules and merged
                // ranges. They just bloat the file
                var isEmpty = xlCell.CachedValue.Type == XLDataType.Blank &&
                              xlCell.IsEmpty(XLCellsUsedOptions.All
                                             & ~XLCellsUsedOptions.ConditionalFormats
                                             & ~XLCellsUsedOptions.DataValidation
                                             & ~XLCellsUsedOptions.MergedRanges);

                if (isEmpty)
                    continue;

                if (openedRowNumber != currentRowNumber)
                {
                    if (isRowOpened)
                        xml.WriteEndElement(); // row

                    if (xlWorksheet.Internals.RowsCollection.TryGetValue(currentRowNumber, out var row))
                    {
                        rowPropIndex++;
                        rowStyleId = row.FormatValue is null ? null : context.GetStyleId(row.FormatValue);
                    }
                    else
                    {
                        rowStyleId = null;
                    }

                    WriteStartRow(xml, row, currentRowNumber, maxColumn, context);

                    isRowOpened = true;
                    openedRowNumber = currentRowNumber;
                }

                WriteCell(xml, xlCell, cellRef, context, options, tableTotalCells, rowStyleId);
            }

            if (isRowOpened)
                xml.WriteEndElement(); // row

            // Write rows with custom properties after last cell.
            while (rowPropIndex < rows.Count)
            {
                var rowNumber = rows[rowPropIndex];
                var xlRow = xlWorksheet.Internals.RowsCollection[rowNumber];
                if (RowHasCustomProps(xlRow))
                {
                    WriteStartRow(xml, xlRow, rowNumber, 0, context);
                    xml.WriteEndElement(); // row
                }

                rowPropIndex++;
            }

            xml.WriteEndElement(); // SheetData

            static bool RowHasCustomProps(XLRow xlRow)
            {
                return xlRow.HeightChanged ||
                    xlRow.IsHidden ||
                    xlRow.FormatValue is not null ||
                    xlRow.Collapsed ||
                    xlRow.OutlineLevel > 0;
            }

            static void WriteStartRow(XmlWriter w, XLRow? xlRow, int rowNumber, int maxColumn, SaveContext context)
            {
                w.WriteStartElement("row", Main2006SsNs);

                w.WriteAttribute("r", rowNumber);

                if (maxColumn > 0)
                {
                    w.WriteStartAttribute("spans");
                    w.WriteRaw("1:");
                    w.WriteNumberValue(maxColumn);
                    w.WriteEndAttribute();
                }

                if (xlRow is null)
                    return;

                if (xlRow.HeightChanged)
                {
                    var height = xlRow.Height.SaveRound();
                    w.WriteStartAttribute("ht");
                    w.WriteNumberValue(height);
                    w.WriteEndAttribute();

                    // Note that dyDescent automatically implies custom height
                    w.WriteAttributeString("customHeight", TrueValue);
                }

                if (xlRow.IsHidden)
                {
                    w.WriteAttributeString("hidden", TrueValue);
                }

                var rowHasCustomFormat = xlRow.FormatValue is not null;
                if (rowHasCustomFormat)
                {
                    var formatIndex = context.GetStyleId(xlRow.FormatValue);
                    w.WriteAttribute("s", formatIndex);
                    w.WriteAttributeString("customFormat", TrueValue);
                }

                if (xlRow.Collapsed)
                {
                    w.WriteAttributeString("collapsed", TrueValue);
                }

                if (xlRow.OutlineLevel > 0)
                {
                    w.WriteAttribute("outlineLevel", xlRow.OutlineLevel);
                }

                if (xlRow.ShowPhonetic)
                {
                    w.WriteAttributeString("ph", TrueValue);
                }

                if (xlRow.DyDescent is not null)
                {
                    w.WriteAttribute("dyDescent", X14Ac2009SsNs, xlRow.DyDescent.Value);
                }

                // thickBot and thickTop attributes are not written, because Excel seems to determine adjustments
                // from cell borders on its own and it would be rather costly to check each cell in each row.
                // If row was adjusted when cell had it's border modified, then it would be fine to write
                // the thickBot/thickBot attributes.
            }

            static string? GetFormulaText(XLCell xlCell)
            {
                return XmlEncoder.EncodeString(FormulaTransformation.ReplaceDynamicArrayOperators(xlCell.FormulaA1));
            }

            static void WriteStartCell(XmlWriter w, XLCell xlCell, Char[] reference, int referenceLength, String? dataType, UInt32 styleId, SaveContext context, bool writeMetadata = true)
            {
                w.WriteStartElement("c", Main2006SsNs);

                w.WriteStartAttribute("r");
                w.WriteRaw(reference, 0, referenceLength);
                w.WriteEndAttribute();

                // TODO: if (styleId != 0) Test files have style even for 0, fix later
                w.WriteAttribute("s", styleId);

                if (dataType is not null)
                    w.WriteAttributeString("t", dataType);

                if (xlCell.ShowPhonetic)
                    w.WriteAttributeString("ph", TrueValue);

                // The metadata are for the formula and its result.
                if (!writeMetadata)
                    return;

                var cellMetaIndex = xlCell.HasDynamicFormula ? context.DynamicArrayMetaIndex : xlCell.CellMetaIndex;
                if (cellMetaIndex is not null)
                    w.WriteAttribute("cm", cellMetaIndex.Value);

                if (xlCell.ValueMetaIndex is not null)
                    w.WriteAttribute("vm", xlCell.ValueMetaIndex.Value);
            }

            static void WriteCell(XmlWriter xml, XLCell xlCell, char[] cellRef, SaveContext context, SaveOptions options, HashSet<Point> tableTotalCells, uint? rowStyleId)
            {
                var styleId = context.GetStyleId(xlCell.GetFormat());

                Span<Char> cellRefSpan = cellRef;
                var cellRefLen = xlCell.Point.Format(cellRefSpan);

                if (context.HeaderCellsWithFormula.Count > 0 &&
                    context.HeaderCellsWithFormula.TryGetValue(new SheetPoint(xlCell.Worksheet.Name, xlCell.Point), out var headerStringId))
                {
                    // Excel replaces the formula in a header cell of a table with its text. The text must be the name of the column.
                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, "s", styleId, context, writeMetadata: false);
                    xml.WriteStartElement("v", Main2006SsNs);
                    xml.WriteNumberValue(headerStringId);
                    xml.WriteEndElement();
                    xml.WriteEndElement(); // cell
                }
                else if (xlCell.HasFormula)
                {
                    String? dataType = null;
                    if (options.EvaluateFormulasBeforeSaving)
                    {
                        try
                        {
                            xlCell.Evaluate(false);
                            dataType = FormulaDataType[(int)xlCell.DataType];
                        }
                        catch
                        {
                            // Do nothing, cell will be left blank. Unimplemented features or functions would stop trying to save a file.
                        }
                    }

                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, dataType, styleId, context);

                    var xlFormula = xlCell.Formula;
                    if (xlFormula.Type == FormulaType.DataTable)
                    {
                        // Data table doesn't write actual text of formula, that is referenced by context
                        xml.WriteStartElement("f", Main2006SsNs);
                        xml.WriteAttributeString("t", "dataTable");
                        xml.WriteAttributeString("ref", xlFormula.Range.ToString());

                        var is2D = xlFormula.Is2DDataTable;
                        if (is2D)
                            xml.WriteAttributeString("dt2D", TrueValue);

                        var isDataRowTable = xlFormula.IsRowDataTable;
                        if (isDataRowTable)
                            xml.WriteAttributeString("dtr", TrueValue);

                        xml.WriteAttributeString("r1", xlFormula.Input1.ToString());
                        var input1Deleted = xlFormula.Input1Deleted;
                        if (input1Deleted)
                            xml.WriteAttributeString("del1", TrueValue);

                        if (is2D)
                            xml.WriteAttributeString("r2", xlFormula.Input2.ToString());

                        var input2Deleted = xlFormula.Input2Deleted;
                        if (input2Deleted)
                            xml.WriteAttributeString("del2", TrueValue);

                        // Excel doesn't recalculate table formula on load or on click of a button or any kind of forced recalculation.
                        // It is necessary to mark some precedent formula dirty (e.g. edit cell formula and enter in Excel).
                        // By setting the CalculateCell, we ensure that Excel will calculate values of data table formula on load and
                        // user will see correct values.
                        xml.WriteAttributeString("ca", TrueValue);

                        xml.WriteEndElement(); // f
                    }
                    else if (xlCell.HasArrayFormula || xlCell.HasDynamicFormula)
                    {
                        var isMasterCell = xlCell.HasDynamicFormula || xlCell.Formula.Range.FirstPoint == xlCell.Point;
                        if (isMasterCell)
                        {
                            xml.WriteStartElement("f", Main2006SsNs);
                            xml.WriteAttributeString("t", "array");
                            var formulaReference = xlCell.FormulaReference ?? throw new InvalidOperationException("The array formula has no range.");
                            xml.WriteAttributeString("ref", formulaReference.ToStringRelative());
                            xml.WriteString(GetFormulaText(xlCell));
                            xml.WriteEndElement(); // f
                        }
                    }
                    else
                    {
                        xml.WriteStartElement("f", Main2006SsNs);
                        xml.WriteString(GetFormulaText(xlCell));
                        xml.WriteEndElement(); // f
                    }

                    if (options.EvaluateFormulasBeforeSaving && xlCell.CachedValue.Type != XLDataType.Blank && !xlCell.NeedsRecalculation)
                    {
                        WriteCellValue(xml, xlCell, context);
                    }

                    xml.WriteEndElement(); // cell
                }
                else if (xlCell.SpillOwner is not null)
                {
                    // The value is a result of the formula, so write it only when the formula cell also has its value.
                    var writeValue = options.EvaluateFormulasBeforeSaving && !xlCell.NeedsRecalculation;
                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, writeValue ? FormulaDataType[(int)xlCell.DataType] : null, styleId, context);
                    if (writeValue)
                        WriteCellValue(xml, xlCell, context);

                    xml.WriteEndElement(); // cell
                }
                else if (tableTotalCells.Count > 0 &&
                         tableTotalCells.Contains(xlCell.Point) &&
                         GetTableTotalLabel(xlCell) is { } totalsRowLabel)
                {
                    // Only label can be written. Total functions are basically formulas that use structured
                    // references and SR are not yet supported, so not yet possible to calculate total values.
                    // Excel requires that table totals row label attribute in tableColumn must match the cell
                    // string from SST. If they don't match, Excel will consider it a corrupt workbook.
                    var sharedStringId = context.GetSharedStringId(xlCell, totalsRowLabel);
                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, "s", styleId, context);
                    xml.WriteStartElement("v", Main2006SsNs);
                    xml.WriteNumberValue(sharedStringId);
                    xml.WriteEndElement();
                    xml.WriteEndElement(); // cell
                }
                else if (xlCell.DataType != XLDataType.Blank)
                {
                    // Cell contains only a value
                    var dataType = GetCellValueType(xlCell);
                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, dataType, styleId, context);

                    WriteCellValue(xml, xlCell, context);
                    xml.WriteEndElement(); // cell
                }
                else if ((rowStyleId ?? GetColumnStyleId(xlCell, context)) != styleId)
                {
                    // Cell is blank and should be written only if it has different style from parent.
                    // Non-written cells use inherited style of a row. If the row has no style, they use the style of the column.
                    WriteStartCell(xml, xlCell, cellRef, cellRefLen, null, styleId, context);
                    xml.WriteEndElement(); // cell
                }
            }

            static uint GetColumnStyleId(XLCell xlCell, SaveContext context)
            {
                // The save writes the format of the sheet to each column without a format.
                var worksheet = xlCell.Worksheet;
                return context.GetStyleId(worksheet.Internals.ColumnsCollection.GetFormat(xlCell.Point.Column) ?? worksheet.FormatValue);
            }

            // Get the label of a cell in the totals row (xor with function). If the cell does not have the label,
            // return null and the writer writes the cell value. The lambdas capture the cell, so they
            // are in a separate method. The compiler allocates the closure for a captured parameter at
            // the start of the method, and WriteCell runs for each cell.
            static string? GetTableTotalLabel(XLCell xlCell)
            {
                var table = xlCell.Worksheet.Tables.First<XLTable>(t => t.AsRange().Contains(xlCell));
                var field = (XLTableField)table.Fields.First(f => f.Column.ColumnNumber() == xlCell.Address.ColumnNumber);
                return field.GetLabelOfTotalsCell();
            }
        }

        /// <summary>
        /// An array to convert data type for a formula cell. Key is <see cref="XLDataType"/>.
        /// It saves some performance through direct indexation instead of switch.
        /// </summary>
        private static readonly String?[] FormulaDataType =
        {
            null, // blank
            "b", // boolean
            null, // number, default value, no need to save type
            "str", // text, formula can only save this type, no inline or shared string
            "e", // error
            null, // datetime, saved as serialized date-time
            null // timespan, saved as serialized date-time
        };

        /// <summary>
        /// An array to convert data type for a cell that only contains a value. Key is <see cref="XLDataType"/>.
        /// It saves some performance through direct indexation instead of switch.
        /// </summary>
        private static readonly String?[] ValueDataType =
        {
            null, // blank
            "b", // boolean
            null, // number, default value, no need to save type
            "s", // text, the default is a shared string, but there also can be inline string depending on ShareString property
            "e", // error
            null, // datetime, saved as serialized date-time
            null // timespan, saved as serialized date-time
        };

        private static String? GetCellValueType(XLCell xlCell)
        {
            var dataType = xlCell.DataType;
            if (dataType == XLDataType.Text && !xlCell.ShareString)
                return "inlineStr";
            return ValueDataType[(int)dataType];
        }

        private static Int32 GetMaxColumn(XLWorksheet xlWorksheet)
        {
            var maxColumn = 0;

            if (!xlWorksheet.Internals.CellsCollection.IsEmpty)
            {
                maxColumn = xlWorksheet.Internals.CellsCollection.MaxColumnUsed;
            }

            if (xlWorksheet.Internals.ColumnsCollection.Count > 0)
            {
                var maxColCollection = xlWorksheet.Internals.ColumnsCollection.Keys.Max();
                if (maxColCollection > maxColumn)
                    maxColumn = maxColCollection;
            }

            return maxColumn;
        }
    }
}
