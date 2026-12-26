using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using ClosedXML.Excel.IO;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using SaveOptions = ClosedXML.Excel.SaveOptions;

namespace ClosedXML.Tests.Excel.Saving
{
    [TestFixture]
    public class SavingTests
    {
        [Test]
        [Issue("14")]
        public void Number_cell_value_is_same_after_save_and_load()
        {
            // The text in the sheet XML must parse back to the same double. Otherwise a value
            // that needs 16 or 17 significant digits changes when the workbook is saved.
            var values = new[]
            {
                0.1 + 0.2,
                1234567.123456789,
                9007199254740992d,
                1234567890123456d,
                0.1,
                -123.45,
            };

            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                for (var i = 0; i < values.Length; i++)
                    ws.Cell(i + 1, 1).Value = values[i];

                ws.Cell("B1").Value = 1234567890123456L;
                wb.SaveAs(ms);
            }

            ms.Position = 0;
            using (var wb = new XLWorkbook(ms))
            {
                var ws = wb.Worksheet(1);
                for (var i = 0; i < values.Length; i++)
                    Assert.AreEqual(values[i], ws.Cell(i + 1, 1).GetDouble());

                Assert.AreEqual(1234567890123456d, ws.Cell("B1").GetDouble());
            }

            ms.Position = 0;
            using var package = SpreadsheetDocument.Open(ms, false);
            using var sheetStream = package.WorkbookPart!.WorksheetParts.Single().GetStream();
            var sheetXml = XDocument.Load(sheetStream);
            var cellTexts = sheetXml
                .Descendants(XName.Get("v", OpenXmlConst.Main2006SsNs))
                .Select(v => v.Value)
                .ToArray();

            // A value that parses back at 15 significant digits keeps its short text.
            CollectionAssert.AreEquivalent(
                new[]
                {
                    "0.30000000000000004",
                    "1234567890123456",
                    "1234567.123456789",
                    "9007199254740992",
                    "1234567890123456",
                    "0.1",
                    "-123.45",
                },
                cellTexts);
        }

        [Test]
        public void BooleanValueSavesAsZeroOrOne()
        {
            // When a cell evaluates to a boolean value, the text in the XML has to be true/false (lowercase only) or 0/1
            TestHelper.CreateAndCompare(wb =>
            {
                var ws = wb.AddWorksheet();
                ws.FirstCell().FormulaA1 = "=TRUE";
            }, @"Other\Formulas\BooleanFormulaValues.xlsx", evaluateFormulae: true);
        }

        [Test]
        public void CanSaveEmptyFile()
        {
            using (var ms = new MemoryStream())
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet("Sheet1");
                wb.SaveAs(ms);
            }
        }

        [Test]
        public void CanSuccessfullySaveFileMultipleTimes()
        {
            using (var memoryStream = new MemoryStream())
            using (var wb = new XLWorkbook())
            {
                var sheet = wb.Worksheets.Add("TestSheet");

                // Comments might cause duplicate VmlDrawing Id's - ensure it's tested:
                sheet.Cell(1, 1).GetComment().AddText("abc");

                wb.SaveAs(memoryStream, validate: true);

                for (int i = 1; i <= 3; i++)
                {
                    sheet.Cell(i, 1).Value = "test" + i;
                    wb.SaveAs(memoryStream, validate: true);
                }
            }
        }

        [Test]
        public void CanEscape_xHHHH_Correctly()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet("Sheet1");
                    ws.FirstCell().Value = "Reserve_TT_A_BLOCAGE_CAG_x6904_2";
                    wb.SaveAs(ms);
                }

                ms.Seek(0, SeekOrigin.Begin);

                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.First();
                    Assert.AreEqual("Reserve_TT_A_BLOCAGE_CAG_x6904_2", ws.FirstCell().Value);
                }
            }
        }

        [Test]
        public void CanSaveFileMultipleTimesAfterDeletingWorksheet()
        {
            // https://github.com/ClosedXML/ClosedXML/issues/435

            using (var ms = new MemoryStream())
            {
                using (XLWorkbook book1 = new XLWorkbook())
                {
                    book1.AddWorksheet("sheet1");
                    book1.AddWorksheet("sheet2");

                    book1.SaveAs(ms);
                }
                ms.Position = 0;

                using (XLWorkbook book2 = new XLWorkbook(ms))
                {
                    var ws = book2.Worksheet(1);
                    Assert.AreEqual("sheet1", ws.Name);
                    ws.Delete();
                    book2.Save();
                    book2.Save();
                }
            }
        }

        [Test]
        public void CanSaveAndValidateFileInAnotherCulture()
        {
            string[] cultures = new string[] { "it", "de-AT" };

            foreach (var culture in cultures)
            {
                Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(culture);

                using (var wb = new XLWorkbook())
                {
                    var memoryStream = new MemoryStream();
                    var ws = wb.Worksheets.Add("Sheet1");

                    wb.SaveAs(memoryStream, true);
                }
            }
        }

        [Test]
        public void NotSaveCachedValueWhenFlagIsFalse()
        {
            using (var ms = new MemoryStream())
            {
                using (XLWorkbook book1 = new XLWorkbook())
                {
                    var sheet = book1.AddWorksheet("sheet1");
                    sheet.Cell("A1").Value = 123;
                    sheet.Cell("A2").FormulaA1 = "A1*10";
                    book1.RecalculateAllFormulas();
                    var options = new SaveOptions { EvaluateFormulasBeforeSaving = false };

                    book1.SaveAs(ms, options);
                }
                ms.Position = 0;

                using (XLWorkbook book2 = new XLWorkbook(ms))
                {
                    var ws = book2.Worksheet(1);

                    Assert.AreEqual(Blank.Value, ws.Cell("A2").CachedValue);
                }
            }
        }

        [Test]
        public void SaveCachedValueWhenFlagIsTrue()
        {
            using (var ms = new MemoryStream())
            {
                using (XLWorkbook book1 = new XLWorkbook())
                {
                    var sheet = book1.AddWorksheet("sheet1");
                    sheet.Cell("A1").Value = 123;
                    sheet.Cell("A2").FormulaA1 = "A1*10";
                    sheet.Cell("A3").FormulaA1 = "TEXT(A2, \"# ###\")";
                    var options = new SaveOptions { EvaluateFormulasBeforeSaving = true };

                    book1.SaveAs(ms, options);
                }
                ms.Position = 0;

                using (XLWorkbook book2 = new XLWorkbook(ms))
                {
                    var ws = book2.Worksheet(1);

                    Assert.AreEqual(1230, ws.Cell("A2").CachedValue);

                    Assert.AreEqual("1 230", ws.Cell("A3").CachedValue);
                }
            }
        }

        [Test]
        public void CanSaveAsCopyReadOnlyFile()
        {
            using (var original = new TemporaryFile())
            {
                try
                {
                    using (var copy = new TemporaryFile())
                    {
                        // Arrange
                        using (var wb = new XLWorkbook())
                        {
                            var sheet = wb.Worksheets.Add("TestSheet");
                            wb.SaveAs(original.Path);
                        }
                        File.SetAttributes(original.Path, FileAttributes.ReadOnly);

                        // Act
                        using (var wb = new XLWorkbook(original.Path))
                        {
                            wb.SaveAs(copy.Path);
                        }

                        // Assert
                        Assert.IsTrue(File.Exists(copy.Path));
                        Assert.IsFalse(File.GetAttributes(copy.Path).HasFlag(FileAttributes.ReadOnly));
                    }
                }
                finally
                {
                    // Tear down
                    File.SetAttributes(original.Path, FileAttributes.Normal);
                }
            }
        }

        [Test]
        public void CanSaveAsOverwriteExistingFile()
        {
            using (var existing = new TemporaryFile())
            {
                // Arrange
                File.WriteAllText(existing.Path, "");

                // Act
                using (var wb = new XLWorkbook())
                {
                    var sheet = wb.Worksheets.Add("TestSheet");
                    wb.SaveAs(existing.Path);
                }

                // Assert
                Assert.IsTrue(File.Exists(existing.Path));
                Assert.Greater(new FileInfo(existing.Path).Length, 0);
            }
        }

        [Test]
        public void CannotSaveAsOverwriteExistingReadOnlyFile()
        {
            using (var existing = new TemporaryFile())
            {
                try
                {
                    // Arrange
                    File.WriteAllText(existing.Path, "");
                    File.SetAttributes(existing.Path, FileAttributes.ReadOnly);

                    // Act
                    TestDelegate saveAs = () =>
                    {
                        using (var wb = new XLWorkbook())
                        {
                            var sheet = wb.Worksheets.Add("TestSheet");
                            wb.SaveAs(existing.Path);
                        }
                    };

                    // Assert
                    Assert.Throws(typeof(UnauthorizedAccessException), saveAs);
                }
                finally
                {
                    // Tear down
                    File.SetAttributes(existing.Path, FileAttributes.Normal);
                }
            }
        }

        [Test]
        public void PageBreaksDontDuplicateAtSaving()
        {
            // https://github.com/ClosedXML/ClosedXML/issues/666

            using (var ms = new MemoryStream())
            {
                using (var wb1 = new XLWorkbook())
                {
                    var ws = wb1.Worksheets.Add("Page Breaks");
                    ws.PageSetup.PrintAreas.Add("A1:D5");
                    ws.PageSetup.AddHorizontalPageBreak(2);
                    ws.PageSetup.AddVerticalPageBreak(2);
                    wb1.SaveAs(ms);
                    wb1.Save();
                }
                using (var wb2 = new XLWorkbook(ms))
                {
                    var ws = wb2.Worksheets.First();

                    Assert.AreEqual(1, ws.PageSetup.ColumnBreaks.Count);
                    Assert.AreEqual(1, ws.PageSetup.RowBreaks.Count);
                }
            }
        }

        [Test]
        public void CanSaveFileWithPictureAndComment()
        {
            using (var ms = new MemoryStream())
            using (var wb = new XLWorkbook())
            using (var imageStream = Assembly.GetAssembly(typeof(ClosedXML.Examples.BasicTable)).GetManifestResourceStream("ClosedXML.Examples.Resources.SampleImage.jpg"))
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("D4").Value = "Hello world.";

                ws.AddPicture(imageStream, "MyPicture")
                    .WithPlacement(XLPicturePlacement.FreeFloating)
                    .MoveTo(50, 50)
                    .WithSize(200, 200);

                ws.Cell("D4").GetComment().SetVisible().AddText("This is a comment");

                wb.SaveAs(ms);
            }
        }

        [Test]
        public void PreserveChartsWhenSaving()
        {
            TestHelper.LoadSaveAndCompare(
                @"Other\Charts\PreserveCharts\inputfile.xlsx",
                @"Other\Charts\PreserveCharts\outputfile.xlsx");
        }

        [Test]
        public void DeletingAllPicturesRemovesDrawingPart()
        {
            TestHelper.LoadModifyAndCompare(
                @"Examples\ImageHandling\ImageAnchors.xlsx",
                wb =>
                {
                    foreach (var ws in wb.Worksheets)
                    {
                        var pictureNames = ws.Pictures.Select(pic => pic.Name).ToArray();
                        foreach (var name in pictureNames)
                            ws.Pictures.Delete(name);
                    }
                },
                @"Other\Drawings\NoDrawings\outputfile.xlsx");
        }

        [Test]
        [TestCase("xlsx", SpreadsheetDocumentType.Workbook)]
        [TestCase("xlsm", SpreadsheetDocumentType.MacroEnabledWorkbook)]
        [TestCase("xltx", SpreadsheetDocumentType.Template)]
        [TestCase("xltm", SpreadsheetDocumentType.MacroEnabledTemplate)]
        [TestCase("XLSX", SpreadsheetDocumentType.Workbook)]
        [TestCase("XlSm", SpreadsheetDocumentType.MacroEnabledWorkbook)]
        [TestCase("XLTX", SpreadsheetDocumentType.Template)]
        [TestCase("xltM", SpreadsheetDocumentType.MacroEnabledTemplate)]
        public void SavesAsProperSpreadsheetDocumentType(string extension, SpreadsheetDocumentType expectedType)
        {
            using (var tf = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), extension)))
            {
                using (var wb = new XLWorkbook())
                {
                    wb.Worksheets.Add("Sheet1");
                    wb.SaveAs(tf.Path);
                }

                using (var package = SpreadsheetDocument.Open(tf.Path, false))
                {
                    Assert.AreEqual(expectedType, package.DocumentType);
                }
            }
        }

        [Test]
        public void CanSaveTemplateAsWorkbook()
        {
            // See #1375
            using (var template = new TemporaryFile(Path.ChangeExtension(Path.GetTempFileName(), "xltx")))
            using (var workbook = new TemporaryFile())
            {
                using (var wb = new XLWorkbook())
                {
                    wb.AddWorksheet();
                    wb.SaveAs(template.Path);
                }
                using (var wb = new XLWorkbook(template.Path))
                {
                    wb.SaveAs(workbook.Path);
                }
                using (var package = SpreadsheetDocument.Open(workbook.Path, false))
                {
                    Assert.AreEqual(SpreadsheetDocumentType.Workbook, package.DocumentType);
                }
            }
        }

        [Test]
        public void SaveAsWithNoExtensionFails()
        {
            using (var tf = new TemporaryFile("FileWithNoExtension"))
            using (var wb = new XLWorkbook())
            {
                wb.Worksheets.Add("Sheet1");
                TestDelegate action = () => wb.SaveAs(tf.Path);

                Assert.Throws<ArgumentException>(action);
            }
        }

        [Test]
        public void SaveAsWithUnsupportedExtensionFails()
        {
            using (var tf = new TemporaryFile("FileWithBadExtension.BAD"))
            using (var wb = new XLWorkbook())
            {
                wb.Worksheets.Add("Sheet1");
                TestDelegate action = () => wb.SaveAs(tf.Path);

                var ex = Assert.Throws<ArgumentException>(action)!;
                StringAssert.StartsWith("Extension 'bad' is not supported.", ex.Message);
            }
        }

        [Test]
        public void SaveCellValueWithLeadingQuotationMarkCorrectly()
        {
            var formulaValue = "=IF(TRUE, 1, 0)";
            var quotedFormulaValue = '\'' + formulaValue;
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet("Sheet1");
                    var cell = ws.FirstCell();
                    cell.SetValue(quotedFormulaValue);
                    Assert.IsFalse(cell.HasFormula);
                    Assert.AreEqual(formulaValue, cell.Value);
                    Assert.AreEqual(XLDataType.Text, cell.DataType);
                    Assert.True(cell.Style.IncludeQuotePrefix);

                    wb.SaveAs(ms);
                }

                ms.Seek(0, SeekOrigin.Begin);

                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.First();
                    var cell = ws.FirstCell();
                    Assert.IsFalse(cell.HasFormula);
                    Assert.IsFalse(cell.HasFormula);
                    Assert.AreEqual(formulaValue, cell.Value);
                    Assert.AreEqual(XLDataType.Text, cell.DataType);
                    Assert.True(cell.Style.IncludeQuotePrefix);
                }
            }
        }

        [Test]
        public void PreserveHeightOfEmptyRowsOnSaving()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet("Sheet1");
                    ws.RowHeight = 50;
                    ws.Row(2).Height = 0;
                    ws.Row(3).Height = 20;
                    ws.Row(4).Height = 100;

                    ws.CopyTo("Sheet2");
                    wb.SaveAs(ms);
                }

                ms.Seek(0, SeekOrigin.Begin);

                using (var wb = new XLWorkbook(ms))
                {
                    foreach (var sheetName in new[] { "Sheet1", "Sheet2" })
                    {
                        var ws = wb.Worksheet(sheetName);

                        Assert.AreEqual(50, ws.Row(1).Height);
                        Assert.AreEqual(0, ws.Row(2).Height);
                        Assert.AreEqual(20, ws.Row(3).Height);
                        Assert.AreEqual(100, ws.Row(4).Height);
                    }
                }
            }
        }

        [Test]
        public void PreserveWidthOfEmptyColumnsOnSaving()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet("Sheet1");
                    ws.Column(2).Width = 0;
                    ws.Column(3).Width = 20;
                    ws.Column(4).Width = 100;

                    ws.CopyTo("Sheet2");
                    wb.SaveAs(ms);
                }

                ms.Seek(0, SeekOrigin.Begin);

                using (var wb = new XLWorkbook(ms))
                {
                    foreach (var sheetName in new[] { "Sheet1", "Sheet2" })
                    {
                        var ws = wb.Worksheet(sheetName);

                        Assert.AreEqual(ws.ColumnWidth, ws.Column(1).Width);
                        Assert.AreEqual(0, ws.Column(2).Width);
                        Assert.AreEqual(20, ws.Column(3).Width);
                        Assert.AreEqual(100, ws.Column(4).Width);
                    }
                }
            }
        }

        [Test]
        public void PreserveAlignmentOnSaving()
        {
            using (var input = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\HorizontalAlignment.xlsx")))
            using (var output = new MemoryStream())
            {
                using (var wb = new XLWorkbook(input))
                {
                    wb.SaveAs(output);
                }

                using (var wb = new XLWorkbook(output))
                {
                    Assert.AreEqual(XLAlignmentHorizontalValues.Center, wb.Worksheets.First().Cell("B1").Style.Alignment.Horizontal);
                }
            }
        }

        [Test]
        public void PreserveMultipleColorScalesOnSaving()
        {
            using (var output = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var sheet = wb.Worksheets.Add("test");
                    sheet.Column(1).AddConditionalFormat().ColorScale().LowestValue(XLColor.Red)
                        .HighestValue(XLColor.Green);

                    sheet.Column(2).AddConditionalFormat().ColorScale().LowestValue(XLColor.Alizarin)
                        .HighestValue(XLColor.Blue);

                    wb.SaveAs(output);
                }

                using (var wb = new XLWorkbook(output))
                {
                    var sheet = wb.Worksheets.First();
                    var cf = sheet.ConditionalFormats
                        .OrderBy(x => x.Range.RangeAddress.FirstAddress.ColumnNumber)
                        .ToArray();
                    Assert.AreEqual(2, cf.Length);
                    Assert.AreEqual(XLConditionalFormatType.ColorScale, cf[0].ConditionalFormatType);
                    Assert.AreEqual(XLColor.Red, cf[0].Colors[1]);
                    Assert.AreEqual(XLCFContentType.Minimum, cf[0].ContentTypes[1]);
                    Assert.AreEqual(XLColor.Green, cf[0].Colors[2]);
                    Assert.AreEqual(XLCFContentType.Maximum, cf[0].ContentTypes[2]);
                    Assert.AreEqual(XLConditionalFormatType.ColorScale, cf[1].ConditionalFormatType);
                    Assert.AreEqual(XLColor.Alizarin, cf[1].Colors[1]);
                    Assert.AreEqual(XLCFContentType.Minimum, cf[1].ContentTypes[1]);
                    Assert.AreEqual(XLColor.Blue, cf[1].Colors[2]);
                    Assert.AreEqual(XLCFContentType.Maximum, cf[1].ContentTypes[2]);
                }
            }
        }

        [Test]
        public void RemoveExistingInlineStringsIfRequired()
        {
            TestHelper.LoadModifyAndCompare(
                @"Other\InlineStrings\inputfile.xlsx",
                wb =>
                {
                    var ws = wb.Worksheet(1);

                    var numericCells = ws.CellsUsed(c => double.TryParse(c.GetString(), out double _));
                    var textCells = ws.CellsUsed(c => !double.TryParse(c.GetString(), out double _));

                    foreach (var cell in numericCells)
                    {
                        cell.Clear(XLClearOptions.AllFormats);
                        Assert.True(cell.Value.TryConvert(out double val, CultureInfo.CurrentCulture));
                        cell.Value = val;
                    }

                    foreach (var cell in textCells)
                    {
                        cell.ShareString = true;
                    }
                },
                @"Other\InlineStrings\outputfile.xlsx");
        }

        [Test]
        public void CanSaveFileWithEmptyFill()
        {
            using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\EmptyFill.xlsx")))
            using (var wb = new XLWorkbook(stream))
            using (var ms = new MemoryStream())
            {
                Assert.DoesNotThrow(() => wb.SaveAs(ms, false));
            }
        }

        [Test]
        public void CanSaveSingleRowAutoFilter()
        {
            using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\SingleRowAutoFilter.xlsx")))
            using (var wb = new XLWorkbook(stream))
            using (var ms = new MemoryStream())
            {
                Assert.DoesNotThrow(() => wb.SaveAs(ms, false));
            }
        }

        [Test]
        public void PivotTableWithVeryLongField()
        {
            TestHelper.CreateAndCompare(() =>
            {
                var wb = new XLWorkbook();
                var ws = wb.AddWorksheet();

                var longText = string.Join(" ", Enumerable.Range(0, 40).Select(i => "1234567890"));

                var data = new[]
                {
                    new { Col1 = longText, Col2 = 2}
                };

                var table = ws.FirstCell().InsertTable(data);

                var pvtSheet = wb.AddWorksheet("pvt");

                var pvt = table.CreatePivotTable(pvtSheet.FirstCell(), "PivotTable1");
                pvt.RowLabels.Add("Col1");

                return wb;
            }, @"Other\PivotTableReferenceFiles\LongText\outputfile.xlsx");
        }

        [Test]
        public void Pivot_table_cf_dxf_is_saved()
        {
            // Issue #2075: Pivot table conditional format wasn't saved.
            TestHelper.LoadSaveAndAssert(
                @"Other\PivotTable\Save\Pivot_table_conditional_format.xlsx",
                "/xl/worksheets/sheet1.xml",
                sheet =>
                {
                    var conditionalFormatting = sheet.Descendants(XName.Get("conditionalFormatting", OpenXmlConst.Main2006SsNs));
                    Assert.That(conditionalFormatting, new MatchesXmlConstraint(
                        $"""
                         <conditionalFormatting xmlns="{OpenXmlConst.Main2006SsNs}"
                                                pivot="1"
                                                sqref="G2:G3">
                           <cfRule type="cellIs"
                                    dxfId="0"
                                    priority="1"
                                    operator="greaterThan">
                             <formula>10</formula>
                           </cfRule>
                         </conditionalFormatting>
                         """));
                },
                "/xl/styles.xml",
                styles =>
                {
                    var dxfs = styles.Descendants(XName.Get("dxfs", OpenXmlConst.Main2006SsNs));
                    Assert.That(dxfs, new MatchesXmlConstraint(
                        $"""
                         <dxfs count="1" xmlns="{OpenXmlConst.Main2006SsNs}">
                           <dxf>
                             <fill>
                               <patternFill patternType="solid">
                                 <bgColor rgb="FF000000"/>
                               </patternFill>
                             </fill>
                           </dxf>
                         </dxfs>
                         """));
                });
        }

        [Test]
        public void CanSaveFileWithVml_NoComments()
        {
            //See #1285
            using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\FileWithButton.xlsm")))
            using (var wb = new XLWorkbook(stream))
            using (var ms = new MemoryStream())
            {
                Assert.DoesNotThrow(() => wb.SaveAs(ms));
            }
        }

        [Test]
        public void CanEnableWorkbookFilterPrivacyAndSaveInWorkbook()
        {
            using var ms = new MemoryStream();

            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet();
                wb.SaveAs(ms, new SaveOptions { FilterPrivacy = true });
            }

            ms.Seek(0, SeekOrigin.Begin);

            using (var wb = SpreadsheetDocument.Open(ms, false))
            {
                Assert.IsTrue(wb.WorkbookPart.Workbook.WorkbookProperties.FilterPrivacy);
            }
        }

        [Test]
        public void WorkbookFilterPrivacyIsNotSetByDefault()
        {
            using var ms = new MemoryStream();

            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet();
                wb.SaveAs(ms);
            }

            ms.Seek(0, SeekOrigin.Begin);

            using (var wb = SpreadsheetDocument.Open(ms, false))
            {
                Assert.IsNull(wb.WorkbookPart.Workbook.WorkbookProperties.FilterPrivacy);
            }
        }

        [Test]
        public void WorkbookFilterPrivacyIsReadCorrectly()
        {
            using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"TryToLoad\FilterPrivacyEnabledWorkbook.xlsx")))
            using (var wb = SpreadsheetDocument.Open(stream, false))
            {
                Assert.IsTrue(wb.WorkbookPart.Workbook.WorkbookProperties.FilterPrivacy);
            }
        }

        [Test]
        public void CanSaveAsWithDataValidationAfterInsertFirstRowsAboveAndInsertFirstColumnsBefore()
        {
            using (var wb = new XLWorkbook())
            using (var ms = new MemoryStream())
            {
                var ws = wb.AddWorksheet("WithDataValidation");
                ws.Range("B4:B4").CreateDataValidation().WholeNumber.Between(0, 1);

                ws.Row(1).InsertRowsAbove(1);
                var dv = ws.DataValidations.ToArray();
                Assert.AreEqual(1, dv.Length);
                Assert.AreEqual("B5:B5", dv[0].Ranges.Single().RangeAddress.ToString());

                Assert.DoesNotThrow(() => wb.SaveAs(ms));

                ws.Column(1).InsertColumnsBefore(1);
                dv = ws.DataValidations.ToArray();
                Assert.AreEqual(1, dv.Length);
                Assert.AreEqual("C5:C5", dv[0].Ranges.Single().RangeAddress.ToString());

                Assert.DoesNotThrow(() => wb.SaveAs(ms));
            }
        }

        // https://github.com/ClosedXML/ClosedXML/issues/1606
        [Test]
        public void CanSaveGSheetsFileWithNewComment()
        {
            using var ms = new MemoryStream();
            using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\GoogleSheets\file1.xlsx"));
            using var wb = new XLWorkbook(stream);
            var ws = wb.Worksheets.First();
            ws.Cell(1, 1).CreateComment().AddText("Test");
            Assert.DoesNotThrow(() => wb.SaveAs(ms));
        }

        [Test]
        public void CanSaveFileToDefaultDirectory()
        {
            var filename = $"test-{Guid.NewGuid()}.xlsx";
            try
            {
                using var wb = new XLWorkbook();
                wb.AddWorksheet().FirstCell().SetValue("Hello, world!");
                Assert.DoesNotThrow(() => wb.SaveAs(filename));
            }
            finally
            {
                File.Delete(filename);
            }
        }

        [Test]
        public void CanAddNewPartsInWorkbookWithDuplicateRelIds()
        {
            // Both Sheet1 and drawing have same relIds: rId2
            // We can add a new worksheet even when there are parts with same relId
            TestHelper.LoadModifyAndCompare(
                @"Other\Parts\MultiplePartsHaveNonUniqueRelId-input.xlsx",
                wb => wb.AddWorksheet(),
                @"Other\Parts\MultiplePartsHaveNonUniqueRelId-output.xlsx");
        }

        [Test]
        public void WorksheetWithDrawingCanBeModified()
        {
            // Issue 2080: Drawing was loading the workbook DOM from the worksheet part and
            // the OpenXML SDK was ignoring worksheet changes saved through streaming, but used
            // the eager loaded DOM instead.
            // ClosedXML does not load shapes, but the save keeps the drawing part that holds the shape.
            TestHelper.LoadModifyAndCompare(
                @"Other\Parts\WorksheetWithDrawingCanBeModified-input.xlsx",
                wb =>
                {
                    var ws = wb.Worksheets.Single();
                    ws.Cell("A1").Value = "B";
                },
                @"Other\Parts\WorksheetWithDrawingCanBeModified-output.xlsx");
        }

        [Test]
        public void CorrectlySaveValidationWithSheetReference()
        {
            // When validation with sheet reference loading was first implemented, there was a
            // disconnect between where those validations were being loaded from and where they
            // were being saved to. This led to exceptions being thrown when these validations
            // were loaded/saved multiple times, so this test makes sure that the fix for that
            // issue continues to work by forcing multiple load/save cycles.

            var filename1 = $"test-{Guid.NewGuid()}.xlsx";
            var filename2 = $"test-{Guid.NewGuid()}.xlsx";
            try
            {
                var path = TestHelper.GetResourcePath(@"TryToLoad\ValidationWithSheetReference.xlsx");
                using var stream = TestHelper.GetStreamFromResource(path);

                using var originalWorkbook = new XLWorkbook(stream);
                Assert.DoesNotThrow(() => originalWorkbook.SaveAs(filename1));

                using var workbook1 = new XLWorkbook(filename1);
                Assert.DoesNotThrow(() => workbook1.SaveAs(filename2));

                using var workbook2 = new XLWorkbook(filename2);
                var ws = workbook2.Worksheet("UI Sheet");
                var B2 = ws.Cell("B2");
                Assert.AreEqual(XLAllowedValues.List, B2.GetDataValidation().AllowedValues);
                Assert.AreEqual("$E$1:$E$4", B2.GetDataValidation().Value);
                var A2 = ws.Cell("A2");
                Assert.AreEqual(XLAllowedValues.List, A2.GetDataValidation().AllowedValues);
                Assert.AreEqual("ValuesSheet!$A$1:$A$4", A2.GetDataValidation().Value);
            }
            finally
            {
                File.Delete(filename1);
                File.Delete(filename2);
            }
        }

        [Test]
        public void FormControlsArePreserved()
        {
            // The sheet contains three form controls: two radio buttons and group box.
            // Form controls are rather complex and this test ensures that the saved
            // file still has VML part (that is the source of truth), drawing part
            // (likely a replacement in a decade or two) and three control parts.
            //
            // Also check that custom text of the form controls is preserved (stored in VML).
            TestHelper.LoadSaveAndCompare(
                @"Other\Shapes\sheet-with-form-controls-input.xlsx",
                @"Other\Shapes\sheet-with-form-controls-output.xlsx");
        }

        [Test]
        [Issue("71")]
        public void Save_of_a_new_workbook_to_a_write_only_stream_writes_the_workbook()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "new";
            var target = new WriteOnlyStream();

            wb.SaveAs(target);

            AssertA1(target, "new");
        }

        [Test]
        [Issue("71")]
        public void Save_of_a_workbook_loaded_from_a_file_to_a_write_only_stream_writes_the_workbook()
        {
            using var file = new TemporaryFile();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(file.Path);
            }

            using var wb = new XLWorkbook(file.Path);
            wb.Worksheet("Sheet1").Cell("A1").Value = "file";
            var target = new WriteOnlyStream();

            wb.SaveAs(target);

            AssertA1(target, "file");
        }

        [Test]
        [Issue("71")]
        public void Save_of_a_workbook_loaded_from_a_stream_to_a_write_only_stream_writes_the_workbook()
        {
            using var source = new MemoryStream();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(source);
            }

            using var wb = new XLWorkbook(source);
            wb.Worksheet("Sheet1").Cell("A1").Value = "stream";
            var target = new WriteOnlyStream();

            wb.SaveAs(target);

            AssertA1(target, "stream");
        }

        [Test]
        [Issue("71")]
        public void Save_to_a_write_only_stream_keeps_the_target_of_save()
        {
            using var source = new MemoryStream();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(source);
            }

            using var wb = new XLWorkbook(source);
            wb.Worksheet("Sheet1").Cell("A1").Value = "first";
            wb.SaveAs(new WriteOnlyStream());

            wb.Worksheet("Sheet1").Cell("A1").Value = "second";
            var target = new WriteOnlyStream();
            wb.SaveAs(target);
            AssertA1(target, "second");

            wb.Save();
            using var saved = new XLWorkbook(source);
            Assert.AreEqual("second", saved.Worksheet("Sheet1").Cell("A1").GetText());
        }

        [Test]
        [Issue("86")]
        public void Dispose_of_the_stream_after_a_save_does_not_stop_the_next_save()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "first";
            using (var first = new MemoryStream())
                wb.SaveAs(first);

            wb.Worksheet("Sheet1").Cell("A1").Value = "second";
            using var second = new MemoryStream();
            wb.SaveAs(second);

            AssertA1(second, "second");
        }

        [Test]
        [Issue("86")]
        public void Save_after_a_save_to_a_stream_writes_the_full_workbook_to_the_stream()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "first";
            using var target = new MemoryStream();
            wb.SaveAs(target);

            wb.Worksheet("Sheet1").Cell("A1").Value = "second";
            wb.Save();

            AssertA1(target, "second");
        }

        [Test]
        [Issue("86")]
        public void Save_to_the_same_stream_two_times_replaces_the_workbook()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "first";
            using var target = new MemoryStream();
            wb.SaveAs(target);

            wb.Worksheet("Sheet1").Cell("A1").Value = "second";
            wb.SaveAs(target);

            AssertA1(target, "second");
        }

        [Test]
        [Issue("86")]
        public void Save_to_a_stream_does_not_change_the_loaded_file()
        {
            using var file = new TemporaryFile();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(file.Path);
            }

            using var wb = new XLWorkbook(file.Path);
            wb.Worksheet("Sheet1").Cell("A1").Value = "new";
            using (var target = new MemoryStream())
                wb.SaveAs(target);

            using var saved = new XLWorkbook(file.Path);
            Assert.AreEqual("old", saved.Worksheet("Sheet1").Cell("A1").GetText());
        }

        [Test]
        [Issue("86")]
        public void Save_to_the_loaded_stream_changes_the_loaded_stream()
        {
            using var source = new MemoryStream();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(source);
            }

            using var wb = new XLWorkbook(source);
            wb.Worksheet("Sheet1").Cell("A1").Value = "new";
            wb.SaveAs(source);
            wb.Worksheet("Sheet1").Cell("A1").Value = "newer";
            wb.Save();

            AssertA1(source, "newer");
        }

        [Test]
        [Issue("100")]
        public void Save_after_a_save_of_a_new_pivot_table_to_a_write_only_stream_writes_the_workbook()
        {
            using var wb = new XLWorkbook();
            AddPivotTable(wb);
            wb.SaveAs(new WriteOnlyStream());

            var target = new WriteOnlyStream();
            wb.SaveAs(target);

            using var written = target.GetWrittenBytes();
            using var saved = new XLWorkbook(written);
            Assert.AreEqual(1, saved.Worksheet("Pivot").PivotTables.Count());
        }

        [Test]
        [Issue("100")]
        public void Save_after_a_save_to_a_write_only_stream_writes_to_the_loaded_file()
        {
            using var file = new TemporaryFile();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Data");
                original.SaveAs(file.Path);
            }

            using (var wb = new XLWorkbook(file.Path))
            {
                AddPivotTable(wb);
                wb.SaveAs(new WriteOnlyStream());
                wb.Save();
                wb.Save();
            }

            using var saved = new XLWorkbook(file.Path);
            Assert.AreEqual(1, saved.Worksheet("Pivot").PivotTables.Count());
        }

        [Test]
        [Issue("100")]
        public async Task Save_after_an_async_save_to_a_write_only_stream_writes_to_the_loaded_stream()
        {
            using var source = new MemoryStream();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Data");
                original.SaveAs(source);
            }

            using (var wb = new XLWorkbook(source))
            {
                AddPivotTable(wb);
                await wb.SaveAsAsync(new WriteOnlyStream { AllowSynchronousIO = false });
                wb.Save();
            }

            using var saved = new XLWorkbook(source);
            Assert.AreEqual(1, saved.Worksheet("Pivot").PivotTables.Count());
        }

        [TestCase(".xlsm", SpreadsheetDocumentType.MacroEnabledWorkbook)]
        [TestCase(".xltx", SpreadsheetDocumentType.Template)]
        [Issue("100")]
        public void Save_to_a_file_after_a_save_to_a_stream_uses_the_document_type_of_the_extension(string extension, SpreadsheetDocumentType expected)
        {
            using var file = new TemporaryFile(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension));
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet("Sheet1");
                wb.SaveAs(new WriteOnlyStream());
                wb.SaveAs(file.Path);
            }

            using var document = SpreadsheetDocument.Open(file.Path, false);
            Assert.AreEqual(expected, document.DocumentType);
        }

        [Test]
        [Issue("86")]
        public void Save_to_a_stream_with_longer_data_removes_the_old_data()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "new";
            using var target = new MemoryStream();
            target.Write(new byte[1_000_000]);
            target.Position = 0;

            wb.SaveAs(target);

            Assert.AreEqual(target.Position, target.Length);
            AssertA1(target, "new");
        }

        [Test]
        [Issue("100")]
        public void Save_of_a_new_workbook_after_a_save_to_a_write_only_stream_throws()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1");
            wb.SaveAs(new WriteOnlyStream());

            Assert.Throws<InvalidOperationException>(() => wb.Save());
        }

        private static void AddPivotTable(XLWorkbook wb)
        {
            var data = wb.Worksheets.TryGetWorksheet("Data", out var existing) ? existing : wb.AddWorksheet("Data");
            data.Cell("A1").Value = "Name";
            data.Cell("B1").Value = "Quantity";
            data.Cell("A2").Value = "a";
            data.Cell("B2").Value = 1;
            data.Cell("A3").Value = "b";
            data.Cell("B3").Value = 2;
            var table = data.Range("A1:B3").CreateTable("Sales");

            var pivotSheet = wb.AddWorksheet("Pivot");
            var pivotTable = pivotSheet.PivotTables.Add("PivotTable", pivotSheet.Cell("A1"), table);
            pivotTable.RowLabels.Add("Name");
            pivotTable.Values.Add("Quantity");
        }

        private static void AssertA1(MemoryStream target, string expected)
        {
            target.Position = 0;
            using var wb = new XLWorkbook(target);
            Assert.AreEqual(expected, wb.Worksheet("Sheet1").Cell("A1").GetText());
        }

        private static void AssertA1(WriteOnlyStream target, string expected)
        {
            using var written = target.GetWrittenBytes();
            using var wb = new XLWorkbook(written);
            Assert.AreEqual(expected, wb.Worksheet("Sheet1").Cell("A1").GetText());
        }

        [Test]
        [Issue("72")]
        public async Task SaveAsAsync_of_a_new_workbook_to_a_stream_without_synchronous_writes_writes_the_workbook()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "new";
            var target = new WriteOnlyStream { AllowSynchronousIO = false };

            await wb.SaveAsAsync(target);

            AssertA1(target, "new");
        }

        [Test]
        [Issue("72")]
        public async Task SaveAsAsync_of_a_loaded_workbook_to_a_stream_without_synchronous_writes_writes_the_workbook()
        {
            using var source = new MemoryStream();
            using (var original = new XLWorkbook())
            {
                original.AddWorksheet("Sheet1").Cell("A1").Value = "old";
                original.SaveAs(source);
            }

            using var wb = new XLWorkbook(source);
            wb.Worksheet("Sheet1").Cell("A1").Value = "stream";
            var target = new WriteOnlyStream { AllowSynchronousIO = false };

            await wb.SaveAsAsync(target, new SaveOptions { ValidatePackage = true });

            AssertA1(target, "stream");
        }

        [Test]
        [Issue("72")]
        public async Task SaveAsAsync_to_a_seekable_stream_makes_the_stream_the_source_of_the_workbook()
        {
            using var target = new MemoryStream();
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1").Cell("A1").Value = "first";

            await wb.SaveAsAsync(target);
            wb.Worksheet("Sheet1").Cell("A1").Value = "second";
            wb.Save();

            using var saved = new XLWorkbook(target);
            Assert.AreEqual("second", saved.Worksheet("Sheet1").Cell("A1").GetText());
        }

        [Test]
        [Issue("72")]
        public async Task SaveAsAsync_with_a_canceled_token_writes_nothing()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1");
            var target = new WriteOnlyStream { AllowSynchronousIO = false };

            await Assert.ThatAsync(() => wb.SaveAsAsync(target, cancellationToken: new CancellationToken(true)), Throws.InstanceOf<OperationCanceledException>());
            Assert.AreEqual(0, target.GetWrittenBytes().Length);
        }

        [Test]
        [Issue("72")]
        public async Task SaveAsAsync_to_null_throws()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Sheet1");

            await Assert.ThatAsync(() => wb.SaveAsAsync(null!), Throws.ArgumentNullException);
        }

        [Test]
        [Issue("77")]
        public void Save_writes_merged_cells_and_sequences_of_references()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Range("B2:C3").Merge();
                ws.Range("5:6").Merge();
                var conditionalFormat = ws.Range("D8:D9").AddConditionalFormat();
                conditionalFormat.WhenEquals(1).Fill.SetBackgroundColor(XLColor.Red);
                conditionalFormat.Ranges = ws.Ranges("D8:D9,F8:F9");
                ws.Ranges("H8:H9,J8").CreateDataValidation().WholeNumber.Between(1, 5);
                wb.SaveAs(ms);
            }

            using var package = SpreadsheetDocument.Open(ms, false);
            var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var mergedCells = worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.MergeCell>()
                .Select(m => m.Reference!.Value)
                .OrderBy(r => r)
                .ToArray();
            var conditionalFormatting = worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting>().Single();
            var dataValidation = worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.DataValidation>().Single();

            CollectionAssert.AreEqual(new[] { "A5:XFD6", "B2:C3" }, mergedCells);
            Assert.AreEqual("D8:D9 F8:F9", conditionalFormatting.SequenceOfReferences!.InnerText);
            Assert.AreEqual("H8:H9 J8:J8", dataValidation.SequenceOfReferences!.InnerText);
        }

        [TestCase("a\rb")]
        [TestCase("a_x0041_")]
        [TestCase("b_x005F_x000D_")]
        [TestCase("_x0041__x0042_")]
        [TestCase("_x0041\r")]
        [TestCase("\u0001x", TestName = "{m}(U+0001 x)")]
        [TestCase("x\uFFFEy", TestName = "{m}(x U+FFFE y)")]
        [Issue("96")]
        public void Save_and_load_keep_the_cell_text(string text)
        {
            var loaded = SaveAndLoad(wb =>
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").Value = text;

                ws.Cell("A2").Value = text;
                ws.Cell("A2").ShareString = false;

                ws.Cell("A3").CreateRichText().AddText(text).SetBold().AddText(text);
                ws.Cell("A3").ShareString = false;

                ws.Cell("A4").CreateRichText().AddText(text).SetBold().AddText(text);

                ws.Cell("A5").Value = text;
                ws.Cell("A5").GetRichText().Phonetics.Add(text, 0, 1);
                ws.Cell("A5").ShareString = false;

                ws.Cell("A6").FormulaA1 = "B6";
                ws.Cell("B6").Value = text;
            }, new SaveOptions { EvaluateFormulasBeforeSaving = true });

            using (loaded)
            {
                var ws = loaded.Worksheet("Sheet1");
                Assert.AreEqual(text, ws.Cell("A1").GetText());
                Assert.AreEqual(text, ws.Cell("A2").GetText());
                Assert.AreEqual(text + text, ws.Cell("A3").GetText());
                Assert.AreEqual(text + text, ws.Cell("A4").GetText());
                Assert.AreEqual(text, ws.Cell("A5").GetRichText().Phonetics.Single().Text);
                Assert.AreEqual(text, ws.Cell("A6").CachedValue.GetText());
            }
        }

        [TestCase("a\rb")]
        [TestCase("a_x0041_")]
        [TestCase("b_x005F_x000D_")]
        [TestCase("_x0041\r")]
        [TestCase("\u0001x", TestName = "{m}(U+0001 x)")]
        [TestCase("x\uFFFEy", TestName = "{m}(x U+FFFE y)")]
        [Issue("96")]
        public void Save_and_load_keep_the_comment_text(string text)
        {
            var loaded = SaveAndLoad(wb => wb.AddWorksheet("Sheet1").Cell("A1").CreateComment().AddText(text), new SaveOptions());

            using (loaded)
            {
                Assert.AreEqual(text, loaded.Worksheet("Sheet1").Cell("A1").GetComment().Text);
            }
        }

        [TestCase("a\nb")]
        [TestCase("a\r\nb")]
        [TestCase("a\n\r\nb\n")]
        [Issue("105")]
        public void Save_and_load_keep_the_line_ends_of_inline_strings_and_comments(string text)
        {
            var loaded = SaveAndLoad(wb =>
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").Value = text;
                ws.Cell("A2").Value = text;
                ws.Cell("A2").ShareString = false;
                ws.Cell("A3").CreateComment().AddText(text);
            }, new SaveOptions());

            using (loaded)
            {
                // The result does not depend on the type of string or on the operating system.
                var ws = loaded.Worksheet("Sheet1");
                Assert.AreEqual(text, ws.Cell("A1").GetText());
                Assert.AreEqual(text, ws.Cell("A2").GetText());
                Assert.AreEqual(text, ws.Cell("A3").GetComment().Text);
            }
        }

        [Test]
        [Issue("96")]
        public void Load_decodes_the_escaped_characters_of_a_comment()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet("Sheet1").Cell("A1").CreateComment().AddText("x");
                wb.SaveAs(ms);
            }

            // Write the text that Excel writes for a carriage return.
            using (var document = SpreadsheetDocument.Open(ms, true))
            {
                var commentsPart = document.WorkbookPart!.WorksheetParts.Single().WorksheetCommentsPart!;
                var text = commentsPart.Comments!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Text>().Single();
                text.Text = "a_x000D_b";
            }

            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual("a\rb", loaded.Worksheet("Sheet1").Cell("A1").GetComment().Text);
        }

        [TestCase("a\rb")]
        [TestCase("a_x0041_")]
        [TestCase("b_x005F_x000D_")]
        [TestCase("_x0041\r")]
        [TestCase("\u0001x", TestName = "{m}(U+0001 x)")]
        [TestCase("x\uFFFEy", TestName = "{m}(x U+FFFE y)")]
        [Issue("98")]
        public void Save_and_load_keep_the_formula_text(string text)
        {
            var formula = "\"" + text + "\"";
            var loaded = SaveAndLoad(wb =>
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").FormulaA1 = formula;
                ws.Range("A2:A3").FormulaArrayA1 = formula;
            }, new SaveOptions());

            using (loaded)
            {
                var ws = loaded.Worksheet("Sheet1");
                Assert.AreEqual(formula, ws.Cell("A1").FormulaA1);
                Assert.AreEqual(formula, ws.Cell("A2").FormulaA1);
                Assert.True(ws.Cell("A3").HasArrayFormula);
            }
        }

        [TestCase("a\rb")]
        [TestCase("a_x0041_")]
        [TestCase("\u0001x", TestName = "{m}(U+0001 x)")]
        [Issue("98")]
        public void Save_and_load_keep_the_comment_author(string author)
        {
            var loaded = SaveAndLoad(wb =>
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").CreateComment().SetAuthor(author).AddText("x");
                ws.Cell("A2").CreateComment().SetAuthor(author).AddText("y");
            }, new SaveOptions());

            using (loaded)
            {
                var ws = loaded.Worksheet("Sheet1");
                Assert.AreEqual(author, ws.Cell("A1").GetComment().Author);
                Assert.AreEqual(author, ws.Cell("A2").GetComment().Author);
            }
        }

        [Test]
        [Issue("98")]
        public void Load_decodes_the_escaped_characters_of_a_formula_and_a_comment_author()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").FormulaA1 = "\"x\"";
                ws.Cell("B1").CreateComment().SetAuthor("y").AddText("z");
                wb.SaveAs(ms);
            }

            // Write the text that Excel writes for a carriage return.
            using (var document = SpreadsheetDocument.Open(ms, true))
            {
                var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
                var cellFormula = worksheetPart.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.CellFormula>().Single();
                cellFormula.Text = "\"a_x000D_b\"";
                var author = worksheetPart.WorksheetCommentsPart!.Comments!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Author>().Single();
                author.Text = "c_x000D_d";
            }

            using var loaded = new XLWorkbook(ms);
            var loadedSheet = loaded.Worksheet("Sheet1");
            Assert.AreEqual("\"a\rb\"", loadedSheet.Cell("A1").FormulaA1);
            Assert.AreEqual("c\rd", loadedSheet.Cell("B1").GetComment().Author);
        }

        private static XLWorkbook SaveAndLoad(Action<XLWorkbook> fill, SaveOptions options)
        {
            var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                fill(wb);
                wb.SaveAs(ms, options);
            }

            return new XLWorkbook(ms);
        }

        [Test]
        [Issue("189")]
        public void Date_result_of_a_formula_keeps_its_value_in_the_1904_date_system()
        {
            var date = new DateTime(2020, 1, 1);
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook { Use1904DateSystem = true })
            {
                var ws = wb.AddWorksheet();
                ws.Columns("A:G").Style.NumberFormat.Format = "yyyy-mm-dd";
                ws.Cell("A1").Value = date;
                ws.Cell("B1").FormulaA1 = "A1";
                ws.Cell("C1").FormulaA1 = "DATE(2020,1,1)";
                ws.Range("D1:D2").FormulaArrayA1 = "A1+1";
                ws.Cell("E1").SetDynamicFormulaA1("SEQUENCE(2,1,A1)");
                ws.Cell("F1").FormulaA1 = "Z1";
                ws.Cell("G1").FormulaA1 = "DATE(1904,1,1)";
                ws.Cell("H1").FormulaA1 = "A1";
                ws.Cell("H1").Style.NumberFormat.Format = "0";
                ws.Cell("I1").FormulaA1 = "0.25";
                ws.Cell("I1").Style.NumberFormat.Format = "h:mm";
                ws.Cell("A2").Value = 42369;
                ws.Cell("A3").Value = 42369.5;
                ws.Cell("H2").Value = 43831;
                wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
            }

            AssertDates(ms);

            // The second save writes the values that the load read, without a calculation.
            using var secondSave = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
                wb.SaveAs(secondSave, new SaveOptions { EvaluateFormulasBeforeSaving = true });

            AssertDates(secondSave);

            // The third save writes the values of a new calculation.
            using var thirdSave = new MemoryStream();
            using (var wb = new XLWorkbook(secondSave))
            {
                wb.RecalculateAllFormulas();
                wb.SaveAs(thirdSave, new SaveOptions { EvaluateFormulasBeforeSaving = true });
            }

            AssertDates(thirdSave);

            void AssertDates(Stream stream)
            {
                using var wb = new XLWorkbook(stream);
                var ws = wb.Worksheets.First();
                Assert.AreEqual(date, ws.Cell("A1").CachedValue.GetDateTime());
                Assert.AreEqual(date, ws.Cell("B1").CachedValue.GetDateTime());
                Assert.AreEqual(date, ws.Cell("C1").CachedValue.GetDateTime());
                Assert.AreEqual(date.AddDays(1), ws.Cell("D1").CachedValue.GetDateTime());
                Assert.AreEqual(date.AddDays(1), ws.Cell("D2").CachedValue.GetDateTime());
                Assert.AreEqual(date, ws.Cell("E1").CachedValue.GetDateTime());
                Assert.AreEqual(date.AddDays(1), ws.Cell("E2").CachedValue.GetDateTime());

                // The number 0 is the first day of the date system.
                Assert.AreEqual(new DateTime(1904, 1, 1), ws.Cell("F1").CachedValue.GetDateTime());
                Assert.AreEqual(new DateTime(1904, 1, 1), ws.Cell("G1").CachedValue.GetDateTime());

                // A number with a date format is a date after the load, as a result of a formula.
                Assert.AreEqual(date, ws.Cell("A2").CachedValue.GetDateTime());
                Assert.AreEqual(date.AddHours(12), ws.Cell("A3").CachedValue.GetDateTime());

                // A number without a date format does not change.
                Assert.AreEqual(43831, ws.Cell("H2").CachedValue.GetNumber());
                Assert.AreEqual(42369, ws.Cell("H1").CachedValue.GetNumber());
                Assert.AreEqual(TimeSpan.FromHours(6), ws.Cell("I1").CachedValue.GetTimeSpan());
            }
        }

        // The serial dates of the days in January and February 1904 are less than 60. The 1900 date system has a
        // correction for such numbers, but the 1904 date system does not.
        [TestCase("1904-01-01", "0")]
        [TestCase("1904-02-29", "59")]
        [TestCase("1904-03-01", "60")]
        [TestCase("1904-03-02 12:00", "61.5")]
        [TestCase("2020-01-01", "42369")]
        [TestCase("1900-01-01", "-1460")]
        [Issue("189")]
        public void Date_value_has_the_serial_date_of_the_1904_date_system(string dateText, string serialDate)
        {
            var date = DateTime.Parse(dateText, CultureInfo.InvariantCulture);
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook { Use1904DateSystem = true })
            {
                wb.AddWorksheet().Cell("A1").Value = date;
                wb.SaveAs(ms);
            }

            using (var package = SpreadsheetDocument.Open(ms, false))
            {
                var sheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                Assert.AreEqual(serialDate, sheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.CellValue>().Single().Text);
            }

            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual(date, loaded.Worksheets.First().Cell("A1").GetDateTime());
        }

        [Test]
        [Issue("191")]
        public void Column_width_of_a_workbook_is_the_saved_width_of_a_new_sheet()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook { ColumnWidth = 20 })
            {
                wb.AddWorksheet();
                wb.SaveAs(ms);
            }

            using (var wb = new XLWorkbook(ms))
            {
                Assert.AreEqual(20, wb.Worksheets.First().ColumnWidth, 0.01);
                Assert.AreEqual(20, wb.Worksheets.First().Column(3).Width, 0.01);
            }
        }

        [Test]
        [Issue("191")]
        public void Sheet_without_a_set_column_width_has_no_default_width_in_the_file()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.Style.Font.FontName = "Arial";
                wb.Style.Font.FontSize = 20;
                wb.AddWorksheet();
                wb.SaveAs(ms);
            }

            // The load calculates the width of the workbook from the font. The user did not set it.
            using var secondSave = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
            {
                wb.AddWorksheet();
                wb.SaveAs(secondSave);
            }

            using var package = SpreadsheetDocument.Open(secondSave, false);
            var sheetParts = package.WorkbookPart!.WorksheetParts.ToList();
            Assert.AreEqual(2, sheetParts.Count);
            foreach (var part in sheetParts)
                Assert.IsNull(part.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.SheetFormatProperties>().Single().DefaultColumnWidth);
        }
    }
}
