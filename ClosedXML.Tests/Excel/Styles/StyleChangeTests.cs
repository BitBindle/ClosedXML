using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Styles
{
    [TestFixture]
    public class StyleChangeTests
    {
        [Test]
        public void ChangeFontColorDoesNotAffectOtherProperties()
        {
            using (var wb = new XLWorkbook())
            {
                // Arrange
                var ws = wb.AddWorksheet("Sheet1");
                var a1 = ws.Cell("A1");
                var a2 = ws.Cell("A2");
                var b1 = ws.Cell("B1");
                var b2 = ws.Cell("B2");

                ws.Range("A1:B2").Value = "Test";

                a1.Style.Fill.BackgroundColor = XLColor.Red;
                a2.Style.Fill.BackgroundColor = XLColor.Green;
                b1.Style.Fill.BackgroundColor = XLColor.Blue;
                b2.Style.Fill.BackgroundColor = XLColor.Pink;

                a1.Style.Font.FontName = "Arial";
                a2.Style.Font.FontName = "Times New Roman";
                b1.Style.Font.FontName = "Calibri";
                b2.Style.Font.FontName = "Cambria";

                // Act
                ws.Range("A1:B2").Style.Font.FontColor = XLColor.PowderBlue;

                //Assert
                Assert.AreEqual(XLColor.Red, ws.Cell("A1").Style.Fill.BackgroundColor);
                Assert.AreEqual(XLColor.Green, ws.Cell("A2").Style.Fill.BackgroundColor);
                Assert.AreEqual(XLColor.Blue, ws.Cell("B1").Style.Fill.BackgroundColor);
                Assert.AreEqual(XLColor.Pink, ws.Cell("B2").Style.Fill.BackgroundColor);

                Assert.AreEqual("Arial", ws.Cell("A1").Style.Font.FontName);
                Assert.AreEqual("Times New Roman", ws.Cell("A2").Style.Font.FontName);
                Assert.AreEqual("Calibri", ws.Cell("B1").Style.Font.FontName);
                Assert.AreEqual("Cambria", ws.Cell("B2").Style.Font.FontName);

                Assert.AreEqual(XLColor.PowderBlue, ws.Cell("A1").Style.Font.FontColor);
                Assert.AreEqual(XLColor.PowderBlue, ws.Cell("A2").Style.Font.FontColor);
                Assert.AreEqual(XLColor.PowderBlue, ws.Cell("B1").Style.Font.FontColor);
                Assert.AreEqual(XLColor.PowderBlue, ws.Cell("B2").Style.Font.FontColor);
            }
        }

        [Test]
        public void ChangeStyleAlignment()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.Alignment.Horizontal = XLAlignmentHorizontalValues.Justify;

            Assert.AreEqual(XLAlignmentHorizontalValues.Justify, style.Alignment.Horizontal);
        }

        [Test]
        public void ChangeStyleBorder()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.Border.DiagonalBorder = XLBorderStyleValues.Double;

            Assert.AreEqual(XLBorderStyleValues.Double, style.Border.DiagonalBorder);
        }

        [Test]
        public void ChangeStyleFill()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.Fill.BackgroundColor = XLColor.Red;

            Assert.AreEqual(XLColor.Red, style.Fill.BackgroundColor);
        }

        [Test]
        public void ChangeStyleFont()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.Font.FontSize = 50;

            Assert.AreEqual(50, style.Font.FontSize);
        }

        [Test]
        public void ChangeStyleNumberFormat()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.NumberFormat.Format = "YYYY";

            Assert.AreEqual("YYYY", style.NumberFormat.Format);
        }

        [Test]
        public void ChangeStyleProtection()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var style = ws.Style;

            style.Protection.Hidden = true;

            Assert.AreEqual(true, style.Protection.Hidden);
        }

        [Test]
        public void ChangeAttachedStyleAlignment()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var a1 = ws.Cell("A1");

                a1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Justify;

                Assert.AreEqual(XLAlignmentHorizontalValues.Justify, a1.Style.Alignment.Horizontal);
            }
        }

        [Test]
        [Issue("191")]
        public void Workbook_style_is_the_format_of_existing_and_new_sheets()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet("Before").Cell("A1").Value = "a";
                wb.Style.Font.FontName = "Arial";
                var ws = wb.AddWorksheet("After");
                ws.Cell("A1").Value = "a";
                ws.Cell("A2").Value = "b";
                ws.Cell("A2").Style.Font.Bold = true;
                ws.Cell("A3").Style.Font.FontName = "Calibri";
                AssertFormats(wb);
                wb.SaveAs(ms);
            }

            // An element without a format uses the format at index 0.
            using (var package = SpreadsheetDocument.Open(ms, false))
            {
                var stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                var format = stylesheet.CellFormats!.Elements<CellFormat>().First();
                var font = stylesheet.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value);
                Assert.AreEqual("Arial", font.FontName!.Val!.Value);
            }

            using var secondSave = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
            {
                AssertFormats(wb);
                wb.SaveAs(secondSave);
            }

            using (var wb = new XLWorkbook(secondSave))
                AssertFormats(wb);

            static void AssertFormats(XLWorkbook wb)
            {
                Assert.AreEqual("Arial", wb.Style.Font.FontName);
                foreach (var ws in wb.Worksheets)
                {
                    Assert.AreEqual("Arial", ws.Style.Font.FontName);
                    Assert.AreEqual("Arial", ws.Cell("A1").Style.Font.FontName);
                    Assert.AreEqual("Arial", ws.Cell("B9").Style.Font.FontName);
                    Assert.AreEqual("Arial", ws.Row(20).Style.Font.FontName);
                    Assert.AreEqual("Arial", ws.Column(20).Style.Font.FontName);
                }

                var after = wb.Worksheet("After");
                Assert.AreEqual("Arial", after.Cell("A2").Style.Font.FontName);
                Assert.IsTrue(after.Cell("A2").Style.Font.Bold);
                Assert.IsFalse(after.Cell("A1").Style.Font.Bold);
                Assert.AreEqual("Calibri", after.Cell("A3").Style.Font.FontName);
            }
        }

        [Test]
        [Issue("203")]
        public void Style_of_sheet_or_workbook_keeps_the_column_format_in_existing_rows([Values] bool changeWorkbook, [Values] bool isTail)
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Cell("A1").Value = 1;
                ws.Row(2).Style.Font.Italic = true;
                ws.Row(3).Height = 30;
                ws.Column(4).Style.Font.Bold = true;
                if (isTail)
                    ws.Columns(5, XLHelper.MaxColumnNumber).Style.Font.Bold = true;

                wb.SaveAs(ms);
            }

            using var changed = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
            {
                var style = changeWorkbook ? wb.Style : wb.Worksheet(1).Style;
                style.Font.FontSize = 20;
                AssertFormats(wb.Worksheet(1));
                wb.SaveAs(changed);
            }

            using (var wb = new XLWorkbook(changed))
                AssertFormats(wb.Worksheet(1));

            void AssertFormats(IXLWorksheet ws)
            {
                foreach (var row in new[] { 1, 2, 3, 9 })
                {
                    foreach (var column in new[] { "A", "B", "D", "G" })
                    {
                        var font = ws.Cell($"{column}{row}").Style.Font;
                        var isBold = column == "D" || (column == "G" && isTail);
                        Assert.AreEqual((20, row == 2, isBold), (font.FontSize, font.Italic, font.Bold), $"{column}{row}");
                    }
                }

                Assert.AreEqual((20, true, false), (ws.Row(2).Style.Font.FontSize, ws.Row(2).Style.Font.Italic, ws.Row(2).Style.Font.Bold));

                // A row without a format has the format of the sheet.
                Assert.AreEqual((20, ws.Style.Font.Bold), (ws.Row(3).Style.Font.FontSize, ws.Row(3).Style.Font.Bold));
            }
        }

        [Test]
        [Issue("203")]
        public void Save_does_not_write_empty_cells_with_the_format_of_the_sheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Column(2).Width = 20;
            ws.Row(2).Height = 30;
            ws.Style.Font.Bold = true;

            using var saved = PackageEditor.Save(wb);

            Assert.IsEmpty(PackageEditor.ReadElements(saved, "xl/worksheets/sheet1.xml", "c"));
            Assert.IsNull(PackageEditor.Read(saved, "xl/worksheets/sheet1.xml").Descendants().Single(e => e.Name.LocalName == "row").Attribute("s"));
            using var loaded = new XLWorkbook(saved);
            Assert.True(loaded.Worksheet(1).Cell("B2").Style.Font.Bold);
        }

        [Test]
        [Issue("203")]
        public void Save_does_not_write_a_blank_cell_with_a_comment_and_the_format_of_its_column()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Column(2).Style.Font.Bold = true;
            ws.Cell("B2").CreateComment().AddText("Comment");

            using var saved = PackageEditor.Save(wb);

            Assert.IsEmpty(PackageEditor.ReadElements(saved, "xl/worksheets/sheet1.xml", "c"));
            using var loaded = new XLWorkbook(saved);
            Assert.AreEqual(("Comment", true), (loaded.Worksheet(1).Cell("B2").GetComment().Text, loaded.Worksheet(1).Cell("B2").Style.Font.Bold));
        }

        [Test]
        [Issue("203")]
        public void Copy_of_a_row_without_a_format_removes_the_format_of_the_target_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Row(1).Height = 30;
            ws.Column(4).Style.Font.Bold = true;
            ws.Row(5).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Style.Font.FontSize = 20;

            ws.Row(1).CopyTo(ws.Row(5));

            foreach (var column in new[] { "B", "D", "G" })
            {
                var style = ws.Cell($"{column}5").Style;
                Assert.AreEqual((ws.Style.Fill.BackgroundColor, 20, column == "D"), (style.Fill.BackgroundColor, style.Font.FontSize, style.Font.Bold), column);
            }
        }

        [Test]
        [Issue("203")]
        public void Style_changes_before_and_after_the_copy_of_a_row_have_the_same_result_as_without_a_copy([Values] bool otherSheet)
        {
            // Each change sets a different property, so the order of the changes does not change the expected result.
            var changes = new (char Name, Action<IXLWorksheet, int> Change)[]
            {
                ('R', (sheet, row) => sheet.Row(row).Style.Font.Italic = true),
                ('C', (sheet, _) => sheet.Column(4).Style.Font.Bold = true),
                ('S', (sheet, _) => sheet.Style.Font.FontSize = 20),
            };
            var orders = new[] { "", "R", "C", "S", "RC", "CR", "RS", "SR", "CS", "SC", "RCS", "RSC", "CRS", "CSR", "SRC", "SCR" };
            using var defaultWb = new XLWorkbook();
            var defaultSize = defaultWb.Style.Font.FontSize;
            foreach (var before in orders)
            {
                foreach (var after in orders)
                {
                    using var wb = new XLWorkbook();
                    var source = wb.AddWorksheet();
                    var target = otherSheet ? wb.AddWorksheet() : source;
                    source.Row(1).Height = 30;
                    source.Column(3).Width = 20;
                    target.Row(5).Style.Fill.BackgroundColor = XLColor.Red;
                    if (otherSheet)
                        target.Columns(3, 4).Style.Fill.BackgroundColor = XLColor.Blue;

                    Apply(source, 1, before);
                    source.Row(1).CopyTo(target.Row(5));
                    Apply(target, 5, after);

                    using var expectedWb = new XLWorkbook();
                    var expectedSheet = expectedWb.AddWorksheet();
                    expectedSheet.Row(5).Height = 30;
                    Apply(expectedSheet, 5, before);
                    Apply(expectedSheet, 5, after);

                    var all = before + after;
                    foreach (var column in new[] { "B", "C", "D", "G" })
                    {
                        var message = $"{column}: {before}, copy, {after}";
                        var expected = (expectedSheet.Style.Fill.BackgroundColor, all.Contains('S') ? 20 : defaultSize, all.Contains('R'), column == "D" && all.Contains('C'));
                        Assert.AreEqual(expected, GetFormat(expectedSheet.Cell($"{column}5")), message);
                        Assert.AreEqual(expected, GetFormat(target.Cell($"{column}5")), message);
                    }
                }
            }

            void Apply(IXLWorksheet sheet, int row, string order)
            {
                foreach (var name in order)
                    changes.Single(change => change.Name == name).Change(sheet, row);
            }

            static (XLColor Fill, double Size, bool Italic, bool Bold) GetFormat(IXLCell cell)
            {
                return (cell.Style.Fill.BackgroundColor, cell.Style.Font.FontSize, cell.Style.Font.Italic, cell.Style.Font.Bold);
            }
        }

        [Test]
        [Issue("203")]
        public void Save_does_not_write_the_empty_cells_of_a_copied_row([Values] bool otherSheet, [Values] bool hasRowFormat)
        {
            using var wb = new XLWorkbook();
            var source = wb.AddWorksheet();
            source.Column(4).Width = 20;
            source.Column(5).Style.Font.Bold = true;
            source.Row(1).Height = 30;
            if (hasRowFormat)
                source.Row(1).Style.Font.Italic = true;

            var target = otherSheet ? wb.AddWorksheet() : source;
            target.Column(5).Style.Font.Bold = true;
            source.Row(1).CopyTo(target.Row(5));

            // The cell of a formatted row in a formatted column has both formats, so the save writes it.
            using var saved = PackageEditor.Save(wb);
            var cells = PackageEditor.Read(saved, otherSheet ? "xl/worksheets/sheet2.xml" : "xl/worksheets/sheet1.xml")
                .Descendants().Where(e => e.Name.LocalName == "c").Select(e => e.Attribute("r")!.Value).Where(r => r.EndsWith('5'));
            var hasDifferentCell = hasRowFormat || otherSheet;
            Assert.AreEqual(hasDifferentCell ? new[] { "E5" } : Array.Empty<string>(), cells.ToArray());
        }

        [Test]
        [Issue("203")]
        public void Copy_of_a_row_without_a_format_to_another_sheet_keeps_its_look([Values] bool isLoaded, [Values] bool otherWorkbook, [Values] bool hasTargetFormat)
        {
            using var wb = new XLWorkbook();
            var source = wb.AddWorksheet();
            source.Cell("A2").Value = 1;
            source.Row(2).Height = 30;
            source.Column(4).Style.Font.Bold = true;
            source.Cell("E2").Style.Font.Italic = true;
            using var file = PackageEditor.Save(wb);
            using var loaded = new XLWorkbook(file);
            source = (isLoaded ? loaded : wb).Worksheet(1);
            source.Style.Font.FontSize = 20;

            using var otherWb = new XLWorkbook();
            var target = (otherWorkbook ? otherWb : source.Workbook).AddWorksheet("Target");
            if (hasTargetFormat)
            {
                target.Style.Font.FontSize = 8;
                target.Column(3).Style.Fill.BackgroundColor = XLColor.Red;
                target.Row(2).Style.Fill.BackgroundColor = XLColor.Blue;
            }

            source.Row(2).CopyTo(target.Row(2));

            AssertFormats(target);
            using var saved = PackageEditor.Save(target.Workbook);
            using var reloaded = new XLWorkbook(saved);
            AssertFormats(reloaded.Worksheet("Target"));

            void AssertFormats(IXLWorksheet ws)
            {
                foreach (var column in new[] { "A", "B", "C", "D", "E", "G" })
                {
                    var style = ws.Cell($"{column}2").Style;
                    Assert.AreEqual((source.Style.Fill.BackgroundColor, 20, column == "D", column == "E"), (style.Fill.BackgroundColor, style.Font.FontSize, style.Font.Bold, style.Font.Italic), column);
                }
            }
        }

        [Test]
        [Issue("191")]
        public void Workbook_style_of_a_loaded_workbook_keeps_the_other_properties_of_the_cells()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Loaded");
                ws.Cell("A1").Value = 1;
                ws.Cell("A2").SetValue(2).Style.NumberFormat.Format = "0.000";
                ws.Cell("A3").SetValue(3).Style.Fill.BackgroundColor = XLColor.Red;
                ws.Row(5).Style.Font.Italic = true;
                ws.Column(4).Style.Font.Bold = true;
                wb.SaveAs(ms);
            }

            using var secondSave = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
            {
                wb.Style.Font.FontSize = 20;
                wb.AddWorksheet("New").Cell("A1").Value = 1;
                AssertFormats(wb);
                wb.SaveAs(secondSave);
            }

            using (var wb = new XLWorkbook(secondSave))
                AssertFormats(wb);

            static void AssertFormats(XLWorkbook wb)
            {
                Assert.AreEqual(20, wb.Style.Font.FontSize);
                var ws = wb.Worksheet("Loaded");
                foreach (var address in new[] { "A1", "A2", "A3", "A5", "D9", "Z99" })
                    Assert.AreEqual(20, ws.Cell(address).Style.Font.FontSize, address);

                Assert.AreEqual("0.000", ws.Cell("A2").Style.NumberFormat.Format);
                Assert.AreEqual(XLColor.Red, ws.Cell("A3").Style.Fill.BackgroundColor);
                Assert.AreEqual(XLFillPatternValues.None, ws.Cell("A1").Style.Fill.PatternType);
                Assert.IsTrue(ws.Cell("A5").Style.Font.Italic);
                Assert.IsTrue(ws.Cell("D9").Style.Font.Bold);
                Assert.IsFalse(ws.Cell("A1").Style.Font.Bold);

                Assert.AreEqual(20, wb.Worksheet("New").Cell("A1").Style.Font.FontSize);
                Assert.AreEqual(20, wb.Worksheet("New").Cell("B9").Style.Font.FontSize);
            }
        }

        [Test]
        [Issue("191")]
        public void Workbook_style_reads_back_each_component()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.Style.NumberFormat.Format = "0.0";
                wb.Style.Fill.BackgroundColor = XLColor.Yellow;
                wb.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
                wb.Style.Alignment.WrapText = true;
                wb.Style.Protection.Locked = false;
                wb.AddWorksheet().Cell("A1").Value = 1;
                AssertStyle(wb.Style);
                AssertStyle(wb.Worksheets.First().Cell("A1").Style);
                wb.SaveAs(ms);
            }

            using (var wb = new XLWorkbook(ms))
            {
                AssertStyle(wb.Style);
                AssertStyle(wb.Worksheets.First().Cell("A1").Style);
                AssertStyle(wb.Worksheets.First().Cell("B9").Style);
            }

            static void AssertStyle(IXLStyle style)
            {
                Assert.AreEqual("0.0", style.NumberFormat.Format);
                Assert.AreEqual(XLColor.Yellow, style.Fill.BackgroundColor);
                Assert.AreEqual(XLBorderStyleValues.Thin, style.Border.LeftBorder);
                Assert.IsTrue(style.Alignment.WrapText);
                Assert.IsFalse(style.Protection.Locked);
            }
        }

        [Test]
        [Issue("191")]
        public void Cell_gets_the_default_format_from_the_changed_workbook_style()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            wb.Style.Font.FontName = "Arial";
            ws.Cell("A1").Style.Font.FontName = "Tahoma";

            ws.Cell("A1").Style = wb.Style;

            Assert.AreEqual("Arial", ws.Cell("A1").Style.Font.FontName);
        }

        [Test]
        [Issue("191")]
        public void Workbook_style_does_not_change_the_unit_of_a_column_width()
        {
            // A column width is a multiple of the digit width of the Normal style. The style of the workbook does not
            // change the Normal style, so a larger font of the cells needs a wider column.
            using var ms = new MemoryStream();
            using var expectedWb = new XLWorkbook();
            var expectedWs = expectedWb.AddWorksheet();
            expectedWs.Cell("A1").SetValue(1234567890).Style.Font.FontSize = 20;
            expectedWs.Column(1).AdjustToContents();
            var expectedWidth = expectedWs.Column(1).Width;
            Assert.Greater(expectedWidth, 15);

            using (var wb = new XLWorkbook { ColumnWidth = 30 })
            {
                wb.Style.Font.FontSize = 20;
                var ws = wb.AddWorksheet();
                ws.Cell("A1").Value = 1234567890;
                AssertWidth(ws);
                wb.SaveAs(ms);
            }

            // The format at index 0 of the file has another font than the Normal style.
            using (var wb = new XLWorkbook(ms))
            {
                Assert.AreEqual(20, wb.Style.Font.FontSize);
                Assert.AreEqual(expectedWb.ColumnWidth, wb.ColumnWidth);
                var ws = wb.Worksheets.First();
                Assert.AreEqual(30, ws.ColumnWidth, 0.01);
                Assert.AreEqual(expectedWidth, ws.Column(1).Width, 0.01);
                AssertWidth(ws);
            }

            void AssertWidth(IXLWorksheet ws)
            {
                ws.Column(1).AdjustToContents(5d, 10d);
                Assert.AreEqual(10, ws.Column(1).Width, 0.01);
                ws.Column(1).AdjustToContents(40d, 50d);
                Assert.AreEqual(40, ws.Column(1).Width, 0.01);
                ws.Column(1).AdjustToContents();
                Assert.AreEqual(expectedWidth, ws.Column(1).Width);
            }
        }

        [Test]
        [Issue("191")]
        public void Column_without_a_format_has_the_sheet_format_in_a_copy([Values] bool otherWorkbook)
        {
            using var source = new XLWorkbook();
            using var target = new XLWorkbook();
            var ws = source.AddWorksheet("Sheet");
            ws.Style.Font.FontName = "Arial";
            ws.Column(2).Width = 30;

            var copy = ws.CopyTo(otherWorkbook ? target : source, "Copy");

            Assert.AreEqual(30, copy.Column(2).Width);
            Assert.AreEqual("Arial", copy.Cell("B9").Style.Font.FontName);
            Assert.AreEqual("Arial", copy.Cell("C9").Style.Font.FontName);
        }

        [Test]
        [Issue("191")]
        public void Column_widths_of_a_file_without_a_normal_style_use_the_normal_style_that_the_load_adds()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.Style.Font.FontSize = 20;
                wb.AddWorksheet().Cell("A1").Value = 1234567890;
                wb.SaveAs(ms);
            }

            using (var package = SpreadsheetDocument.Open(ms, true))
                package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellStyles!.Remove();

            using var newWorkbook = new XLWorkbook();
            var expected = newWorkbook.AddWorksheet();
            expected.Cell("A1").SetValue(1234567890).Style.Font.FontSize = 20;
            expected.Column(1).AdjustToContents();

            using var loaded = new XLWorkbook(ms);
            var ws = loaded.Worksheets.First();
            ws.Column(1).AdjustToContents();

            Assert.AreEqual(20, loaded.Style.Font.FontSize);
            Assert.AreEqual(newWorkbook.ColumnWidth, loaded.ColumnWidth);
            Assert.AreEqual(expected.Column(1).Width, ws.Column(1).Width);
        }

        [Test]
        [Issue("191")]
        public void Copy_of_a_sheet_to_another_workbook_keeps_the_format_of_the_empty_cells()
        {
            using var ms = new MemoryStream();
            using (var target = new XLWorkbook())
            {
                target.AddWorksheet("Other");
                using (var source = new XLWorkbook())
                {
                    source.Style.Font.FontName = "Arial";
                    var ws = source.AddWorksheet("Copy");
                    ws.Cell("A1").Value = "a";
                    ws.Column(4).Style.Font.Bold = true;
                    ws.CopyTo(target);
                }

                AssertFonts(target);
                target.SaveAs(ms);
            }

            using (var wb = new XLWorkbook(ms))
                AssertFonts(wb);

            static void AssertFonts(XLWorkbook wb)
            {
                Assert.AreEqual("Arial", wb.Worksheet("Copy").Cell("A1").Style.Font.FontName);
                Assert.AreEqual("Arial", wb.Worksheet("Copy").Cell("B9").Style.Font.FontName);
                Assert.AreEqual("Arial", wb.Worksheet("Copy").Cell("D9").Style.Font.FontName);
                Assert.IsTrue(wb.Worksheet("Copy").Cell("D9").Style.Font.Bold);
                Assert.AreEqual("Calibri", wb.Worksheet("Other").Cell("B9").Style.Font.FontName);
                Assert.AreEqual("Calibri", wb.Style.Font.FontName);
            }
        }
    }
}
