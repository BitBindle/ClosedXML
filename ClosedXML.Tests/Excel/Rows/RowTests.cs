using System.IO;
using System.IO.Compression;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;
using System;
using System.Linq;

namespace ClosedXML.Tests.Excel
{
    [TestFixture]
    public class RowTests
    {
        [Test]
        public void RowsUsedIsFast()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.FirstCell().SetValue("Hello world!");
            var rowsUsed = ws.Column(1).AsRange().RowsUsed();
            Assert.AreEqual(1, rowsUsed.Count());
        }

        [Test]
        public void CopyRow()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.AddWorksheet("Sheet1");
            ws.FirstCell().SetValue("Test").Style.Font.SetBold();
            ws.FirstRow().CopyTo(ws.Row(2));

            Assert.IsTrue(ws.Cell("A2").Style.Font.Bold);
        }

        [Test]
        public void InsertingRowsAbove1()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");

            ws.Rows("1,3").Style.Fill.SetBackgroundColor(XLColor.Red);
            ws.Row(2).Style.Fill.SetBackgroundColor(XLColor.Yellow);
            ws.Cell(2, 2).SetValue("X").Style.Fill.SetBackgroundColor(XLColor.Green);

            IXLRow row1 = ws.Row(1);
            IXLRow row2 = ws.Row(2);
            IXLRow row3 = ws.Row(3);

            IXLRow rowIns = ws.Row(1).InsertRowsAbove(1).First();

            Assert.AreEqual(ws.Style.Fill.BackgroundColor, ws.Row(1).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(ws.Style.Fill.BackgroundColor, ws.Row(1).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(ws.Style.Fill.BackgroundColor, ws.Row(1).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, ws.Row(3).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", ws.Row(3).Cell(2).GetText());

            Assert.AreEqual(ws.Style.Fill.BackgroundColor, rowIns.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(ws.Style.Fill.BackgroundColor, rowIns.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(ws.Style.Fill.BackgroundColor, rowIns.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row1.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, row2.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, row2.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, row2.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row3.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", row2.Cell(2).GetText());
        }

        [Test]
        public void InsertingRowsAbove2()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");

            ws.Rows("1,3").Style.Fill.SetBackgroundColor(XLColor.Red);
            ws.Row(2).Style.Fill.SetBackgroundColor(XLColor.Yellow);
            ws.Cell(2, 2).SetValue("X").Style.Fill.SetBackgroundColor(XLColor.Green);

            IXLRow row1 = ws.Row(1);
            IXLRow row2 = ws.Row(2);
            IXLRow row3 = ws.Row(3);

            IXLRow rowIns = ws.Row(2).InsertRowsAbove(1).First();

            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(2).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, ws.Row(3).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", ws.Row(3).Cell(2).GetText());

            Assert.AreEqual(XLColor.Red, rowIns.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, rowIns.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, rowIns.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row1.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, row2.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, row2.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, row2.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row3.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", row2.Cell(2).GetText());
        }

        [Test]
        public void InsertingRowsAbove3()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");

            ws.Rows("1,3").Style.Fill.SetBackgroundColor(XLColor.Red);
            ws.Row(2).Style.Fill.SetBackgroundColor(XLColor.Yellow);
            ws.Cell(2, 2).SetValue("X").Style.Fill.SetBackgroundColor(XLColor.Green);

            IXLRow row1 = ws.Row(1);
            IXLRow row2 = ws.Row(2);
            IXLRow row3 = ws.Row(3);

            IXLRow rowIns = ws.Row(3).InsertRowsAbove(1).First();

            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(1).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, ws.Row(2).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, ws.Row(2).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, ws.Row(2).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, ws.Row(3).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, ws.Row(3).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, ws.Row(4).Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", ws.Row(2).Cell(2).GetText());

            Assert.AreEqual(XLColor.Yellow, rowIns.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, rowIns.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, rowIns.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row1.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row1.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Yellow, row2.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Green, row2.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Yellow, row2.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual(XLColor.Red, row3.Cell(1).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(2).Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Red, row3.Cell(3).Style.Fill.BackgroundColor);

            Assert.AreEqual("X", row2.Cell(2).GetText());
        }

        [Test]
        public void InsertingRowsAbove4()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");

                ws.Row(2).Height = 15;
                ws.Row(3).Height = 20;
                ws.Row(4).Height = 25;
                ws.Row(5).Height = 35;

                ws.Row(2).FirstCell().SetValue("Row height: 15");
                ws.Row(3).FirstCell().SetValue("Row height: 20");
                ws.Row(4).FirstCell().SetValue("Row height: 25");
                ws.Row(5).FirstCell().SetValue("Row height: 35");

                ws.Range("3:3").InsertRowsAbove(1);

                Assert.AreEqual(15, ws.Row(2).Height);
                Assert.AreEqual(20, ws.Row(4).Height);
                Assert.AreEqual(25, ws.Row(5).Height);
                Assert.AreEqual(35, ws.Row(6).Height);

                Assert.AreEqual(20, ws.Row(3).Height);
                ws.Row(3).ClearHeight();
                Assert.AreEqual(ws.RowHeight, ws.Row(3).Height);
            }
        }

        [Test]
        public void NoRowsUsed()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            Int32 count = 0;

            foreach (IXLRow row in ws.RowsUsed())
                count++;

            foreach (IXLRangeRow row in ws.Range("A1:C3").RowsUsed())
                count++;

            Assert.AreEqual(0, count);
        }

        [Test]
        public void RowUsed()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell(1, 2).SetValue("Test");
            ws.Cell(1, 3).SetValue("Test");

            IXLRangeRow fromRow = ws.Row(1).RowUsed();
            Assert.AreEqual("B1:C1", fromRow.RangeAddress.ToStringRelative());

            IXLRangeRow fromRange = ws.Range("A1:E1").FirstRow().RowUsed();
            Assert.AreEqual("B1:C1", fromRange.RangeAddress.ToStringRelative());
        }

        [Test]
        public void RowsUsedWithDataValidation()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.FirstCell().SetValue("Hello world!");
            ws.Range("A1:A100").CreateDataValidation().WholeNumber.EqualTo(1);

            var range = ws.Column(1).AsRange();

            Assert.AreEqual(100, range.RowsUsed(XLCellsUsedOptions.DataValidation).Count());
            Assert.AreEqual(100, range.RowsUsed(XLCellsUsedOptions.All).Count());
        }

        [Test]
        public void RowsUsedWithConditionalFormatting()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.FirstCell().SetValue("Hello world!");
            ws.Range("A1:A100").AddConditionalFormat().WhenStartsWith("Hell").Fill.SetBackgroundColor(XLColor.Red).Font.SetFontColor(XLColor.White);

            var range = ws.Column(1).AsRange();

            Assert.AreEqual(100, range.RowsUsed(XLCellsUsedOptions.ConditionalFormats).Count());
            Assert.AreEqual(100, range.RowsUsed(XLCellsUsedOptions.All).Count());
        }

        [Test]
        public void UngroupFromAll()
        {
            IXLWorksheet ws = new XLWorkbook().AddWorksheet("Sheet1");
            ws.Rows(1, 2).Group();
            ws.Rows(1, 2).Ungroup(true);
        }

        [Test]
        public void NegativeRowNumberIsInvalid()
        {
            var ws = new XLWorkbook().AddWorksheet("Sheet1") as XLWorksheet;

            var row = new XLRow(ws, -1);

            Assert.IsFalse(row.RangeAddress.IsValid);
        }

        [Test]
        public void DeleteRowOnWorksheetWithComment()
        {
            var ws = new XLWorkbook().AddWorksheet();
            ws.Cell(4, 1).GetComment().AddText("test");
            ws.Column(1).Width = 100;
            Assert.DoesNotThrow(() => ws.Row(1).Delete());
        }

        [Test]
        public void AssignWorksheetRowHeightWhenAllRowsChanged()
        {
            var ws = new XLWorkbook().AddWorksheet();
            var rows = ws.Rows();

            rows.Height = 30;

            Assert.AreEqual(30, ws.Row(11).Height, XLHelper.Epsilon);
            Assert.AreEqual(30, ws.RowHeight, XLHelper.Epsilon);
        }

        [Test]
        public void PreserveWorksheetRowHeightWhenNotAllRowsChanged()
        {
            var ws = new XLWorkbook().AddWorksheet();
            var defaultRowHeight = ws.RowHeight;
            var rows = ws.Rows(1, XLHelper.MaxRowNumber);

            rows.Height = 30;

            Assert.AreEqual(30, ws.Row(11).Height, XLHelper.Epsilon);
            Assert.AreEqual(defaultRowHeight, ws.RowHeight, XLHelper.Epsilon);
        }

        [Test]
        public void PreserveWorksheetRowHeightWhenUsedRowsChanged()
        {
            var ws = new XLWorkbook().AddWorksheet();
            ws.Cells("A1:E5").Value = "Not empty";
            var defaultRowHeight = ws.RowHeight;
            var rows = ws.RowsUsed(XLCellsUsedOptions.Contents);

            rows.Height = 30;

            Assert.AreEqual(30, ws.Row(3).Height, XLHelper.Epsilon);
            Assert.AreEqual(defaultRowHeight, ws.Row(11).Height, XLHelper.Epsilon);
            Assert.AreEqual(defaultRowHeight, ws.RowHeight, XLHelper.Epsilon);
        }

        [Test, Issue("188")]
        public void Group_of_rows_sets_the_outline_level_of_the_rows()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            Assert.AreEqual(0, ws.GetMaxRowOutline());

            ws.Rows(2, 4).Group();
            ws.Rows(2, 3).Group();

            Assert.AreEqual(2, ws.GetMaxRowOutline());
            Assert.AreEqual(0, ws.GetMaxColumnOutline());

            ws.Rows(2, 3).Ungroup();
            Assert.AreEqual(1, ws.GetMaxRowOutline());

            ws.Rows(2, 4).Ungroup();
            Assert.AreEqual(0, ws.GetMaxRowOutline());
        }

        [Test, Issue("188")]
        public void Maximum_outline_level_of_a_row_is_7()
        {
            using var wb = new XLWorkbook();
            var row = wb.AddWorksheet().Row(1);
            row.OutlineLevel = 7;
            row.Group();

            Assert.AreEqual(7, row.OutlineLevel);
            Assert.Throws<ArgumentOutOfRangeException>(() => row.OutlineLevel = 8);
            Assert.Throws<ArgumentOutOfRangeException>(() => row.OutlineLevel = -1);
        }

        [Test, Issue("188")]
        public void Load_changes_a_too_large_outline_level_to_the_maximum()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Row(1).OutlineLevel = 7;
                ws.Column(1).OutlineLevel = 7;
                wb.SaveAs(ms);
            }

            using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, true))
            {
                var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open()))
                    xml = reader.ReadToEnd();

                entry.Delete();
                Assert.AreEqual(3, xml.Split("outlineLevel=\"7\"").Length);
                using var writer = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
                writer.Write(xml.Replace("outlineLevel=\"7\"", "outlineLevel=\"8\""));
            }

            ms.Position = 0;
            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual(7, loaded.Worksheets.First().Row(1).OutlineLevel);
            Assert.AreEqual(7, loaded.Worksheets.First().Column(1).OutlineLevel);
        }

        [Test, Issue("188")]
        public void Inserted_rows_keep_the_height_after_a_save()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Row(2).Height = 40;
                ws.Row(2).InsertRowsBelow(1);
                Assert.AreEqual(40, ws.Row(3).Height);
                wb.SaveAs(ms);
            }

            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual(40, loaded.Worksheets.First().Row(3).Height);
        }

        [TestCase(-90, 90)]
        [TestCase(-45, 45)]
        [Issue("188")]
        public void Height_for_negative_text_rotation_is_the_height_for_the_positive_rotation(int rotation, int positiveRotation)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").SetValue("A long text for a cell").Style.Alignment.TextRotation = rotation;
            ws.Cell("A2").SetValue("A long text for a cell").Style.Alignment.TextRotation = positiveRotation;

            ws.Rows(1, 2).AdjustToContents();

            Assert.AreEqual(ws.Row(2).Height, ws.Row(1).Height);
            Assert.That(ws.Row(1).Height, Is.GreaterThan(3 * ws.RowHeight));
        }

        [Test, Issue("188")]
        public void Collapse_and_expand_accept_the_outline_levels_of_the_file_format()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Row(1).OutlineLevel = 7;
            ws.Column(1).OutlineLevel = 7;

            ws.CollapseRows();
            ws.CollapseColumns();
            Assert.IsTrue(ws.Row(1).IsHidden);
            Assert.IsTrue(ws.Column(1).IsHidden);

            ws.ExpandRows();
            ws.ExpandColumns();
            Assert.IsFalse(ws.Row(1).IsHidden);
            Assert.IsFalse(ws.Column(1).IsHidden);

            Assert.Throws<ArgumentOutOfRangeException>(() => ws.CollapseRows(8));
            Assert.Throws<ArgumentOutOfRangeException>(() => ws.CollapseColumns(8));
            Assert.Throws<ArgumentOutOfRangeException>(() => ws.ExpandRows(8));
            Assert.Throws<ArgumentOutOfRangeException>(() => ws.ExpandColumns(8));
        }

        [Test]
        [Issue("216")]
        public void Inserted_rows_have_the_format_of_the_row_above([Values] bool insertAbove, [Values] bool isLoaded)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 1;
            ws.Column(3).Width = 20;
            ws.Column(4).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Row(2).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Cell("E2").Style.Fill.BackgroundColor = XLColor.Green;
            ws.Range("G2:H2").Merge();
            ws.Row(3).Height = 30;
            using var file = PackageEditor.Save(wb);
            using var loaded = new XLWorkbook(file);
            var sheet = (isLoaded ? loaded : wb).Worksheet(1);

            var rows = insertAbove ? sheet.Row(3).InsertRowsAbove(2) : sheet.Row(2).InsertRowsBelow(2);

            Assert.AreEqual(new[] { 3, 4 }, rows.Select(row => row.RowNumber()).ToArray());
            AssertFormats(sheet);
            using var saved = PackageEditor.Save(sheet.Workbook);
            using var reloaded = new XLWorkbook(saved);
            AssertFormats(reloaded.Worksheet(1));

            static void AssertFormats(IXLWorksheet ws)
            {
                for (var row = 2; row <= 4; ++row)
                {
                    foreach (var column in new[] { "A", "B", "C", "D", "F", "G", "H", "Z" })
                        Assert.AreEqual(XLColor.Red, ws.Cell($"{column}{row}").Style.Fill.BackgroundColor, $"{column}{row}");

                    Assert.AreEqual(XLColor.Green, ws.Cell($"E{row}").Style.Fill.BackgroundColor);
                }

                Assert.AreEqual(30, ws.Row(5).Height);
                Assert.AreEqual(XLColor.Blue, ws.Cell("D5").Style.Fill.BackgroundColor);
                Assert.AreEqual(ws.Style.Fill.BackgroundColor, ws.Cell("C5").Style.Fill.BackgroundColor);
            }
        }

        [Test]
        [Issue("216")]
        public void Inserted_row_below_a_row_without_a_format_has_the_format_of_the_columns()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Column(3).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Column(4).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Cell("D2").Style.Fill.BackgroundColor = XLColor.Green;

            ws.Row(2).InsertRowsBelow(1);
            ws.Row(3).Style.Font.Bold = true;

            Assert.AreEqual((XLColor.Blue, XLColor.Green), (ws.Cell("C3").Style.Fill.BackgroundColor, ws.Cell("D3").Style.Fill.BackgroundColor));
            Assert.True(ws.Cell("C3").Style.Font.Bold);
        }

        [Test]
        [Issue("216")]
        public void Row_inserted_above_the_last_row_has_the_format_of_the_row_above()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Column(3).Width = 20;
            ws.Row(1048575).Style.Fill.BackgroundColor = XLColor.Red;

            ws.Row(1048576).InsertRowsAbove(1);

            Assert.AreEqual((XLColor.Red, XLColor.Red), (ws.Cell("B1048576").Style.Fill.BackgroundColor, ws.Cell("C1048576").Style.Fill.BackgroundColor));
        }

        [Test]
        [Issue("216")]
        public void Insert_above_the_first_row_keeps_the_format_of_the_moved_row([Values] bool isLoaded)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Column(3).Width = 20;
            ws.Column(4).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Row(1).Style.Fill.BackgroundColor = XLColor.Red;
            using var file = PackageEditor.Save(wb);
            using var loaded = new XLWorkbook(file);
            var sheet = (isLoaded ? loaded : wb).Worksheet(1);

            sheet.Row(1).InsertRowsAbove(2);

            foreach (var column in new[] { "A", "C", "D", "Z" })
                Assert.AreEqual(XLColor.Red, sheet.Cell($"{column}3").Style.Fill.BackgroundColor, column);

            Assert.AreEqual(sheet.Style.Fill.BackgroundColor, sheet.Cell("C1").Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Blue, sheet.Cell("D2").Style.Fill.BackgroundColor);
            Assert.AreEqual(XLColor.Blue, sheet.Cell("D4").Style.Fill.BackgroundColor);
        }
    }
}
