using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

namespace ClosedXML.Tests
{
    [TestFixture]
    public class AutoFilterTests
    {
        [Test]
        [Issue("183")]
        public void Delete_of_a_column_after_the_filtered_column_keeps_the_condition()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B1").InsertData(new object[] { ("X", "Y", "Z"), (1, 2, 3), (4, 5, 6) });
            var autoFilter = ws.Range("B1:D3").SetAutoFilter();
            autoFilter.Column(1).AddFilter(1);

            ws.Column(3).Delete();

            CollectionAssert.AreEqual(new[] { 1 }, ((XLAutoFilter)autoFilter).Columns.Keys);
            Assert.IsFalse(autoFilter.Sorted);
        }

        [TestCase(false)]
        [TestCase(true)]
        [Issue("183")]
        public void Conditions_of_a_filter_move_with_their_columns(bool isTable)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B1").InsertData(new object[] { ("X", "Y", "Z"), (1, 2, 3), (4, 5, 6) });
            var autoFilter = isTable ? ws.Range("B1:D3").CreateTable().AutoFilter : ws.Range("B1:D3").SetAutoFilter();
            autoFilter.Column(2).AddFilter(2);
            autoFilter.Column(3).AddFilter(3);
            autoFilter.Sort(3);
            AssertColumns(2, 3);

            // An insert before the filter or in some rows of the filter does not change the numbers.
            ws.Column(1).InsertColumnsBefore(1);
            ws.Column(3).InsertColumnsBefore(1);
            AssertColumns(2, 3);
            ws.Range("E5:E5").InsertColumnsBefore(1);
            ws.Range("E5:E5").Delete(XLShiftDeletedCells.ShiftCellsLeft);
            AssertColumns(2, 3);

            // The filter is in D1:F3.
            ws.Column(5).InsertColumnsBefore(2);
            AssertColumns(4, 5);
            autoFilter.Reapply();
            Assert.IsFalse(ws.Row(2).IsHidden);
            Assert.IsTrue(ws.Row(3).IsHidden);

            ws.Column(5).Delete();
            ws.Column(1).Delete();
            AssertColumns(3, 4);

            // The filter is in C1:F3. Delete the first column and the column before the filter.
            ws.Columns(2, 3).Delete();
            AssertColumns(2, 3);

            // The filter is in B1:D3.
            ws.Column(3).Delete();
            CollectionAssert.AreEqual(new[] { 2 }, ((XLAutoFilter)autoFilter).Columns.Keys);
            Assert.AreEqual(2, autoFilter.SortColumn);
            Assert.IsTrue(autoFilter.Sorted);

            ws.Column(3).Delete();
            CollectionAssert.IsEmpty(((XLAutoFilter)autoFilter).Columns.Keys);
            Assert.IsFalse(autoFilter.Sorted);

            void AssertColumns(int first, int second)
            {
                CollectionAssert.AreEqual(new[] { first, second }, ((XLAutoFilter)autoFilter).Columns.Keys);
                Assert.AreEqual(second, autoFilter.SortColumn);
            }
        }

        [Test]
        public void AutoFilterExpandsWithTable()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");

                ws.FirstCell().SetValue("Categories")
                    .CellBelow().SetValue("1")
                    .CellBelow().SetValue("2");

                IXLTable table = ws.RangeUsed().CreateTable();

                var listOfArr = new List<Int32>();
                listOfArr.Add(3);
                listOfArr.Add(4);
                listOfArr.Add(5);
                listOfArr.Add(6);

                table.DataRange.InsertRowsBelow(listOfArr.Count - table.DataRange.RowCount());
                table.DataRange.FirstCell().InsertData(listOfArr);

                Assert.AreEqual("A1:A5", table.AutoFilter.Range.RangeAddress.ToStringRelative());
                Assert.AreEqual(5, table.AutoFilter.VisibleRows.Count());
            }
        }

        [Test]
        public void AutoFilterSortWhenNotInFirstRow()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");

                ws.Cell(3, 3).SetValue("Names")
                    .CellBelow().SetValue("Manuel")
                    .CellBelow().SetValue("Carlos")
                    .CellBelow().SetValue("Dominic");
                ws.RangeUsed().SetAutoFilter().Sort();
                Assert.AreEqual("Carlos", ws.Cell(4, 3).GetText());
            }
        }

        [Test]
        public void CanClearAutoFilter()
        {
            var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("AutoFilter");
            ws.Cell("A1").Value = "Names";
            ws.Cell("A2").Value = "John";
            ws.Cell("A3").Value = "Hank";
            ws.Cell("A4").Value = "Dagny";

            ws.AutoFilter.Clear(); // We should be able to clear a filter even if it hasn't been set.
            Assert.That(!ws.AutoFilter.IsEnabled);

            ws.RangeUsed().SetAutoFilter();
            Assert.That(ws.AutoFilter.IsEnabled);

            ws.AutoFilter.Clear();
            Assert.That(!ws.AutoFilter.IsEnabled);
        }

        [Test]
        public void CanClearAutoFilter2()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("AutoFilter");
                ws.Cell("A1").Value = "Names";
                ws.Cell("A2").Value = "John";
                ws.Cell("A3").Value = "Hank";
                ws.Cell("A4").Value = "Dagny";

                ws.SetAutoFilter(false);
                Assert.That(!ws.AutoFilter.IsEnabled);

                ws.RangeUsed().SetAutoFilter();
                Assert.That(ws.AutoFilter.IsEnabled);

                ws.RangeUsed().SetAutoFilter(false);
                Assert.That(!ws.AutoFilter.IsEnabled);
            }
        }

        [Test]
        public void CanCopyAutoFilterToNewSheetOnNewWorkbook()
        {
            using (var ms1 = new MemoryStream())
            using (var ms2 = new MemoryStream())
            {
                using (var wb1 = new XLWorkbook())
                using (var wb2 = new XLWorkbook())
                {
                    var ws = wb1.Worksheets.Add("AutoFilter");
                    ws.Cell("A1").Value = "Names";
                    ws.Cell("A2").Value = "John";
                    ws.Cell("A3").Value = "Hank";
                    ws.Cell("A4").Value = "Dagny";

                    ws.RangeUsed().SetAutoFilter();

                    wb1.SaveAs(ms1);

                    ws.CopyTo(wb2, ws.Name);
                    wb2.SaveAs(ms2);
                }

                using (var wb2 = new XLWorkbook(ms2))
                {
                    Assert.IsTrue(wb2.Worksheets.First().AutoFilter.IsEnabled);
                }
            }
        }

        [Test]
        public void CannotAddAutoFilterOverExistingTable()
        {
            using var wb = new XLWorkbook();

            var data = Enumerable.Range(1, 10).Select(i => new
            {
                Index = i,
                String = $"String {i}"
            });

            var ws = wb.AddWorksheet();
            ws.FirstCell().InsertTable(data);

            Assert.Throws<InvalidOperationException>(() => ws.RangeUsed().SetAutoFilter());
        }

        [Test]
        [TestCase("A1:A4")]
        [TestCase("A1:B4")]
        [TestCase("A1:C4")]
        public void AutoFilterRangeRemainsValidOnInsertColumn(string rangeAddress)
        {
            //Arrange
            using (var ms1 = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("AutoFilter");
                    ws.Cell("A1").Value = "Ids";
                    ws.Cell("B1").Value = "Names";
                    ws.Cell("B2").Value = "John";
                    ws.Cell("B3").Value = "Hank";
                    ws.Cell("B4").Value = "Dagny";
                    ws.Cell("C1").Value = "Phones";

                    ws.Range("B1:B4").SetAutoFilter(true);

                    //Act
                    var range = ws.Range(rangeAddress);
                    range.InsertColumnsBefore(1);

                    //Assert
                    Assert.IsTrue(ws.AutoFilter.Range.RangeAddress.IsValid);
                }
            }
        }

        [Test]
        public void AutoFilterVisibleRows()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");

                ws.Cell(3, 3).SetValue("Names")
                    .CellBelow().SetValue("Manuel")
                    .CellBelow().SetValue("Carlos")
                    .CellBelow().SetValue("Dominic");

                var autoFilter = ws.RangeUsed()
                    .SetAutoFilter();

                autoFilter.Column(1).AddFilter("Carlos");

                Assert.AreEqual("Carlos", ws.Cell(5, 3).GetText());
                Assert.AreEqual(2, autoFilter.VisibleRows.Count());
                Assert.AreEqual(3, autoFilter.VisibleRows.First().WorksheetRow().RowNumber());
                Assert.AreEqual(5, autoFilter.VisibleRows.Last().WorksheetRow().RowNumber());
            }
        }

        [Test]
        public void ReapplyAutoFilter()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");

                ws.Cell(3, 3).SetValue("Names")
                    .CellBelow().SetValue("Manuel")
                    .CellBelow().SetValue("Carlos")
                    .CellBelow().SetValue("Dominic")
                    .CellBelow().SetValue("Jose");

                var autoFilter = ws.RangeUsed()
                    .SetAutoFilter();

                autoFilter.Column(1).AddFilter("Carlos");

                Assert.AreEqual(3, autoFilter.HiddenRows.Count());

                // Unhide the rows so that the table is out of sync with the filter
                autoFilter.HiddenRows.ForEach(r => r.WorksheetRow().Unhide());
                Assert.False(autoFilter.HiddenRows.Any());

                autoFilter.Reapply();
                Assert.AreEqual(3, autoFilter.HiddenRows.Count());
            }
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#2811")]
        public void Reapply_does_nothing_when_autofilter_is_not_enabled()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Header";
            ws.Cell("A2").Value = "Value";

            IXLAutoFilter result = null;
            Assert.DoesNotThrow(() => result = ws.AutoFilter.Reapply());

            Assert.That(result, Is.SameAs(ws.AutoFilter));
            Assert.That(ws.AutoFilter.IsEnabled, Is.False);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#2811")]
        public void Clearing_filter_column_with_reapply_does_nothing_when_autofilter_is_not_enabled()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            var column = ((XLAutoFilter)ws.AutoFilter).Column(1);

            Assert.DoesNotThrow(() => column.Clear(reapply: true));
        }

        [Test]
        public void CanLoadAutoFilterWithThousandsSeparator()
        {
            var backupCulture = Thread.CurrentThread.CurrentCulture;

            try
            {
                // Set thread culture to French, which should format numbers using a space as thousands separator
                var culture = CultureInfo.CreateSpecificCulture("fr-FR");

                // The value in sheet that will be compared with autofilter value is a number
                // `10000`. That number will be formatted using culture to `10 000.00` thanks to
                // modified properties of culture - period instead of a comma for decimal separator
                // and space as group separator. The formatted number will thus match with the
                // filter value.
                culture.NumberFormat.NumberDecimalSeparator = ".";
                culture.NumberFormat.NumberGroupSeparator = " ";

                Thread.CurrentThread.CurrentCulture = culture;

                using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\AutoFilter\AutoFilterWithThousandsSeparator.xlsx")))
                using (var wb = new XLWorkbook(stream))
                {
                    var ws = wb.Worksheets.First();

                    // Regular filter compares values as strings, doesn't convert to XLCellValue,
                    // so the value is read from the file as a text despite looking like a number.
                    Assert.AreEqual("10 000.00", ((XLAutoFilter)ws.AutoFilter).Column(1).Single().Value);
                    Assert.AreEqual(2, ws.AutoFilter.VisibleRows.Count());

                    ws.AutoFilter.Reapply();
                    Assert.AreEqual(2, ws.AutoFilter.VisibleRows.Count());
                }

                Thread.CurrentThread.CurrentCulture = CultureInfo.CreateSpecificCulture("en-US");

                using (var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\AutoFilter\AutoFilterWithThousandsSeparator.xlsx")))
                using (var wb = new XLWorkbook(stream))
                {
                    var ws = wb.Worksheets.First();
                    Assert.AreEqual("10 000.00", ((XLAutoFilter)ws.AutoFilter).Column(1).Single().Value);

                    var v = ws.AutoFilter.VisibleRows.Select(r => r.FirstCell().Value).ToList();
                    Assert.AreEqual(2, ws.AutoFilter.VisibleRows.Count());

                    ws.AutoFilter.Reapply();
                    Assert.AreEqual(1, ws.AutoFilter.VisibleRows.Count());
                }
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = backupCulture;
            }
        }

        [Test]
        [Issue("35")]
        public void Custom_filter_saves_number_operand_with_round_trip_text()
        {
            // A text with 15 significant digits is 0.3. With that text, the filter shows the cell with 0.1 + 0.2,
            // because that value is greater than 0.3.
            var operand = 0.1 + 0.2;
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Cell("A1").Value = "Number";
                ws.Cell("A2").Value = 0.3;
                ws.Cell("A3").Value = operand;
                ws.Cell("A4").Value = 0.31;
                ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(operand);
                wb.SaveAs(ms);
            }

            using (var document = SpreadsheetDocument.Open(ms, false))
            {
                var worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet;
                var customFilter = worksheet.Descendants<CustomFilter>().Single();
                Assert.AreEqual("0.30000000000000004", customFilter.Val!.Value);
            }

            using (var wb = new XLWorkbook(ms))
            {
                var autoFilter = wb.Worksheet(1).AutoFilter;
                autoFilter.Reapply();
                Assert.AreEqual(new[] { 2, 3 }, autoFilter.HiddenRows.Select(r => r.RowNumber()).ToArray());
            }
        }

        [Test]
        public void Issue1917NotContainsFilter()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("Test");
                    ws.Cell(1, 1).SetValue("StringCol");

                    for (var i = 0; i < 5; i++)
                    {
                        ws.Cell(i + 2, 1).SetValue($"String{i}");
                    }

                    var autoFilter = ws.RangeUsed()
                        .SetAutoFilter();

                    autoFilter.Column(1).NotContains("String3");
                    Assert.AreEqual(1, autoFilter.HiddenRows.Count());

                    wb.SaveAs(ms);
                }

                ms.Position = 0;
                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.Worksheet("Test");
                    var autoFilter = ws.AutoFilter;

                    autoFilter.Reapply();
                    Assert.AreEqual(1, autoFilter.HiddenRows.Count());
                }
            }
        }

        [Test]
        [TestCase("ends")]
        [TestCase("begins")]
        [TestCase("equal")]
        [TestCase("contains")]
        public void NotStringFilter(string type)
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("Test");
                    ws.Cell(1, 1).SetValue("StringCol");

                    for (var i = 0; i < 5; i++)
                    {
                        ws.Cell(i + 2, 1).SetValue($"{i}-String{i}");
                    }

                    ws.Columns().AdjustToContents();
                    var autoFilter = ws.RangeUsed()
                        .SetAutoFilter();

                    switch (type)
                    {
                        case "ends":
                            autoFilter.Column(1).NotEndsWith("3");
                            break;
                        case "begins":
                            autoFilter.Column(1).NotBeginsWith("3");
                            break;
                        case "equal":
                            autoFilter.Column(1).NotEqualTo("3-String3");
                            break;
                        case "contains":
                            autoFilter.Column(1).NotContains("3-");
                            break;
                    }
                    Assert.AreEqual(1, autoFilter.HiddenRows.Count());

                    wb.SaveAs(ms);
                }

                ms.Position = 0;
                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.Worksheet("Test");
                    var autoFilter = ws.AutoFilter;

                    autoFilter.Reapply();
                    Assert.AreEqual(1, autoFilter.HiddenRows.Count());
                }
            }
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#2629")]
        public void Column_without_filter_is_not_saved()
        {
            // The Column method adds a filter column with the type None. Such a column has no
            // filter condition, so the saved autoFilter element has no filterColumn for it.
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Cell("A1").Value = "Header";
                ws.Cell("A2").Value = 1;
                ws.Cell("B1").Value = "Other";
                ws.Cell("B2").Value = 2;
                var autoFilter = ws.Range("A1:B2").SetAutoFilter();
                Assert.AreEqual(XLFilterType.None, autoFilter.Column(1).FilterType);
                autoFilter.Column(2).AddFilter(2);
                wb.SaveAs(ms);
            }

            ms.Position = 0;
            using (var wb = new XLWorkbook(ms))
            {
                var autoFilter = wb.Worksheets.Single().AutoFilter;
                Assert.True(autoFilter.IsEnabled);
                Assert.AreEqual("A1:B2", autoFilter.Range.RangeAddress.ToStringRelative());
                Assert.AreEqual(XLFilterType.None, autoFilter.Column(1).FilterType);
                Assert.AreEqual(XLFilterType.Regular, autoFilter.Column(2).FilterType);
            }
        }

        [Test]
        [Issue("64")]
        public void Autofilter_without_range_throws_for_rows()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            Assert.IsNull(ws.AutoFilter.Range);
            Assert.Throws<InvalidOperationException>(() => ws.AutoFilter.VisibleRows.ToList());
            Assert.Throws<InvalidOperationException>(() => ws.AutoFilter.HiddenRows.ToList());
        }

        [Test]
        [Issue("64")]
        public void Clear_of_enabled_autofilter_without_range_only_disables_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.AutoFilter.IsEnabled = true;

            ws.AutoFilter.Clear();

            Assert.IsFalse(ws.AutoFilter.IsEnabled);
        }

        [Test]
        [Issue("64")]
        public void Table_can_be_created_when_enabled_autofilter_has_no_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { ("Name", "Count"), ("A", 1) });
            ws.AutoFilter.IsEnabled = true;

            var table = ws.Range("A1:B2").CreateTable();

            Assert.AreEqual("A1:B2", table.RangeAddress.ToString());
        }

        [Test]
        [Issue("64")]
        public void Worksheet_copy_with_enabled_autofilter_without_range_has_no_autofilter_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.AutoFilter.IsEnabled = true;

            var copy = ws.CopyTo("Copy");

            Assert.IsNull(copy.AutoFilter.Range);
        }

        [Test]
        [Issue("64")]
        public void Load_of_a_regular_filter_without_a_value_gives_an_empty_text()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                ws.Cell("A1").Value = "Name";
                ws.Cell("A2").Value = "x";
                ws.Range("A1:A2").SetAutoFilter().Column(1).AddFilter("x");
                wb.SaveAs(stream);
            }

            using (var document = SpreadsheetDocument.Open(stream, true))
            {
                var worksheet = document.WorkbookPart.WorksheetParts.Single().Worksheet;
                worksheet.Descendants<Filter>().Single().Val = null;
            }

            using (var wb = new XLWorkbook(stream))
            {
                var filterColumn = (XLFilterColumn)wb.Worksheet("Sheet1").AutoFilter.Column(1);
                Assert.AreEqual(XLFilterType.Regular, filterColumn.FilterType);
                Assert.That(filterColumn.Select(f => f.Value), Is.EqualTo(new object[] { String.Empty }));
            }
        }
    }
}
