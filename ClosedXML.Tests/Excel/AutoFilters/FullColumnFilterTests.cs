using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters
{
    /// <summary>
    /// A range that ends at the last row of the sheet has more than a million rows. The filter must not go through the blank rows
    /// below the last used row. It also must not create a row object for each of them.
    /// </summary>
    [TestFixture]
    [Issue("304")]
    public class FullColumnFilterTests
    {
        /// <summary>
        /// Excel 16 for Windows has the range A4:B1048575 after the delete. A condition then hides all blank rows below the data.
        /// </summary>
        [Test]
        [Issue("310")]
        public void Range_to_the_last_row_has_its_own_end_after_a_delete_of_a_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A5").InsertData(new object[] { "Head", 1, 2, 3 });
            var filter = ws.Range("A5:B1048576").SetAutoFilter();

            ws.Row(4).Delete();
            filter.Column(1).AddFilter(1);

            Assert.AreEqual("A4:B1048575", filter.Range.RangeAddress.ToString());
            Assert.AreEqual((false, true, true, true, false), (ws.Row(5).IsHidden, ws.Row(6).IsHidden, ws.Row(8).IsHidden, ws.Row(1048575).IsHidden, ws.Row(1048576).IsHidden));
        }

        [Test]
        public void Condition_hides_only_used_rows([Values] bool isTable)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, "a", "b", "a");
            var filter = isTable ? ws.Column(1).AsRange().CreateTable("T").AutoFilter : ws.Column(1).AsRange().SetAutoFilter();

            filter.Column(1).EqualTo("a");

            CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
            CollectionAssert.AreEqual(new[] { 3 }, filter.HiddenRows.Select(row => row.RowNumber()));
            CollectionAssert.AreEqual(new[] { "A1:A1", "A2:A2", "A4:A4" }, filter.VisibleRows.Select(row => row.RangeAddress.ToString()));

            // A visible row without properties needs no row object.
            CollectionAssert.AreEqual(new[] { 3 }, ((XLWorksheet)ws).Internals.RowsCollection.Keys);
        }

        [Test]
        public void Save_does_not_write_the_blank_rows()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = AddData(wb, "a", "b");
                ws.Column(1).AsRange().SetAutoFilter().Column(1).EqualTo("a");
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var sheet = loaded.Worksheet("Data");
            Assert.AreEqual(3, ((XLWorksheet)sheet).Internals.RowsCollection.Keys.Max());

            sheet.AutoFilter.Column(1).EqualTo("b");
            CollectionAssert.AreEqual(new[] { 2 }, GetHiddenRows(sheet));
        }

        [TestCase("value")]
        [TestCase("formula")]
        [TestCase("empty text")]
        [TestCase("spill range")]
        public void Used_cell_in_any_column_makes_the_rows_above_it_data_rows(string content)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, "a");
            var cell = ws.Cell("C5");
            switch (content)
            {
                case "value":
                    cell.Value = 1;
                    break;
                case "formula":
                    cell.FormulaA1 = "1+1";
                    break;
                case "empty text":
                    cell.Value = string.Empty;
                    break;
                default:
                    ws.Cell("C4").SetDynamicFormulaA1("SEQUENCE(2)");
                    _ = ws.Cell("C4").Value;
                    break;
            }

            ws.Column(1).AsRange().SetAutoFilter().Column(1).EqualTo("a");

            CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetHiddenRows(ws));
        }

        [Test]
        public void Cell_with_only_a_format_does_not_make_a_data_row()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, "a", "b");
            ws.Cell("A9").Value = 1;
            ws.Cell("A9").Value = Blank.Value;
            ws.Cell("A9").Style.Fill.BackgroundColor = XLColor.Red;

            ws.Column(1).AsRange().SetAutoFilter().Column(1).EqualTo("a");

            CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
        }

        [Test]
        public void Reapply_shows_the_rows_below_the_last_used_row()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, "a", "b", "a", "b", "b");
            var filter = ws.Column(1).AsRange().SetAutoFilter();
            filter.Column(1).EqualTo("a");
            CollectionAssert.AreEqual(new[] { 3, 5, 6 }, GetHiddenRows(ws));

            // Without data, no condition could show the rows 5 and 6 again.
            ws.Range("A5:A6").Clear();
            ws.Row(100).Hide();
            CollectionAssert.AreEqual(new[] { 3, 5, 6, 100 }, filter.HiddenRows.Select(row => row.RowNumber()));

            filter.Reapply();

            CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
        }

        [Test]
        public void Range_below_the_first_row_does_not_change_the_rows_above_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").InsertData(new[] { "h", "a", "b" });
            ws.Rows(1, 3).Hide();
            var filter = ws.Range(3, 2, XLHelper.MaxRowNumber, 3).SetAutoFilter();

            filter.Column(1).EqualTo("b");
            CollectionAssert.AreEqual(new[] { 1, 2, 3, 4 }, GetHiddenRows(ws));
            CollectionAssert.AreEqual(new[] { "B3:C3", "B4:C4" }, filter.HiddenRows.Select(row => row.RangeAddress.ToString()));

            // The clear also shows the header row.
            filter.Clear();
            CollectionAssert.AreEqual(new[] { 1, 2 }, GetHiddenRows(ws));
        }

        [Test]
        public void Filter_without_data_below_the_header_hides_no_row([Values] bool hasHeader)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            if (hasHeader)
                ws.Cell("A1").Value = "h";

            var filter = ws.Column(1).AsRange().SetAutoFilter();
            filter.Column(1).EqualTo("a");
            filter.Sort(1);

            Assert.IsEmpty(GetHiddenRows(ws));
            Assert.AreEqual(1, filter.VisibleRows.Single().RowNumber());
        }

        [Test]
        public void Range_with_its_own_end_has_blank_data_rows()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, "a", "b");
            var filter = ws.Range("A1:A5").SetAutoFilter();
            Assert.AreEqual(5, filter.VisibleRows.Count());

            filter.Column(1).EqualTo("a");

            CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetHiddenRows(ws));
        }

        [TestCase(XLSortOrder.Ascending, true, "1,2,3,")]
        [TestCase(XLSortOrder.Descending, true, "3,2,1,")]
        [TestCase(XLSortOrder.Descending, false, ",3,2,1")]
        public void Sort_does_not_move_the_blank_rows_below_the_last_used_row(XLSortOrder order, bool ignoreBlanks, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, 2, Blank.Value, 3, 1);

            ws.Column(1).AsRange().SetAutoFilter().Sort(1, order, ignoreBlanks: ignoreBlanks);

            Assert.AreEqual(expected, string.Join(",", ws.Range("A2:A5").Cells().Select(cell => cell.Value.ToString())));
            Assert.IsEmpty(((XLWorksheet)ws).Internals.RowsCollection.Keys);
        }

        [Test]
        public void Sort_uses_the_rows_of_a_spill_range_that_is_not_calculated()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb, 2, Blank.Value, 1);
            ws.Cell("C2").SetDynamicFormulaA1("SEQUENCE(5)");

            ws.Column(1).AsRange().SetAutoFilter().Sort(1, XLSortOrder.Descending, ignoreBlanks: false);

            Assert.AreEqual(",,,2,1", string.Join(",", ws.Range("A2:A6").Cells().Select(cell => cell.Value.ToString())));
        }

        private static IXLWorksheet AddData(XLWorkbook wb, params XLCellValue[] values)
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "h";
            for (var i = 0; i < values.Length; ++i)
                ws.Cell(i + 2, 1).Value = values[i];

            return ws;
        }

        private static int[] GetHiddenRows(IXLWorksheet ws)
        {
            // Do not create row objects.
            return ((XLWorksheet)ws).Internals.RowsCollection.Where(pair => pair.Value.IsHidden).Select(pair => pair.Key).Order().ToArray();
        }
    }
}
