using System;
using System.IO;
using System.Linq;
using System.Reflection;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges
{
    /// <summary>
    /// An insert moves the last cells of the sheet out of the sheet. An address in a file must be in the sheet, so each
    /// part of the sheet keeps only its cells that stay.
    /// </summary>
    [TestFixture]
    public class InsertOutOfSheetTests
    {
        private static readonly (string Name, Action<IXLWorksheet> Insert, string Address, string Expected)[] Inserts =
        [
            ("rows, two rows stay", ws => ws.Row(1).InsertRowsAbove(1), "A1048574:B1048576", "A1048575:B1048576"),
            ("rows, no row stays", ws => ws.Row(1).InsertRowsAbove(3), "A1048574:B1048576", null),
            ("rows below, many rows stay", ws => ws.Row(1).InsertRowsBelow(1), "A5:B1048576", "A6:B1048576"),
            ("rows in the area", ws => ws.Row(1048575).InsertRowsAbove(1), "A1048574:B1048576", "A1048574:B1048576"),
            ("cells down, two rows stay", ws => ws.Range("A1:B1").InsertRowsAbove(1), "A1048574:B1048576", "A1048575:B1048576"),
            ("cells down, no row stays", ws => ws.Range("A1:B1").InsertRowsAbove(4), "A1048574:B1048576", null),
            ("other cells down", ws => ws.Range("C1:D1").InsertRowsAbove(4), "A1048574:B1048576", "A1048574:B1048576"),
            ("columns, one column stays", ws => ws.Column(1).InsertColumnsBefore(1), "XFC1:XFD3", "XFD1:XFD3"),
            ("columns, no column stays", ws => ws.Column(1).InsertColumnsBefore(2), "XFC1:XFD3", null),
            ("cells to the right, one column stays", ws => ws.Range("A1:A3").InsertColumnsBefore(1), "XFC1:XFD3", "XFD1:XFD3"),
            ("cells to the right, no column stays", ws => ws.Range("A1:A3").InsertColumnsBefore(3), "XFC1:XFD3", null)
        ];

        private static readonly (string Name, Action<IXLRange> Add, Func<IXLWorksheet, string> GetAddress)[] Parts =
        [
            ("print area", range => range.Worksheet.PageSetup.PrintAreas.Add(range.RangeAddress.ToString()),
                ws => GetAddress(ws.PageSetup.PrintAreas.SingleOrDefault())),
            ("filter", range => range.SetAutoFilter(), ws => GetAddress(ws.AutoFilter.IsEnabled ? ws.AutoFilter.Range : null)),
            ("merged range", range => range.Merge(), ws => GetAddress(ws.MergedRanges.SingleOrDefault())),
            ("table", range => range.CreateTable("T"), ws => GetAddress(ws.Tables.SingleOrDefault()))
        ];

        private static readonly TestCaseData[] InsertCases = Parts
            .SelectMany(part => Inserts
                // The save of a table with one million rows is slow.
                .Where(insert => part.Name != "table" || !insert.Name.Contains("many rows"))
                .Select(insert =>
                new TestCaseData(part.Add, part.GetAddress, insert.Insert, insert.Address, insert.Expected).SetArgDisplayNames(part.Name, insert.Name)))
            .ToArray();

        [TestCaseSource(nameof(InsertCases))]
        [Issue("205")]
        public void Part_of_the_sheet_keeps_only_the_cells_in_the_sheet(Action<IXLRange> add, Func<IXLWorksheet, string> getAddress, Action<IXLWorksheet> insert, string address, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            add(ws.Range(address));

            insert(ws);

            Assert.AreEqual(expected, getAddress(ws));
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(expected, getAddress(loaded.Worksheet(1)));
        }

        private static readonly TestCaseData[] FilterCases = new (string Name, Action<IXLWorksheet> Insert, int SortColumn, string Expected, int? ExpectedSortColumn)[]
        {
            ("columns before the filter", ws => ws.Column(1).InsertColumnsBefore(1), 3, "XFC1:XFD4", null),
            ("columns before the filter, sorted column stays", ws => ws.Column(1).InsertColumnsBefore(2), 1, "XFD1:XFD4", 1),
            ("columns in the filter", ws => ws.Column("XFC").InsertColumnsBefore(1), 3, "XFB1:XFD4", null),
            ("cells before the filter", ws => ws.Range("A1:A4").InsertColumnsBefore(1), 3, "XFC1:XFD4", null),
            ("cells in the filter", ws => ws.Range("XFC1:XFC9").InsertColumnsBefore(1), 1, "XFB1:XFD4", 1)
        }.SelectMany(x => new[] { false, true }.Select(isTable =>
            new TestCaseData(isTable, x.Insert, x.SortColumn, x.Expected, x.ExpectedSortColumn).SetArgDisplayNames(isTable ? "table" : "sheet", x.Name))).ToArray();

        [TestCaseSource(nameof(FilterCases))]
        [Issue("205")]
        public void Filter_loses_the_condition_and_the_sort_of_a_lost_column(bool isTable, Action<IXLWorksheet> insert, int sortColumn, string expected, int? expectedSortColumn)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFB1").InsertData(new object[] { ("a", "b", "c"), ("x", "x", "x"), ("y", "y", "y"), ("x", "y", "x") });
            var range = ws.Range("XFB1:XFD4");
            if (isTable)
                range.CreateTable("T");
            else
                range.SetAutoFilter();

            GetFilter(ws).Column(1).EqualTo("x", true);
            GetFilter(ws).Column(3).EqualTo("x", true);
            GetFilter(ws).Sort(sortColumn, XLSortOrder.Ascending, false, true);

            insert(ws);

            AssertFilter(GetFilter(ws));
            Assert.DoesNotThrow(() => GetFilter(ws).Reapply());
            using var loaded = SaveAndLoad(wb);
            AssertFilter(GetFilter(loaded.Worksheet(1)), hasSort: !isTable);

            XLAutoFilter GetFilter(IXLWorksheet sheet) => (XLAutoFilter)(isTable ? sheet.Tables.Single().AutoFilter : sheet.AutoFilter);

            // The load of a table does not read the sort.
            void AssertFilter(XLAutoFilter filter, bool hasSort = true)
            {
                Assert.AreEqual(expected, GetAddress(filter.Range));
                CollectionAssert.AreEqual(new[] { 1 }, filter.Columns.Keys);
                if (hasSort)
                    Assert.AreEqual(expectedSortColumn, filter.Sorted ? filter.SortColumn : null);
            }
        }

        private static readonly TestCaseData[] TableRowInserts = new (string Name, Action<IXLTable> Insert, string Expected)[]
        {
            ("rows below the last row", table => table.DataRange.LastRow().InsertRowsBelow(1), "A1048574:B1048576"),
            ("rows below the data", table => table.DataRange.InsertRowsBelow(1), "A1048574:B1048576"),
            ("rows above the last row", table => table.DataRange.LastRow().InsertRowsAbove(1), "A1048574:B1048576"),
            ("a larger number of rows", table => ((XLTable)table).ExpandTableRows(5), "A1048574:B1048576")
        }.Select(x => new TestCaseData(x.Insert, x.Expected).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(TableRowInserts))]
        [Issue("205")]
        public void Table_with_new_rows_ends_at_the_end_of_the_sheet(Action<IXLTable> insert, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1048574").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            var table = ws.Range("A1048574:B1048576").CreateTable("T");

            insert(table);

            Assert.AreEqual(expected, GetAddress(table));
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(expected, GetAddress(loaded.Worksheet(1).Table("T")));
        }

        [Test]
        [Issue("205")]
        public void Table_keeps_its_totals_row_after_the_cells_of_the_row_move_to_the_right()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFC1").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            var table = ws.Range("XFC1:XFD3").CreateTable("T");
            table.ShowTotalsRow = true;

            // The table does not move, because the other rows do not move.
            ws.Range("A4").InsertColumnsBefore(2);

            Assert.AreEqual("XFC1:XFD4", GetAddress(table));
            Assert.IsTrue(table.ShowTotalsRow);
        }

        [Test]
        [Issue("205")]
        public void Insert_of_cells_that_do_not_fit_in_the_sheet_changes_nothing([Values] bool rows)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "XFD1048576";
            ws.Cell("XFD1048576").Value = 1;
            var range = ws.Range("XFD1048576:XFD1048576");

            if (rows)
                Assert.Throws<ArgumentOutOfRangeException>(() => range.InsertRowsAbove(2));
            else
                Assert.Throws<ArgumentOutOfRangeException>(() => range.InsertColumnsBefore(2));

            Assert.AreEqual("XFD1048576", ws.Cell("A1").FormulaA1);
            Assert.AreEqual(1, ws.Cell("XFD1048576").Value);
        }

        private static readonly TestCaseData[] InsertsWithOneMergedCell = new (string Name, Action<IXLWorksheet> Insert, string Address)[]
        {
            ("rows", ws => ws.Row(1).InsertRowsAbove(1), "A1048575:A1048576"),
            ("cells down", ws => ws.Range("A1").InsertRowsAbove(2), "A1048574:A1048576"),
            ("columns", ws => ws.Column(1).InsertColumnsBefore(1), "XFC1:XFD1")
        }.Select(x => new TestCaseData(x.Insert, x.Address).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(InsertsWithOneMergedCell))]
        [Issue("205")]
        public void Merged_range_with_only_one_cell_in_the_sheet_goes_away(Action<IXLWorksheet> insert, string address)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range(address).Merge();

            insert(ws);

            Assert.IsEmpty(ws.MergedRanges);
        }

        [Test]
        [Issue("205")]
        public void Insert_of_full_rows_or_columns_removes_the_last_value_of_the_sheet([Values] bool rows, [Values("range", "sheet")] string source)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 1;
            ws.Cell(rows ? "A1048575" : "XFC1").Value = 2;
            ws.Cell("XFD1048576").Value = 3;
            ws.Cell("C3").FormulaA1 = rows ? "A1048575" : "XFC1";

            if (rows && source == "range")
                ws.Range("A1:XFD1").InsertRowsAbove(1);
            else if (rows)
                ws.Row(1).InsertRowsAbove(1);
            else if (source == "range")
                ws.Range("A1:A1048576").InsertColumnsBefore(1);
            else
                ws.Column(1).InsertColumnsBefore(1);

            CollectionAssert.AreEqual(
                rows ? new[] { "A2", "C4", "A1048576" } : new[] { "B1", "XFD1", "D3" },
                ws.CellsUsed().Select(cell => cell.Address.ToString()));
            Assert.AreEqual(2, ws.Cell(rows ? "C4" : "D3").Value);
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(3, loaded.Worksheet(1).CellsUsed().Count());
        }

        [Test]
        [Issue("205")]
        public void Table_loses_its_totals_row_and_its_last_column()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFC1048573").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            var table = ws.Range("XFC1048573:XFD1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("a").TotalsRowLabel = "Total";

            ws.Row(1).InsertRowsAbove(1);
            ws.Column(1).InsertColumnsBefore(1);

            AssertTable(table);
            using var loaded = SaveAndLoad(wb);
            AssertTable(loaded.Worksheet(1).Table("T"));

            static void AssertTable(IXLTable table)
            {
                Assert.AreEqual("XFD1048574:XFD1048576", table.RangeAddress.ToString());
                Assert.IsFalse(table.ShowTotalsRow);
                Assert.AreEqual("a", table.Fields.Single().Name);
                CollectionAssert.AreEqual(new[] { 1, 3 }, table.DataRange.Rows().Select(row => row.Cell(1).Value.GetNumber()));
            }
        }

        [TestCase("B1", 1, true)]
        [TestCase("A1:B1", 3, false)]
        [Issue("205")]
        public void Rows_of_a_removed_filter_are_visible(string insertedCells, int rows, bool isFiltered)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1048574").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            ws.Range("A1048574:B1048576").SetAutoFilter().Column(1).EqualTo(3);
            Assert.IsTrue(ws.Row(1048575).IsHidden);

            // Only cells move, so the sheet keeps its rows.
            ws.Range(insertedCells).InsertRowsAbove(rows);

            Assert.AreEqual(isFiltered, ws.AutoFilter.IsEnabled);
            Assert.AreEqual(isFiltered, ws.Row(1048575).IsHidden);
        }

        [Test]
        [Issue("205")]
        public void Hidden_rows_that_replace_the_rows_of_a_removed_filter_stay_hidden()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1048574").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            ws.Range("A1048574:B1048576").SetAutoFilter().Column(1).EqualTo(3);
            ws.Row(1048572).Hide();

            ws.Row(1).InsertRowsAbove(3);

            Assert.IsFalse(ws.AutoFilter.IsEnabled);
            Assert.IsTrue(ws.Row(1048575).IsHidden);
        }

        [TestCase("A1048576", true, 2, "A1048576")]
        [TestCase("XFD5", false, 2, "XFD5")]
        [TestCase("A1048575", true, 1, "A1048576")]
        [Issue("205")]
        public void Picture_stays_in_the_sheet(string cell, bool insertRows, int count, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("ClosedXML.Tests.Resource.Images.ImageHandling.png");
            ws.AddPicture(stream).MoveTo(ws.Cell(cell));

            if (insertRows)
                ws.Row(1).InsertRowsAbove(count);
            else
                ws.Column(1).InsertColumnsBefore(count);

            Assert.AreEqual(expected, ws.Pictures.Single().TopLeftCell.Address.ToString());
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(expected, loaded.Worksheet(1).Pictures.Single().TopLeftCell.Address.ToString());
        }

        [TestCase("A1048574:A1048576", true)]
        [TestCase("XFB1:XFD1", false)]
        [Issue("205")]
        public void Merged_range_with_new_cells_stays(string address, bool rows)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range(address).Merge();

            if (rows)
                ws.Row(1048575).InsertRowsAbove(1);
            else
                ws.Range("XFC1").InsertColumnsBefore(2);

            Assert.AreEqual(address, GetAddress(ws.MergedRanges.Single()));
        }

        private static readonly TestCaseData[] ExpandingInserts = new (string Name, Action<IXLRange> Insert, string Address, string Expected, string Merged, string ExpectedAfterDelete)[]
        {
            ("rows above", range => range.InsertRowsAbove(1, true), "A2:B1048576", "A2:B1048576", "A3:B1048576", "A1:A1048575"),
            ("rows above, no old row stays", range => range.InsertRowsAbove(2, true), "A1048575:B1048576", "A1048575:B1048576", null, "A1048574:A1048575"),
            ("rows above full columns", range => range.InsertRowsAbove(1, true), "A1:B1048576", "A:B", "A:B", "A:A"),
            ("rows below", range => range.InsertRowsBelow(1, true), "A2:B1048575", "A2:B1048576", "A2:B1048575", "A1:A1048575"),
            ("rows below the last row", range => range.InsertRowsBelow(1, true), "A2:B1048576", "A2:B1048576", "A2:B1048576", "A1:A1048575"),
            ("columns before", range => range.InsertColumnsBefore(1, true), "B1:XFD2", "B1:XFD2", "C1:XFD2", "A1:XFC1"),
            ("columns before, no old column stays", range => range.InsertColumnsBefore(2, true), "XFC1:XFD2", "XFC1:XFD2", null, "XFB1:XFC1"),
            ("columns after", range => range.InsertColumnsAfter(1, true), "B1:XFC2", "B1:XFD2", "B1:XFC2", "A1:XFC1")
        }.Select(x => new TestCaseData(x.Insert, x.Address, x.Expected, x.Merged, x.ExpectedAfterDelete).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(ExpandingInserts))]
        [Issue("205")]
        public void Expanded_range_ends_at_the_end_of_the_sheet(Action<IXLRange> insert, string address, string expected, string merged, string expectedAfterDelete)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var range = ws.Range(address);
            range.Merge();

            insert(range);

            Assert.AreEqual(expected, GetAddress(range));
            Assert.AreEqual(merged, GetAddress(ws.MergedRanges.SingleOrDefault()));
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(merged, GetAddress(loaded.Worksheet(1).MergedRanges.SingleOrDefault()));

            // The range must still move with its cells.
            ws.Row(1).Delete();
            ws.Column(1).Delete();
            Assert.AreEqual(expectedAfterDelete, GetAddress(range));
        }

        [Test]
        [Issue("205")]
        public void Expanded_row_and_column_of_a_range_move_with_their_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var row = ws.Range("A1048575:B1048576").FirstRow();
            var column = ws.Range("XFC1:XFD2").FirstColumn();

            row.InsertRowsAbove(2, true);
            column.InsertColumnsBefore(2, true);
            Assert.AreEqual("A1048575:B1048576", GetAddress(row));
            Assert.AreEqual("XFC1:XFD2", GetAddress(column));

            ws.Row(5).Delete();
            ws.Column(5).Delete();
            Assert.AreEqual("A1048574:B1048575", GetAddress(row));
            Assert.AreEqual("XFB1:XFC2", GetAddress(column));
        }

        private static string GetAddress(IXLRangeBase range) => range?.RangeAddress.ToStringRelative();

        private static XLWorkbook SaveAndLoad(XLWorkbook wb)
        {
            var ms = new MemoryStream();
            wb.SaveAs(ms, validate: true);
            return new XLWorkbook(ms);
        }
    }
}
