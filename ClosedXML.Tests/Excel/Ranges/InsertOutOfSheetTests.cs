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
            ("table", range =>
            {
                // A read of the header row of a large table is slow in these tests.
                if (range.RowCount() < 10)
                    range.CreateTable("T");
                else
                    range.Merge();
            }, ws => GetAddress(ws.Tables.SingleOrDefault() ?? ws.MergedRanges.SingleOrDefault()))
        ];

        private static readonly TestCaseData[] InsertCases = Parts
            .SelectMany(part => Inserts.Select(insert =>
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

        private static readonly TestCaseData[] ExpandingInserts = new (string Name, Action<IXLRange> Insert, string Address, string Expected, string Merged)[]
        {
            ("rows above", range => range.InsertRowsAbove(1, true), "A2:B1048576", "A2:B1048576", "A3:B1048576"),
            ("rows above, no old row stays", range => range.InsertRowsAbove(2, true), "A1048575:B1048576", "A1048575:B1048576", null),
            ("rows above full columns", range => range.InsertRowsAbove(1, true), "A1:B1048576", "A:B", "A:B"),
            ("rows below", range => range.InsertRowsBelow(1, true), "A2:B1048575", "A2:B1048576", "A2:B1048575"),
            ("rows below the last row", range => range.InsertRowsBelow(1, true), "A2:B1048576", "A2:B1048576", "A2:B1048576"),
            ("columns before", range => range.InsertColumnsBefore(1, true), "B1:XFD2", "B1:XFD2", "C1:XFD2"),
            ("columns before, no old column stays", range => range.InsertColumnsBefore(2, true), "XFC1:XFD2", "XFC1:XFD2", null),
            ("columns after", range => range.InsertColumnsAfter(1, true), "B1:XFC2", "B1:XFD2", "B1:XFC2")
        }.Select(x => new TestCaseData(x.Insert, x.Address, x.Expected, x.Merged).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(ExpandingInserts))]
        [Issue("205")]
        public void Expanded_range_ends_at_the_end_of_the_sheet(Action<IXLRange> insert, string address, string expected, string merged)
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
