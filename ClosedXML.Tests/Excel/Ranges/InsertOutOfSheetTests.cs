using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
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

        [Test]
        [Issue("205")]
        public void Resize_of_a_table_at_the_end_of_the_sheet_moves_the_totals_row([Values(1048574, 1048575, 1048576)] int oldLastRow, [Values(1048574, 1048576)] int newLastRow)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("F1").Value = 100;
            ws.Cell(1048570, 1).InsertData(new object[] { ("a", "b", "c"), (1, 2, 3), (4, 5, 6) });
            var table = ws.Range(1048570, 1, oldLastRow - 1, 3).CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("a").TotalsRowLabel = "Total";
            table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field("c").TotalsRowFormulaA1 = "SUM(C1048571:C1048572)+F1";

            table.Resize(ws.Range(1048570, 1, newLastRow, 3));

            AssertTable(table);
            using var loaded = SaveAndLoad(wb);
            AssertTable(loaded.Worksheet(1).Table("T"));

            void AssertTable(IXLTable table)
            {
                Assert.AreEqual($"A1048570:C{newLastRow}", GetAddress(table));
                Assert.IsTrue(table.ShowTotalsRow);
                CollectionAssert.AreEqual(new XLCellValue[] { "Total", 7, 109 }, table.TotalsRow().Cells().Select(cell => cell.Value));
                CollectionAssert.AreEqual(
                    new[] { XLTotalsRowFunction.None, XLTotalsRowFunction.Sum, XLTotalsRowFunction.Custom },
                    table.Fields.Select(field => field.TotalsRowFunction));
                CollectionAssert.AreEqual(new XLCellValue[] { 1, 2, 3 }, table.DataRange.FirstRow().Cells().Select(cell => cell.Value));
            }
        }

        private static readonly TestCaseData[] ColumnInserts = new (string Name, Action<IXLTable> Insert, string[] Columns, int IndexOfB)[]
        {
            ("sheet column", table => table.Worksheet.Column("XFC").InsertColumnsBefore(1), ["a", "", "b"], 2),
            ("cells", table => table.Worksheet.Range("XFC1:XFC9").InsertColumnsBefore(1), ["a", "", "b"], 2),
            ("first column", table => table.InsertColumnsBefore(1, expandRange: true), ["", "a", "b"], 2),
            ("after the first column", table => table.Column(1).InsertColumnsAfter(1), ["a", "", "b"], 2)
        }.SelectMany(x => new[] { true, false }.Select(hasHeaderRow =>
            new TestCaseData(hasHeaderRow, x.Insert, x.Columns, x.IndexOfB).SetArgDisplayNames(hasHeaderRow ? "header row" : "no header row", x.Name))).ToArray();

        [TestCaseSource(nameof(ColumnInserts))]
        [Issue("205")]
        public void Table_that_ends_at_the_last_column_has_the_fields_of_its_columns(bool hasHeaderRow, Action<IXLTable> insert, string[] columns, int indexOfB)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFB1").InsertData(new object[] { ("a", "b", "c"), (1, 2, 3), (4, 5, 6) });
            var table = ws.Range("XFB1:XFD3").CreateTable("T");
            table.ShowHeaderRow = hasHeaderRow;
            ws.Cell("A1").FormulaA1 = "SUM(T[[#All],[b]])";
            Assert.AreEqual(7, ws.Cell("A1").Value);
            CollectionAssert.AreEqual(new[] { "a", "b", "c" }, table.Fields.Select(field => field.Name));

            insert(table);

            // The table gives a name to the new column.
            var names = columns.Select((name, i) => name.Length > 0 ? name : $"Column{i + 1}").ToArray();
            AssertTable(table);
            ws.Cell("A2").FormulaA1 = "SUM(T[[#All],[b]])";
            Assert.AreEqual(7, ws.Cell("A2").Value);
            Assert.AreEqual(7, ws.Cells().Single(cell => cell.HasFormula && cell.Address.RowNumber == 1).Value);
            using var loaded = SaveAndLoad(wb);
            AssertTable(loaded.Worksheet(1).Table("T"));

            void AssertTable(IXLTable table)
            {
                CollectionAssert.AreEqual(names, table.Fields.OrderBy(field => field.Index).Select(field => field.Name));
                CollectionAssert.AreEqual(new[] { 0, 1, 2 }, table.Fields.Select(field => field.Index).Order());
                Assert.AreEqual(indexOfB, table.Field("b").Index);
                Assert.AreEqual(hasHeaderRow ? "XFB1:XFD3" : "XFB2:XFD3", GetAddress(table));
                if (hasHeaderRow)
                    CollectionAssert.AreEqual(names, table.HeadersRow().Cells().Select(cell => cell.GetText()));
            }
        }

        [Test]
        [Issue("205")]
        public void Table_keeps_the_formulas_of_a_lost_totals_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1048573").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            var table = ws.Range("A1048573:B1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("a").TotalsRowFormulaA1 = "SUM(A1048574:A1048575)";
            table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;

            ws.Row(1).InsertRowsAbove(1);

            Assert.IsFalse(table.ShowTotalsRow);
            using (var loaded = SaveAndLoad(wb))
                Assert.IsFalse(loaded.Worksheet(1).Table("T").ShowTotalsRow);

            ws.Row(1).Delete();
            table.ShowTotalsRow = true;

            Assert.AreEqual("SUM(A1048574:A1048575)", ws.Cell("A1048576").FormulaA1);
            Assert.AreEqual(4, ws.Cell("A1048576").Value);
            Assert.AreEqual(6, ws.Cell("B1048576").Value);
        }

        [Test]
        [Issue("205")]
        public void Table_with_equal_header_cells_loses_its_totals_row([Values] bool hasCustomFormula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1048572").InsertData(new object[] { ("a", "b"), (1, 1), (2, 3) });
            var table = ws.Range("A1048572:B1048574").CreateTable("T");
            table.ShowTotalsRow = true;
            if (hasCustomFormula)
                table.Field("a").TotalsRowFormulaA1 = "SUM(A1048573:A1048574)";

            // The first data row is now the header row.
            ws.Row(1048572).Delete();

            Assert.DoesNotThrow(() => ws.Row(1).InsertRowsAbove(3));

            Assert.AreEqual("A1048575:B1048576", GetAddress(table));
            Assert.IsFalse(table.ShowTotalsRow);
            CollectionAssert.AreEqual(new XLCellValue[] { 1, 1, 2, 3 }, ws.CellsUsed().Select(cell => cell.Value));
        }

        [Test]
        [Issue("205")]
        public void Transpose_without_space_changes_nothing([Values] bool rows, [Values] XLTransposeOptions option)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var address = rows ? "A1048575:C1048576" : "XFC1:XFD3";
            ws.Cell(rows ? "A1048575" : "XFC1").InsertData(rows ? new object[] { (1, 2, 3), (4, 5, 6) } : new object[] { (1, 2), (3, 4), (5, 6) });

            Assert.Throws<ArgumentOutOfRangeException>(() => ws.Range(address).Transpose(option));

            CollectionAssert.AreEqual(new XLCellValue[] { 1, 2, 3, 4, 5, 6 }, ws.Range(address).Cells().Select(cell => cell.Value));
        }

        private static readonly TestCaseData[] ChangesOfTableWithoutTotalsRow = new (string Name, Action<IXLWorksheet> Change, string Formula)[]
        {
            ("nothing", _ => { }, "A1048576/B1048576+SUM(A1048574:A1048576)+Sheet1!B1048576+D1"),
            ("insert of a column", ws => ws.Column(1).InsertColumnsBefore(1), "B1048576/C1048576+SUM(B1048574:B1048576)+Sheet1!C1048576+E1"),
            ("insert of a column in the table", ws => ws.Column(2).InsertColumnsBefore(1), "A1048576/C1048576+SUM(A1048574:A1048576)+Sheet1!C1048576+E1"),
            ("delete of a column", ws => ws.Column(2).Delete(), "A1048576/#REF!+SUM(A1048574:A1048576)+#REF!+C1"),
            ("insert and delete of rows", ws => { ws.Row(1048575).InsertRowsAbove(1); ws.Row(1048575).Delete(); }, "A1048575/B1048575+SUM(A1048574:A1048575)+Sheet1!B1048575+D1"),
            ("rename of the table", ws => ws.Table("T").Name = "Other", "A1048576/B1048576+SUM(A1048574:A1048576)+Sheet1!B1048576+D1"),
            ("rename of the sheet", ws => ws.Name = "Other", "A1048576/B1048576+SUM(A1048574:A1048576)+Other!B1048576+D1")
        }.SelectMany(x => new[] { false, true }.Select(isHiddenFirst =>
            new TestCaseData(isHiddenFirst, x.Change, x.Formula).SetArgDisplayNames(isHiddenFirst ? "hidden" : "lost", x.Name))).ToArray();

        [TestCaseSource(nameof(ChangesOfTableWithoutTotalsRow))]
        [Issue("205")]
        public void Formula_of_a_totals_row_that_does_not_fit_in_the_sheet_changes_with_the_sheet(bool isHiddenFirst, Action<IXLWorksheet> change, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1048573").InsertData(new object[] { ("a", "b", "c"), (1, 2, 3), (4, 5, 6) });
            var table = ws.Range("A1048573:C1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("c").TotalsRowFormulaA1 = "A1048576/B1048576+SUM(A1048574:A1048576)+Sheet1!B1048576+D1";
            if (isHiddenFirst)
                table.ShowTotalsRow = false;

            // The table now ends at the last row.
            ws.Range("A1:C1").InsertRowsAbove(1);
            Assert.AreEqual("A1048574:C1048576", GetAddress(table));
            Assert.IsFalse(table.ShowTotalsRow);

            change(ws);
            using (SaveAndLoad(wb))
            {
            }

            // The totals row fits again.
            table.Worksheet.Range(1, 1, 1, table.RangeAddress.LastAddress.ColumnNumber).Delete(XLShiftDeletedCells.ShiftCellsUp);
            table.ShowTotalsRow = true;

            Assert.AreEqual(expected, table.Field("c").TotalsRowFormulaA1);
        }

        [Test]
        [Issue("205")]
        public void Copy_of_a_table_has_the_formula_of_a_totals_row_that_does_not_fit_in_the_sheet([Values] bool isOtherWorkbook, [Values("Sheet1", "Other")] string sheetName)
        {
            using var wb = new XLWorkbook();
            using var otherWb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1048573").InsertData(new object[] { ("a", "b", "c"), (1, 2, 3), (4, 5, 6) });
            var table = ws.Range("A1048573:C1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("c").TotalsRowFormulaA1 = "SUM(A1048574:A1048576)+Sheet1!B1048576";
            ws.Range("A1:C1").InsertRowsAbove(1);
            if (!isOtherWorkbook && sheetName == "Sheet1")
                ws.Name = "Old";

            var copy = isOtherWorkbook ? ws.CopyTo(otherWb, sheetName) : ws.CopyTo(sheetName);
            copy.Range("A1:C1").Delete(XLShiftDeletedCells.ShiftCellsUp);
            var copiedTable = copy.Tables.Single();
            copiedTable.ShowTotalsRow = true;

            // In the same workbook, the reference with a sheet name refers to the hidden row of the first table.
            var isPlaceOfCopy = isOtherWorkbook && sheetName == "Sheet1";
            Assert.AreEqual($"SUM(A1048574:A1048576)+{(isPlaceOfCopy ? "Sheet1!B1048576" : "#REF!")}", copiedTable.Field("c").TotalsRowFormulaA1);
        }

        [TestCase("B1:D5", "E", 6)]
        [TestCase("B1:D5", "F", 6)]
        [TestCase("B1:D5", "G", 5)]
        [TestCase("A1:XFD5", "A", 6)]
        [TestCase("A1:XFD5", "C", 6)]
        [TestCase("A1:XFD5", "F", 5)]
        [Issue("205")]
        public void Insert_after_the_first_column_moves_the_condition(string filterRange, string column, int expectedColumn)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var filter = ws.Range(filterRange).SetAutoFilter();
            filter.Column(5).AddFilter("x");

            ws.Column(column).InsertColumnsBefore(1);

            CollectionAssert.AreEqual(new[] { expectedColumn }, ((XLAutoFilter)filter).Columns.Keys);
        }

        private static readonly TestCaseData[] InsertsWithoutSpace = new (string Name, Action<IXLWorksheet> Insert)[]
        {
            ("rows above the last row", ws => ws.Row(1048576).InsertRowsAbove(2)),
            ("rows below the last row", ws => ws.Row(1048576).InsertRowsBelow(1)),
            ("no rows above", ws => ws.Row(1048575).InsertRowsAbove(0)),
            ("a negative number of rows above the first row", ws => ws.Row(1).InsertRowsAbove(-1)),
            ("a negative number of rows below", ws => ws.Row(1).InsertRowsBelow(-1)),
            ("columns before the last column", ws => ws.Column("XFD").InsertColumnsBefore(2)),
            ("columns after the last column", ws => ws.Column("XFD").InsertColumnsAfter(1)),
            ("a negative number of columns before the first column", ws => ws.Column(1).InsertColumnsBefore(-1)),
            ("a negative number of columns after", ws => ws.Column(1).InsertColumnsAfter(-1))
        }.Select(x => new TestCaseData(x.Insert).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(InsertsWithoutSpace))]
        [Issue("205")]
        public void Insert_of_rows_or_columns_that_do_not_fit_keeps_their_properties(Action<IXLWorksheet> insert)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            foreach (var row in new[] { 2, 1048576 })
                ws.Row(row).Height = 40;

            foreach (var column in new[] { 2, 16384 })
                ws.Column(column).Width = 40;

            Assert.Throws<ArgumentOutOfRangeException>(() => insert(ws));

            var internals = ((XLWorksheet)ws).Internals;
            CollectionAssert.AreEqual(new[] { 2, 1048576 }, internals.RowsCollection.Where(row => row.Value.HeightChanged).Select(row => row.Key).Order());
            CollectionAssert.AreEqual(new[] { 2, 16384 }, internals.ColumnsCollection.Where(column => column.Value.Width == 40).Select(column => column.Key).Order());
        }

        private static readonly TestCaseData[] InsertsAfterTheEnd = new (string Name, Action<IXLWorksheet> Insert)[]
        {
            ("rows below a range", ws => ws.Range("XFC1048574:XFD1048576").InsertRowsBelow(1)),
            ("rows below full columns", ws => ws.Range("XFC1:XFD1048576").InsertRowsBelow(1, false)),
            ("more rows than the sheet has below", ws => ws.Range("XFC1048574:XFD1048575").InsertRowsBelow(2)),
            ("cells below a cell", ws => ws.Cell("XFD1048576").InsertCellsBelow(1)),
            ("rows below the last row of a table", ws => ws.Table("T").DataRange.LastRow().InsertRowsBelow(1)),
            ("rows below the data of a table", ws => ws.Table("T").DataRange.InsertRowsBelow(1)),
            ("columns after a range", ws => ws.Range("XFC1048574:XFD1048576").InsertColumnsAfter(1)),
            ("columns after full rows", ws => ws.Range("A1048576:XFD1048576").InsertColumnsAfter(1, false)),
            ("more columns than the sheet has after", ws => ws.Range("XFB1048574:XFC1048576").InsertColumnsAfter(2)),
            ("cells after a cell", ws => ws.Cell("XFD1048576").InsertCellsAfter(1)),
            ("columns after a table", ws => ws.Table("T").InsertColumnsAfter(1)),
            ("a transpose with more columns than rows", ws => ws.Range("A1048576:C1048576").Transpose(XLTransposeOptions.MoveCells)),
            ("a transpose with more rows than columns", ws => ws.Range("XFD1:XFD3").Transpose(XLTransposeOptions.MoveCells))
        }.Select(x => new TestCaseData(x.Insert).SetArgDisplayNames(x.Name)).ToArray();

        [TestCaseSource(nameof(InsertsAfterTheEnd))]
        [Issue("205")]
        public void Insert_after_the_last_row_or_column_throws_and_changes_nothing(Action<IXLWorksheet> insert)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFC1048574").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) });
            var table = ws.Range("XFC1048574:XFD1048576").CreateTable("T");
            ws.Cell("A1").FormulaA1 = "SUM(XFC1048575:XFD1048576)";

            Assert.Throws<ArgumentOutOfRangeException>(() => insert(ws));

            Assert.AreEqual("XFC1048574:XFD1048576", GetAddress(table));
            CollectionAssert.AreEqual(new XLCellValue[] { "a", "b", 1, 2, 3, 4 }, table.Cells().Select(cell => cell.Value));
            Assert.AreEqual("SUM(XFC1048575:XFD1048576)", ws.Cell("A1").FormulaA1);
            Assert.AreEqual(7, ws.CellsUsed().Count());
        }

        [Test]
        [Issue("205")]
        public void Condition_outside_the_filter_stays_with_its_column([Values] bool isInsertInFilter)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var filter = ws.Range("B1:D5").SetAutoFilter();
            filter.Column(5).AddFilter("x");
            filter.Column(2).AddFilter("y");

            ws.Column(isInsertInFilter ? "C" : "B").InsertColumnsBefore(1);

            // The number of a column is relative to the first column of the filter.
            CollectionAssert.AreEquivalent(isInsertInFilter ? new[] { 3, 6 } : new[] { 2, 5 }, ((XLAutoFilter)filter).Columns.Keys);
        }

        [TestCase("B1", 1, true)]
        [TestCase("A1:B1", 3, false)]
        [TestCase("A1:XFD1", 3, false)]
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

        [TestCase(true, 1, "A1048574", 10)]
        [TestCase(true, 2, "A1048575", 10)]
        [TestCase(true, 3, "A1048576", 10)]
        [TestCase(true, 4, "A1048576", 0)]
        [TestCase(false, 1, "XFB1", 10)]
        [TestCase(false, 2, "XFC1", 10)]
        [TestCase(false, 3, "XFD1", 10)]
        [TestCase(false, 4, "XFD1", 0)]
        [Issue("205")]
        public void End_of_a_picture_is_not_before_its_start(bool insertRows, int count, string expectedStart, int expectedOffset)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("ClosedXML.Tests.Resource.Images.ImageHandling.png");
            var picture = ws.AddPicture(stream);
            var (start, end) = insertRows ? ("A1048573", "D1048575") : ("XFA1", "XFC4");
            picture.MoveTo(ws.Cell(start), 10, 10, ws.Cell(end), 3, 3);

            if (insertRows)
                ws.Row(1).InsertRowsAbove(count);
            else
                ws.Column(1).InsertColumnsBefore(count);

            AssertPicture(picture);
            using var loaded = SaveAndLoad(wb);
            AssertPicture(loaded.Worksheet(1).Pictures.Single());

            void AssertPicture(IXLPicture picture)
            {
                Assert.AreEqual(expectedStart, picture.TopLeftCell.Address.ToString());
                var startOffset = picture.GetOffset(XLMarkerPosition.TopLeft);
                var endOffset = picture.GetOffset(XLMarkerPosition.BottomRight);
                Assert.AreEqual(expectedOffset, insertRows ? startOffset.Y : startOffset.X);
                var startPosition = insertRows ? (picture.TopLeftCell.Address.RowNumber, startOffset.Y) : (picture.TopLeftCell.Address.ColumnNumber, startOffset.X);
                var endPosition = insertRows ? (picture.BottomRightCell.Address.RowNumber, endOffset.Y) : (picture.BottomRightCell.Address.ColumnNumber, endOffset.X);
                Assert.That(endPosition, Is.GreaterThanOrEqualTo(startPosition));
            }
        }

        [Test]
        [Issue("205")]
        public void Formula_with_a_reference_wider_than_the_table_includes_a_totals_row_after_the_sheet(
            [Values("A1", "A1:XFD1", "D1:D3")] string changedCells, [Values] bool isDelete)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1048573").InsertData(new object[] { ("a", "b", "c"), (1, 2, 3), (4, 5, 6) });
            var table = ws.Range("A1048573:C1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field("c").TotalsRowFormulaA1 = "SUM(A1048570:A1048576)";
            ws.Range("A1:C1").InsertRowsAbove(1);

            // The table does not have the column A now.
            table.InsertColumnsBefore(1);

            Assert.DoesNotThrow(() =>
            {
                if (isDelete)
                    ws.Range(changedCells).Delete(XLShiftDeletedCells.ShiftCellsUp);
                else
                    ws.Range(changedCells).InsertRowsAbove(1);

                ws.Column("F").InsertColumnsBefore(1);
            });
            using var otherWb = new XLWorkbook();
            Assert.DoesNotThrow(() => ws.CopyTo(otherWb, "Other"));

            // The new totals row needs a free row below the table.
            ws.Row(1).Delete();
            Assert.DoesNotThrow(() => table.ShowTotalsRow = true);
        }

        [TestCase("A1048574:E1048575", 1048571, 1, "A1048575:E1048576")]
        [TestCase("A1048574:E1048575", 1048571, 2, "A1048576:E1048576")]
        [TestCase("A1048574:E1048575", 1048571, 3, "#REF!")]
        [TestCase("A1048574:E1048575", 1048573, 3, "#REF!")]
        [TestCase("A1048573:E1048575", 1048573, 3, "A1048576:E1048576")]
        [TestCase("A1048573:E1048575", 1048573, 4, "#REF!")]
        [Issue("205")]
        public void Formula_of_a_table_copy_loses_cells_that_an_insert_moves_out_of_the_sheet(string reference, int row, int count, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Cell("B1048570").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
            table.ShowTotalsRow = true;
            table.Field(2).TotalsRowFormulaA1 = "SUM(Main!A1048573:E1048573)";
            table.Field(1).TotalsRowFormulaA1 = $"SUM(Main!{reference})+Main!C1048573";
            table.ShowTotalsRow = false;
            var copy = ws.CopyTo("Copy").Tables.Single();
            table.ShowTotalsRow = true;

            ws.Row(row).InsertRowsAbove(count);
            copy.ShowTotalsRow = true;

            StringAssert.StartsWith(expected == "#REF!" ? "SUM(#REF!)" : $"SUM(Main!{expected})", copy.Field(1).TotalsRowFormulaA1);
        }

        [TestCase("B2:B5", "B2:B3", "B4:B5", true)]
        [TestCase("B2:B5", "B2:B3", "B4:B5", false)]
        [TestCase("B2:B5", "A2:B2", "B3:B5", true)]
        [TestCase("B2:B5", "A2:B2", "B3:B5", false)]
        [TestCase("B2:B5", "B3", "B2:B5", true)]
        [TestCase("B2:B5", "B3", "B2:B5", false)]
        [TestCase("B4:B5", "B3", "B4:B5", true)]
        [TestCase("B4:B5", "B3", "B4:B5", false)]
        [TestCase("B4:B8", "B4:B8", "#REF!", false)]
        [TestCase("B4:B8", "B5:B9", "B4:B5", false)]
        [TestCase("B4:B8", "B4", "B5:B8", false)]
        [TestCase("A4:C5", "A1:A4", "A4:B5", true)]
        [TestCase("A4:C5", "A1:A4", "A4:B5", false)]
        [Issue("205")]
        public void Hidden_totals_formula_loses_the_deleted_cells_like_the_formula_of_a_cell(string reference, string deletedCells, string expected, bool isAtEnd)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var rows = isAtEnd ? XLHelper.MaxRowNumber - 5 : 0;
            var table = ws.Cell(rows + 1, 1).InsertTable(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) }, "T");
            table.ShowTotalsRow = true;
            table.Field(2).TotalsRowFormulaA1 = $"SUM({MoveRows(reference, rows)})";
            table.ShowTotalsRow = false;

            // At the end of the sheet, the hidden totals row is now after the last row.
            if (isAtEnd)
                ws.Row(1).InsertRowsAbove(1);

            ws.Range(MoveRows(deletedCells, isAtEnd ? rows + 1 : 0)).Delete(XLShiftDeletedCells.ShiftCellsLeft);

            if (isAtEnd)
                ws.Row(1).Delete();

            table.ShowTotalsRow = true;
            Assert.AreEqual($"SUM({MoveRows(expected, rows)})", table.TotalsRow().CellsUsed().Single().FormulaA1);
        }

        [Test]
        [Issue("205")]
        public void Reference_wider_than_the_table_loses_rows_after_the_sheet_when_the_totals_row_goes_out()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("B1048574").InsertTable(new[] { (1, 2, 3) }, "T");
            table.ShowTotalsRow = true;
            table.Field(2).TotalsRowFormulaA1 = "SUM(A1048576:E1048576)";

            ws.Row(1).InsertRowsAbove(1);
            ws.Row(1).Delete();
            table.ShowTotalsRow = true;

            Assert.AreEqual("SUM(#REF!)", ws.Cell("D1048576").FormulaA1);
        }

        [Test]
        [Issue("205")]
        public void Visible_totals_row_of_the_first_table_is_a_usual_row_for_the_formula_of_a_copy()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Cell("B2").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFormulaA1 = "SUM(Main!A3:E5)";
            table.ShowTotalsRow = false;
            var copySheet = ws.CopyTo("Copy");
            var copy = copySheet.Tables.Single();
            table.ShowTotalsRow = true;

            ws.Range("A5:E5").Delete(XLShiftDeletedCells.ShiftCellsUp);
            copy.ShowTotalsRow = true;

            Assert.AreEqual("SUM(Main!A3:E4)", copySheet.Cell("C5").FormulaA1);
        }

        [TestCase("A2", "A1:A1048576")]
        [TestCase("A1", "A2:A1048576")]
        [Issue("205")]
        public void Hidden_totals_formula_with_the_first_row_of_the_sheet_loses_only_the_deleted_cells(string deletedCell, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("A1048574").InsertTable(new[] { (1, 2) }, "T");
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFormulaA1 = "SUM(A1:A1048576)";

            ws.Row(5).InsertRowsAbove(1);
            ws.Range(deletedCell).Delete(XLShiftDeletedCells.ShiftCellsLeft);
            ws.Row(5).Delete();
            table.ShowTotalsRow = true;

            Assert.AreEqual($"SUM({expected})", ws.Cell("B1048576").FormulaA1);
        }

        [Test]
        [Issue("205")]
        public void Hidden_totals_formula_has_an_error_after_the_delete_of_the_first_table()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Cell("B2").InsertTable(new[] { (1, 2) }, "T");
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFormulaA1 = "Main!B4";
            table.ShowTotalsRow = false;
            var copySheet = ws.CopyTo("Copy");

            ws.Rows(2, 3).Delete();
            copySheet.Tables.Single().ShowTotalsRow = true;

            Assert.AreEqual("#REF!", copySheet.Cell("C4").FormulaA1);
        }

        [Test]
        [Issue("205")]
        public void Reference_wider_than_the_table_ends_in_the_sheet_after_the_totals_row_goes_out()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("B1048574").InsertTable(new[] { (1, 2, 3) }, "T");
            table.ShowTotalsRow = true;
            table.Field(2).TotalsRowFormulaA1 = "SUM(A1048575:E1048576)";

            ws.Row(1).InsertRowsAbove(1);
            Assert.IsFalse(table.ShowTotalsRow);
            ws.Row(1).Delete();
            table.ShowTotalsRow = true;

            // The insert moves the last row of the reference out of the sheet, as for the formula of a cell.
            Assert.AreEqual("SUM(A1048575:E1048575)", ws.Cell("D1048576").FormulaA1);
        }

        [TestCase("A1:A1048576", true, 1048575)]
        [TestCase("A1:A1048576", true, 1048576)]
        [TestCase("A1:B1048576", true, 1048575)]
        [TestCase("A1:XFD1", false, 16383)]
        [TestCase("A1:XFD1", false, 16384)]
        [Issue("205")]
        public void Insert_keeps_ranges_of_full_columns_and_full_rows(string address, bool insertRows, int count)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range(address).Merge();
            ws.PageSetup.PrintAreas.Add(address);

            if (insertRows)
                ws.Row(1).InsertRowsAbove(count);
            else
                ws.Column(1).InsertColumnsBefore(count);

            Assert.AreEqual(ws.Range(address), ws.MergedRanges.Single());
            Assert.AreEqual(ws.Range(address), ws.PageSetup.PrintAreas.Single());
        }

        private static string MoveRows(string address, int rows)
        {
            return Regex.Replace(address, "[0-9]+", match => (int.Parse(match.Value) + rows).ToString());
        }

        [Test]
        [Issue("205")]
        public void Table_of_all_columns_has_the_fields_of_its_columns([Values] bool hasHeaderRow, [Values(1, 3)] int column, [Values] bool isDelete)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { Enumerable.Range(1, 16384).Select(number => $"n{number}").ToArray() });
            var table = (XLTable)ws.Range("A1:XFD5").CreateTable("T");
            table.ShowHeaderRow = hasHeaderRow;
            Assert.AreEqual(16384, table.FieldNames.Count);

            if (isDelete)
                ws.Column(column).Delete();
            else
                ws.Column(column).InsertColumnsBefore(1);

            var names = table.FieldNames.ToDictionary(pair => pair.Value.Index, pair => pair.Key);
            Assert.AreEqual(16384, names.Count);
            Assert.AreEqual(isDelete ? $"n{column + 1}" : $"Column{column}", names[column - 1]);
            Assert.AreEqual(isDelete ? "Column16384" : "n16383", names[16383]);
        }

        [Test]
        [Issue("205")]
        public void Table_of_all_columns_has_new_fields_after_the_insert_of_all_columns([Values] bool hasHeaderRow)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { Enumerable.Range(1, 16384).Select(number => $"n{number}").ToArray() });
            var table = (XLTable)ws.Range("A1:XFD5").CreateTable("T");
            table.ShowHeaderRow = hasHeaderRow;
            Assert.AreEqual(16384, table.FieldNames.Count);

            ws.Column(1).InsertColumnsBefore(16384);

            var names = table.FieldNames.ToDictionary(pair => pair.Value.Index, pair => pair.Key);
            Assert.AreEqual(16384, names.Count);
            Assert.AreEqual("Column1", names[0]);
            Assert.AreEqual("Column16384", names[16383]);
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
