using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel
{
    [TestFixture]
    [Issue("185")]
    public class TableChangeTests
    {
        #region Transposed data

        [Test]
        public void Append_of_transposed_data_moves_the_cells_below_the_table()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            ws.Cell("A5").Value = "below 1";
            ws.Cell("A6").Value = "below 2";
            ws.Cell("D5").Value = "right 1";
            ws.Cell("D8").Value = "right 2";

            var inserted = table.AppendData(new[] { new object[] { 1, 2, 3, 4 } }, transpose: true);

            Assert.AreEqual("A5:A8", inserted.RangeAddress.ToString());
            Assert.AreEqual("A1:C8", table.RangeAddress.ToString());
            Assert.AreEqual(new XLCellValue[] { 1, 2, 3, 4, "below 1", "below 2" }, ws.Cells("A5:A10").Select(c => c.Value));
            Assert.AreEqual("right 1", ws.Cell("D5").Value);
            Assert.AreEqual("right 2", ws.Cell("D8").Value);
        }

        [Test]
        public void Append_of_transposed_data_uses_the_longest_record()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            ws.Cell("A5").Value = "below";
            ws.Cell("C4").FormulaA1 = "A4+1";

            table.AppendData(new[] { new object[] { 1 }, new object[] { 2, 3, 4 } }, transpose: true, propagateExtraColumns: true);

            Assert.AreEqual("A1:C7", table.RangeAddress.ToString());
            Assert.AreEqual(new XLCellValue[] { 1, Blank.Value, Blank.Value, "below" }, ws.Cells("A5:A8").Select(c => c.Value));
            Assert.AreEqual(new XLCellValue[] { 2, 3, 4, Blank.Value }, ws.Cells("B5:B8").Select(c => c.Value));
            Assert.AreEqual("A7+1", ws.Cell("C7").FormulaA1);
        }

        [Test]
        public void Append_of_transposed_records_without_items_adds_nothing()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A");

            Assert.IsNull(table.AppendData(new[] { Array.Empty<object>() }, transpose: true));
            Assert.AreEqual("A1:A4", table.RangeAddress.ToString());
        }

        [Test]
        public void Append_of_transposed_values_adds_one_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");

            table.AppendData(new[] { 1, 2, 3 }, transpose: true);

            Assert.AreEqual("A1:C5", table.RangeAddress.ToString());
            Assert.AreEqual(new XLCellValue[] { 1, 2, 3 }, table.Worksheet.Cells("A5:C5").Select(c => c.Value));
        }

        [TestCase(5, "A1:C6", "A7")]
        [TestCase(2, "A1:C3", "A4")]
        public void Replace_with_transposed_data_resizes_the_table_to_the_number_of_items(int count, string tableArea, string cellBelow)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            ws.Cell("A5").Value = "below";
            var values = Enumerable.Range(1, count).Cast<object>().ToArray();

            table.ReplaceData(new[] { values }, transpose: true);

            Assert.AreEqual(tableArea, table.RangeAddress.ToString());
            Assert.AreEqual("below", ws.Cell(cellBelow).Value);
            Assert.AreEqual(Enumerable.Range(1, count).Select(x => (XLCellValue)x), ws.Range(2, 1, count + 1, 1).Cells().Select(c => c.Value));
        }

        [Test]
        public void Replace_with_transposed_records_without_items_throws()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A");

            Assert.Throws<InvalidOperationException>(() => table.ReplaceData(new[] { Array.Empty<object>() }, transpose: true));
            Assert.AreEqual("A1:A4", table.RangeAddress.ToString());
        }

        [Test]
        public void Transposed_data_clears_only_the_columns_of_the_records()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:D4").Value = "old";

            var inserted = ws.Cell("A1").InsertData(new[] { new object[] { 1, 2, 3 }, new object[] { 4 } }, transpose: true);

            Assert.AreEqual("A1:B3", inserted.RangeAddress.ToString());
            Assert.AreEqual(new XLCellValue[] { 1, 4, "old", "old" }, ws.Cells("A1:D1").Select(c => c.Value));
            Assert.AreEqual(new XLCellValue[] { 3, Blank.Value, "old", "old" }, ws.Cells("A3:D3").Select(c => c.Value));
        }

        #endregion Transposed data

        #region Field names

        [Test]
        public void Inserted_columns_get_different_names()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "X", "Y", "Z");
            var ws = table.Worksheet;

            ws.Column(2).InsertColumnsBefore(1);
            Assert.AreEqual(new[] { "X", "Column2", "Y", "Z" }, Names(table));

            ws.Column(2).InsertColumnsBefore(1);
            Assert.AreEqual(new[] { "X", "Column3", "Column2", "Y", "Z" }, Names(table));

            ws.Column(2).InsertColumnsBefore(2);
            var names = Names(table);
            Assert.AreEqual(7, names.Distinct(StringComparer.CurrentCultureIgnoreCase).Count());
            using var saved = SaveAndLoad(wb);
            Assert.AreEqual(names, Names(saved.Worksheet(1).Table("T")));
        }

        [Test]
        public void Name_of_an_inserted_column_ignores_the_case_of_other_names()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "X", "column2", "Z");

            table.Worksheet.Column(2).InsertColumnsBefore(1);

            Assert.AreEqual(new[] { "X", "Column3", "column2", "Z" }, Names(table));
        }

        [Test]
        public void Blank_header_gets_a_name_that_no_later_header_has()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B1").Value = "Column1";
            ws.Cell("A2").InsertData(new[] { new object[] { 1, 2 } });

            var table = ws.Range("A1:B2").CreateTable("T");

            Assert.AreEqual(new[] { "Column2", "Column1" }, Names(table));
        }

        [Test]
        public void Resize_gives_a_blank_header_a_name_that_no_other_header_has()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "X", "COLUMN3");
            table.Worksheet.Cell("D1").Value = "Last";

            table.Resize("A1:D4");

            Assert.AreEqual(new[] { "X", "COLUMN3", "Column4", "Last" }, Names(table));
        }

        [Test]
        public void Fields_have_the_cells_of_the_new_area_after_a_resize()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowLabel = "Total";
            Assert.AreEqual("A5", table.Field(0).TotalsCell.Address.ToString());

            table.Resize("A1:B8");

            Assert.AreEqual("A8", table.Field(0).TotalsCell.Address.ToString());
            Assert.AreEqual("Total", ws.Cell("A8").Value);
            Assert.AreEqual(new[] { "Total", null }, SavedLabels(wb));
        }

        [Test]
        public void Header_row_without_text_gets_names_when_it_is_hidden()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, " ", "Column1");

            table.ShowHeaderRow = false;

            Assert.AreEqual(new[] { "Column2", "Column1" }, Names(table));
        }

        [Test]
        public void Header_row_with_a_repeated_field_name_does_not_change_the_fields()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));

            // A removed table does not see the write. The insert of a column makes the table read the header row.
            ws.Tables.Remove(table.Name);
            ws.Cell("B1").Value = "A";
            ws.Tables.Add(table);
            ws.Column(3).InsertColumnsBefore(1);

            for (var i = 0; i < 2; ++i)
                Assert.Throws<ArgumentException>(() => _ = table.Fields.Count());

            ws.Cell("B1").Value = "B";
            Assert.AreEqual(new[] { "A", "B", "Column3", "C" }, Names(table));
        }

        [Test]
        public void New_column_of_a_table_without_header_row_gets_a_unique_name()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "X", "Column2");
            table.ShowHeaderRow = false;

            table.Worksheet.Column(2).InsertColumnsBefore(1);

            Assert.AreEqual(new[] { "X", "Column3", "Column2" }, Names(table));
        }

        [Test]
        public void Header_row_shows_the_names_in_the_order_of_the_columns()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowHeaderRow = false;
            table.Field(0).Name = "D";
            table.Field(1).Name = "A";
            table.Field(0).Name = "E";

            table.ShowHeaderRow = true;

            Assert.AreEqual(new[] { "E", "A", "C" }, Names(table));
            Assert.AreEqual(new XLCellValue[] { "E", "A", "C" }, table.HeadersRow().Cells().Select(c => c.Value));
        }

        [TestCase("B")]
        [TestCase("b")]
        [TestCase("'B")]
        public void Header_cell_does_not_accept_the_name_of_another_field(string name)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var cell = table.Worksheet.Cell("A1");

            Assert.Throws<ArgumentException>(() => cell.Value = name);

            Assert.AreEqual("A", cell.Value);
            Assert.AreEqual(new[] { "A", "B" }, Names(table));
            using var saved = SaveAndLoad(wb);
            Assert.AreEqual(new[] { "A", "B" }, Names(saved.Worksheet(1).Table("T")));
        }

        [Test]
        public void Field_does_not_accept_the_name_of_another_field()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");

            Assert.Throws<ArgumentException>(() => table.Field(0).Name = "b");

            Assert.AreEqual("A", table.Worksheet.Cell("A1").Value);
            Assert.AreEqual(new[] { "A", "B" }, Names(table));
        }

        [Test]
        public void Field_accepts_its_own_name_in_a_different_case()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "Name", "B");

            table.Field(0).Name = "NAME";
            table.Worksheet.Cell("B1").Value = "b";

            Assert.AreEqual(new[] { "NAME", "b" }, Names(table));
        }

        [TestCase(true)]
        [TestCase(false)]
        public void Header_cell_has_a_text_after_a_write_of_a_number_that_is_the_name(bool isInsert)
        {
            // Excel accepts only a text in the header row of a table.
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "2020", "B");
            var cell = table.Worksheet.Cell("A1");

            if (isInsert)
                cell.InsertData(new[] { new object[] { 2020, "B" } });
            else
                cell.Value = 2020;

            Assert.AreEqual((XLCellValue)"2020", cell.Value);
            Assert.AreEqual(new[] { "2020", "B" }, Names(table));
        }

        [Test]
        public void Inserted_data_can_swap_the_names_of_fields()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;

            table.Worksheet.Cell("A1").InsertData(new[] { new[] { "B", "A" } });

            Assert.AreEqual(new[] { "B", "A", "C" }, Names(table));
            Assert.AreEqual("SUBTOTAL(109,[B])", table.Worksheet.Cell("A5").FormulaA1);
        }

        [Test]
        public void Header_without_a_text_gets_a_unique_name()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "Column1");
            var ws = table.Worksheet;

            ws.Cell("A1").Value = Blank.Value;
            Assert.AreEqual(new[] { "Column2", "B", "Column1" }, Names(table));

            ws.Cell("B1").InsertData(new[] { new object[] { "", "" } });
            Assert.AreEqual(new[] { "Column2", "Column3", "Column4" }, Names(table));
            Assert.AreEqual(new XLCellValue[] { "Column2", "Column3", "Column4" }, ws.Cells("A1:C1").Select(c => c.Value));
        }

        [Test]
        public void Short_row_of_inserted_data_frees_the_names_of_the_cleared_headers()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            ws.Row(1).InsertRowsAbove(1);

            ws.Cell("A1").InsertData(new[] { new object[] { 1, 2, 3 }, new object[] { "C" } });

            Assert.AreEqual(new[] { "C", "Column2", "Column3" }, Names(table));
        }

        [TestCase("C", "D")]
        [TestCase("D", "d")]
        public void Inserted_data_with_a_duplicate_name_does_not_change_the_sheet(string first, string second)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            var rows = new[] { new[] { first, second }, new[] { "new", "new" } };

            Assert.Throws<ArgumentException>(() => ws.Cell("A1").InsertData(rows));

            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));
            Assert.AreEqual(new XLCellValue[] { "A", "B", "C" }, ws.Cells("A1:C1").Select(c => c.Value));
            Assert.AreEqual(20, ws.Cell("A2").Value);
        }

        [Test]
        public void Inserted_data_above_the_table_can_reach_the_header_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var ws = table.Worksheet;
            ws.Row(1).InsertRowsAbove(2);

            ws.Cell("A2").InsertData(new[] { new object[] { "Title" }, new object[] { "B", "A" } });

            Assert.AreEqual(new[] { "B", "A" }, Names(table));
        }

        [Test]
        public void Cell_can_correct_a_duplicate_header_of_a_new_table()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { "A", "A" }, new[] { "x", "y" } });
            var table = ws.Range("A1:B2").CreateTable("T");

            for (var i = 0; i < 2; ++i)
                Assert.Throws<ArgumentException>(() => _ = table.Fields.Count());

            ws.Cell("B1").Value = "B";

            Assert.AreEqual(new[] { "A", "B" }, Names(table));
        }

        #endregion Field names

        #region Totals row

        [Test]
        public void Function_of_the_totals_row_replaces_the_label()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowTotalsRow = true;
            foreach (var field in table.Fields)
                field.TotalsRowLabel = "Total";

            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field(1).TotalsRowFormulaA1 = "1+1";
            table.Field(2).TotalsRowFormulaR1C1 = "R[-1]C";

            Assert.AreEqual(new string[] { null, null, null }, table.Fields.Select(f => f.TotalsRowLabel));
            Assert.AreEqual(new string[] { null, null, null }, SavedLabels(wb));
        }

        [Test]
        public void Function_none_keeps_the_label()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A");
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowLabel = "Total";

            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.None;

            Assert.AreEqual("Total", table.Field(0).TotalsRowLabel);
            Assert.AreEqual(new[] { "Total" }, SavedLabels(wb));
        }

        [Test]
        public void Totals_row_has_its_contents_again_after_it_was_hidden()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C", "D");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowLabel = "Total";
            table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field(2).TotalsRowFormulaA1 = "C4*2";

            table.ShowTotalsRow = false;
            Assert.IsTrue(ws.Row(5).IsEmpty());
            table.ShowTotalsRow = true;

            Assert.AreEqual("Total", ws.Cell("A5").Value);
            Assert.AreEqual(93, ws.Cell("B5").Value);
            Assert.AreEqual("C4*2", ws.Cell("C5").FormulaA1);
            Assert.IsTrue(ws.Cell("D5").IsEmpty());
            Assert.AreEqual(new[] { "Total", null, null, null }, SavedLabels(wb));
        }

        [TestCase("append", "SUM(C2:C4)*Rate!A1", 7)]
        [TestCase("shorter data", "SUM(C2)*Rate!A1", 3)]
        [TestCase("move down", "SUM(C4:C6)*Rate!A1", 7)]
        [TestCase("move right", "SUM(D2:D4)*Rate!A1", 5)]
        [TestCase("delete of a column", "SUM(B2:B4)*Rate!A1", 5)]
        [TestCase("delete of cells to the left", "SUM(B2:B4)*Rate!A1", 5)]
        [TestCase("change of another sheet", "SUM(C2:C4)*Rate!A2", 5)]
        [TestCase("new name of another sheet", "SUM(C2:C4)*Price!A1", 5)]
        public void Formula_of_a_hidden_totals_row_changes_like_the_formula_of_a_cell(string change, string expectedFormula, int totalsRow)
        {
            // The table with the visible totals row shows how the formula of a cell changes.
            foreach (var isHidden in new[] { false, true })
            {
                using var wb = new XLWorkbook();
                var table = AddTable(wb, "A", "B", "C");
                var ws = table.Worksheet;
                wb.AddWorksheet("Rate");
                table.ShowTotalsRow = true;
                table.Field("C").TotalsRowFormulaA1 = "SUM(C2:C4)*Rate!A1";
                table.ShowTotalsRow = !isHidden;

                if (change == "change of another sheet")
                    wb.Worksheet("Rate").Row(1).InsertRowsAbove(1);
                else if (change == "new name of another sheet")
                    wb.Worksheet("Rate").Name = "Price";
                else
                    ChangeSheet(table, change);

                table.ShowTotalsRow = true;

                var cell = table.Field("C").TotalsCell;
                Assert.AreEqual(expectedFormula, cell.FormulaA1);
                Assert.AreEqual(totalsRow, cell.Address.RowNumber);
            }
        }

        // No change of the sheet.
        [TestCase("A5/B5", "none", "A5/B5")]
        [TestCase("$A$5/B5", "none", "$A$5/B5")]
        [TestCase("SUM(A5:B5)", "none", "SUM(A5:B5)")]
        [TestCase("SUM(B2:B5)", "none", "SUM(B2:B5)")]
        [TestCase("SUM(B5:B8)", "none", "SUM(B5:B8)")]
        [TestCase("SUM(B4:B8)", "none", "SUM(B4:B8)")]
        [TestCase("A5/A8", "none", "A5/A8")]
        [TestCase("Main!A5/Main!A8", "none", "Main!A5/Main!A8")]

        // References to more columns than the table has, to a column, to a row and to the same cell of another sheet.
        [TestCase("SUM(A5:E5)", "none", "SUM(A5:E5)")]
        [TestCase("SUM(A5:E5)", "move right", "SUM(B5:F5)")]
        [TestCase("SUM(A4:E5)+SUM(D5:E5)", "none", "SUM(A4:E5)+SUM(D5:E5)")]
        [TestCase("SUM(A:A)+SUM(5:5)+Rate!A5", "none", "SUM(A:A)+SUM(5:5)+Rate!A5")]
        [TestCase("SUM(", "none", "SUM(")]

        // The spill of a reference.
        [TestCase("SUM(B5#)", "none", "SUM(B5#)")]
        [TestCase("SUM(B5#)", "delete of a column", "SUM(#REF!)")]

        // The table gets more rows or fewer rows.
        [TestCase("$A$5/B5+A8", "append", "$A$7/B7+A10")]
        [TestCase("SUM(B2:B5)", "append", "SUM(B2:B7)")]
        [TestCase("SUM(B5:B8)", "append", "SUM(B7:B10)")]
        [TestCase("SUM(", "append", "SUM(")]
        [TestCase("A5/B5+A8", "shorter data", "A3/B3+A6")]
        [TestCase("SUM(A2:B5)", "shorter data", "SUM(A2:B3)")]

        // The table moves.
        [TestCase("A5/B5+A8", "move down", "A7/B7+A10")]
        [TestCase("SUM(B2:B5)", "move down", "SUM(B4:B7)")]
        [TestCase("SUM(B5:B8)", "move down", "SUM(B7:B10)")]
        [TestCase("$A$5/B5+A8", "move right", "$B$5/C5+B8")]
        [TestCase("SUM(A5:B5)", "move right", "SUM(B5:C5)")]
        [TestCase("SUM(B4:B8)", "move right", "SUM(C4:C8)")]

        // The table gets or loses a column.
        [TestCase("A5/B5+A8", "insert of a column", "A5/C5+A8")]
        [TestCase("SUM(A5:B5)", "insert of a column", "SUM(A5:C5)")]
        [TestCase("A5/B5+A8", "delete of a column", "A5/#REF!+A8")]
        [TestCase("SUM(A5:B5)", "delete of a column", "SUM(A5)")]
        [TestCase("SUM(B5:B8)", "delete of cells below", "SUM(B5:B6)")]
        [TestCase("SUM(A5:B5)", "insert of cells in the table", "SUM(B5:C5)")]
        [TestCase("SUM(B2:B5)", "delete of the first two data rows", "SUM(B2:B3)")]
        [TestCase("B5/B8", "delete of rows below", "B5/#REF!")]

        // The table has no header row during the change or after it.
        [TestCase("A5/B5+A8", "delete of a column without a header row", "A5/#REF!+A8")]
        [TestCase("SUM(A5:B5)", "delete of a column without a header row", "SUM(A5)")]
        [TestCase("$A$5/B5", "insert of cells without a header row", "$B$5/C5")]
        [TestCase("SUM(B2:B5)", "insert of cells without a header row", "SUM(C2:C5)")]
        [TestCase("A5/B5", "delete of a column after the header row is back", "A5/#REF!")]
        [TestCase("A5/B5", "delete of a column after an append", "A7/#REF!")]

        // References with columns outside the table. The hide of the totals row does not move these columns.
        [TestCase("SUM(A5:E5)", "append", "SUM(A5:E5)")]
        [TestCase("SUM(A5:E5)", "delete of a column", "SUM(A5:D5)")]
        [TestCase("SUM(A5:E5)", "insert of a column", "SUM(A5:F5)")]
        [TestCase("SUM(C5:D5)", "append and shorter data", "SUM(D5)")]
        [TestCase("SUM(D4:E8)", "insert of cells in the table", "SUM(D4:E8)")]
        [TestCase("SUM(A4:E5)", "move down", "SUM(A6:E7)")]
        [TestCase("SUM(A4:E5)", "delete of the first two data rows", "SUM(A2:E3)")]

        [TestCase("SUM(D5:E5)", "delete of the column outside the table", "SUM(D5)")]
        [TestCase("SUM(A5:E5)", "shorter data; delete of row 5", "SUM(#REF!)")]

        // The reference loses its columns outside the table. The totals row moved before that.
        [TestCase("SUM(A5:D5)", "append; delete of column D", "SUM(A5:C5)")]
        [TestCase("SUM(A5:D5)", "append; delete of column D; move down", "SUM(A7:C7)")]
        [TestCase("SUM(A5:D5)", "append; delete of column D; delete of row 5", "SUM(#REF!)")]
        [TestCase("SUM(A5:D5)", "shorter data; delete of column D", "SUM(A5:C5)")]
        [TestCase("SUM(A5:D5)", "shorter data; delete of column D; move down", "SUM(A7:C7)")]

        // The sheet gets a new name.
        [TestCase("Main!A5/B5+Main!A8", "new name of the sheet", "'New name'!A5/B5+'New name'!A8")]
        public void Formula_of_a_totals_row_follows_the_cells(string formula, string change, string expectedFormula)
        {
            // The formula of a hidden totals row changes like the formula of a usual cell.
            foreach (var isHidden in new[] { false, true })
            {
                using var wb = new XLWorkbook();
                var table = AddTable(wb, "A", "B", "C");
                table.Worksheet.Name = "Main";
                wb.AddWorksheet("Rate");
                table.ShowTotalsRow = true;
                table.Field("C").TotalsRowFormulaA1 = formula;
                var usualCell = table.Worksheet.Cell("Z100");
                usualCell.FormulaA1 = formula;
                table.ShowTotalsRow = !isHidden;

                foreach (var step in change.Split("; "))
                    ChangeSheet(table, step);

                table.ShowTotalsRow = true;
                usualCell = table.Worksheet.CellsUsed(cell => cell.HasFormula && cell.Address.RowNumber > 50).Single();
                Assert.AreEqual(isHidden ? usualCell.FormulaA1 : expectedFormula, table.Field("C").TotalsRowFormulaA1, $"Hidden: {isHidden}");
                Assert.AreEqual(XLTotalsRowFunction.Custom, table.Field("C").TotalsRowFunction);
            }
        }

        // The hide of the totals row deletes the cells A5:C5, and the show inserts new cells.
        [TestCase("SUM(B2:B5)", "append", "SUM(B2:B4)")]
        [TestCase("A5/B5+A8", "move down", "#REF!/#REF!+A10")]
        [TestCase("SUM(A5:E5)", "append", "SUM(D5:E5)")]
        [TestCase("SUM(B2:C5)", "delete of a column", "SUM(B2:B4)")]
        public void Formula_of_a_hidden_totals_row_changes_with_the_sheet(string formula, string change, string expectedFormula)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = formula;
            table.ShowTotalsRow = false;

            ChangeSheet(table, change);
            table.ShowTotalsRow = true;

            Assert.AreEqual(expectedFormula, table.Field("C").TotalsRowFormulaA1);
        }

        [TestCase("A1:C7", "#REF!/#REF!+SUM(C2:C4)")]
        [TestCase("A1:C3", "#REF!/#REF!+SUM(B2:B5)")]
        public void Resize_does_not_change_the_formula_of_the_hidden_totals_row(string area, string expectedFormula)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = "A5/B5+SUM(B2:B5)";
            table.ShowTotalsRow = false;

            table.Resize(area);

            // An insert that includes only the rows of the table moves its columns.
            table.AsRange().InsertColumnsBefore(1);
            table.ShowTotalsRow = true;

            Assert.AreEqual(expectedFormula, table.Field("C").TotalsRowFormulaA1);
        }

        [Test]
        [Issue("209")]
        public void Reference_to_a_hidden_totals_row_is_an_error()
        {
            // Excel gives this formula after the same steps.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("A5").InsertTable(new[] { ("one", 1, 10), ("two", 2, 20), ("three", 3, 30) }, "T");
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field(2).TotalsRowFormulaA1 = "SUM(A9:B9,E9:F9)";

            table.ShowTotalsRow = false;
            ws.Row(7).InsertRowsAbove(1);
            table.ShowTotalsRow = true;

            Assert.AreEqual("SUM(#REF!,E10:F10)", ws.Cell("C10").FormulaA1);
            Assert.AreEqual(6, ws.Cell("B10").Value);
        }

        [TestCase("A1:C8", 8, "A8/$B$8+SUM(B2:B8)")]
        [TestCase("A1:C2", 3, "A3/$B$3+SUM(B2:B3)")]
        public void Resize_moves_the_formulas_of_the_totals_row(string area, int totalsRow, string expectedFormula)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C", "D");
            table.Resize("A1:C4");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field("C").TotalsRowFormulaA1 = "A5/$B$5+SUM(B2:B5)";

            table.Resize(area);

            Assert.AreEqual(expectedFormula, ws.Cell(totalsRow, 3).FormulaA1);
            Assert.AreEqual("SUBTOTAL(109,[A])", ws.Cell(totalsRow, 1).FormulaA1);
            using var loaded = SaveAndLoad(wb);
            Assert.AreEqual(expectedFormula, loaded.Worksheets.Single().Table("T").Field("C").TotalsRowFormulaA1);
        }

        // The table gets more rows. The cells between the old and the new totals row move up.
        [TestCase("SUM(B2:B4)", "A1:C8", "SUM(B2:B4)")]
        [TestCase("SUM(B5:B6)", "A1:C8", "SUM(B8)")]
        [TestCase("SUM(B3:B10)", "A1:C8", "SUM(B3:B10)")]
        [TestCase("SUM(B7:B10)+B6", "A1:C8", "SUM(B6:B10)+B5")]
        [TestCase("SUM(A5:D5)+SUM(D5:E9)", "A1:C8", "SUM(A5:D5)+SUM(D5:E9)")]
        [TestCase("SUM(A:A)+SUM(5:5)", "A1:C8", "SUM(A:A)+SUM(5:5)")]
        [TestCase("Main!A5+Other!A5", "A1:C8", "Main!A8+Other!A5")]

        // The table gets fewer rows. The cells from the new totals row move down.
        [TestCase("SUM(B2:B4)", "A1:C3", "SUM(B2:B5)")]
        [TestCase("SUM(B4:B5)", "A1:C2", "SUM(B3)")]
        [TestCase("SUM(B3:B10)+B7", "A1:C3", "SUM(B3:B11)+B8")]
        [TestCase("SUM(B1048576)", "A1:C3", "SUM(#REF!)")]
        [TestCase("SUM(B1048576#)+SUM(B7#)", "A1:C3", "SUM(#REF!)+SUM(B8#)")]

        // The insert also moves the cells below the new columns of the table.
        [TestCase("SUM(D5:E5)", "A1:E3", "SUM(D6:E6)")]
        [TestCase("SUM(D2:D10)", "A1:E3", "SUM(D2:D11)")]
        [TestCase("SUM(A5:D5)", "A1:E3", "SUM(A6:D6)")]
        [TestCase("SUM(D5:E5)", "A1:E8", "SUM(D5:E5)")]
        [Issue("209")]
        public void Resize_changes_the_references_of_the_totals_row(string formula, string newRange, string expected)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.Worksheet.Name = "Main";
            wb.AddWorksheet("Other");
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = formula;

            table.Resize(newRange);

            Assert.AreEqual(expected, table.Field("C").TotalsRowFormulaA1);
        }

        [TestCase("dynamic")]
        [TestCase("array")]
        [TestCase("normal")]
        public void Totals_row_keeps_the_type_of_a_formula(string type)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            table.Field("B").TotalsRowFormulaA1 = "SUM(A2:A4*B2:B4)";
            var cell = ws.Cell("B5");
            if (type == "dynamic")
                cell.SetDynamicFormulaA1(cell.FormulaA1);
            else if (type == "array")
                cell.AsRange().FormulaArrayA1 = cell.FormulaA1;

            table.ShowTotalsRow = false;
            table.ShowTotalsRow = true;
            table.Resize("A1:B6");

            cell = ws.Cell("B6");
            Assert.AreEqual("SUM(A2:A4*B2:B4)", cell.FormulaA1);
            Assert.AreEqual(type == "dynamic", cell.HasDynamicFormula);
            Assert.AreEqual(type == "array", cell.HasArrayFormula);
            if (type != "normal")
                Assert.AreEqual(20 * 21 + 30 * 31 + 40 * 41, cell.Value);
        }

        [Test]
        public void Copy_of_a_table_keeps_the_formula_of_the_hidden_totals_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowTotalsRow = true;
            table.Field("B").TotalsRowFormulaA1 = "SUM(B2:B4)+A9";
            table.ShowTotalsRow = false;

            // The move of the first table does not change the formula of the copy.
            var copy = table.CopyTo(wb.AddWorksheet());
            table.Worksheet.Row(1).InsertRowsAbove(1);
            table.ShowTotalsRow = true;
            copy.ShowTotalsRow = true;

            Assert.AreEqual("SUM(B3:B5)+A10", table.Field("B").TotalsRowFormulaA1);
            Assert.AreEqual("SUM(B2:B4)+A9", copy.Field("B").TotalsRowFormulaA1);
        }

        [TestCase("sheet", "A2/A8", "A2/A8")]
        [TestCase("sheet", "Main!A2/Main!A8+A5", "Main!A2/Main!A8+#REF!")]
        [TestCase("table", "A2/A8", "A2/A8")]
        [TestCase("table", "Main!A2/Main!A8+A5", "Main!A2/Main!A8+#REF!")]
        [TestCase("sheet with the same name in another workbook", "A2/A8", "A2/A8")]
        [TestCase("sheet with the same name in another workbook", "Main!A2/Main!A8", "Main!A2/Main!A8")]
        [TestCase("table in another workbook", "A2/A8", "A2/A8")]
        [TestCase("table in another workbook", "Main!A2/Main!A8", "Main!A2/Main!A7")]
        public void Copy_with_a_hidden_totals_row_has_the_formula_of_the_first_table(string copyType, string formula, string expected)
        {
            // An explicit sheet name stays, also in a sheet with a different name. The new totals row moves the cell A7 of its sheet.
            using var wb = new XLWorkbook();
            using var otherWorkbook = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.Worksheet.Name = "Main";
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = formula;
            table.ShowTotalsRow = false;

            var copy = copyType switch
            {
                "sheet" => table.Worksheet.CopyTo("Copy").Tables.Single(),
                "table" => table.CopyTo(wb.AddWorksheet("Copy")),
                "sheet with the same name in another workbook" => table.Worksheet.CopyTo(otherWorkbook).Tables.Single(),
                _ => table.CopyTo(otherWorkbook.AddWorksheet("Copy")),
            };
            table.ShowTotalsRow = true;
            copy.ShowTotalsRow = true;

            Assert.AreEqual(expected, copy.Field("C").TotalsRowFormulaA1);
        }

        [Test]
        public void Copy_of_a_formula_follows_the_cells_of_the_first_table()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.Worksheet.Name = "Main";
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = "Main!A4+A4";
            table.ShowTotalsRow = false;
            var copy = table.Worksheet.CopyTo("Copy").Tables.Single();

            table.Worksheet.Row(1).InsertRowsAbove(1);
            table.Worksheet.Name = "New name";
            copy.ShowTotalsRow = true;
            table.ShowTotalsRow = true;

            Assert.AreEqual("'New name'!A5+A4", copy.Field("C").TotalsRowFormulaA1);
            Assert.AreEqual("'New name'!A5+A5", table.Field("C").TotalsRowFormulaA1);
        }

        [Test]
        public void Copy_of_a_copy_in_another_workbook_keeps_the_references_to_the_first_table()
        {
            using var wb = new XLWorkbook();
            using var otherWorkbook = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.Worksheet.Name = "Main";
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = "SUM(Main!B2:B4)+Main!C1";
            table.ShowTotalsRow = false;

            var secondCopy = table.Worksheet.CopyTo("Copy").CopyTo(otherWorkbook, "Second copy").Tables.Single();
            secondCopy.ShowTotalsRow = true;

            Assert.AreEqual("SUM(Main!B2:B4)+Main!C1", secondCopy.Field("C").TotalsRowFormulaA1);
        }

        [Test]
        public void Write_to_a_header_row_with_three_equal_names_does_not_throw()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:C1").Value = "A";
            var table = ws.Range("A1:C3").CreateTable();

            ws.Cell("B1").Value = "B";
            ws.Cell("C1").Value = "C";

            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));
        }

        [Test]
        [Issue("184")]
        public void Hidden_totals_row_of_a_copied_sheet_uses_the_new_table_name()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            var table = ws.Cell("A1").InsertTable(new[] { new { A = 1 }, new { A = 2 } }, "Sales", true);
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowFormulaA1 = "MAX(Sales[A])*2";
            table.ShowTotalsRow = false;

            var copy = ws.CopyTo("Copy");
            copy.Tables.Single().ShowTotalsRow = true;
            table.ShowTotalsRow = true;

            Assert.AreEqual("MAX(Sales1[A])*2", copy.Cell("A4").FormulaA1);
            Assert.AreEqual("MAX(Sales[A])*2", ws.Cell("A4").FormulaA1);
        }

        [Test]
        public void Resize_to_more_rows_keeps_a_cell_below_the_table_that_has_the_text_of_the_label()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowLabel = "Total";
            table.Worksheet.Cell("A6").Value = "Total";

            table.Resize("A1:B8");

            Assert.AreEqual("Total", table.Worksheet.Cell("A5").Value);
            Assert.AreEqual("Total", table.Worksheet.Cell("A8").Value);
        }

        [Test]
        public void Resize_to_fewer_rows_removes_an_old_label_with_a_quote_prefix()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowLabel = "'2020";

            table.Resize("A1:B2");

            Assert.AreEqual("2020", table.Worksheet.Cell("A3").Value);
            Assert.AreEqual(1, table.Worksheet.CellsUsed(c => c.Value.Equals("2020")).Count());
        }

        [Test]
        public void Write_outside_the_header_row_does_not_read_the_header_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Range("A1:BZZ3");
            table.FirstRow().Value = "A";
            table.CreateTable();
            ws.Cell("A2").Value = 1;

            var allocated = GC.GetAllocatedBytesForCurrentThread();
            for (var i = 0; i < 100; ++i)
                ws.Cell("A2").Value = i;

            allocated = GC.GetAllocatedBytesForCurrentThread() - allocated;
            Assert.Less(allocated, 1_000_000);
        }

        [Test]
        public void Insert_of_data_above_a_table_reads_one_row_at_a_time_after_the_header_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("H2").Value = "Name";
            ws.Range("H2:H5").CreateTable();

            ws.Cell("A1").InsertData(GetRows());

            Assert.AreEqual(9, ws.Cell("B10").Value);

            IEnumerable<int[]> GetRows()
            {
                for (var i = 0; i < 10; ++i)
                {
                    if (i > 2)
                        Assert.AreEqual(i - 1, ws.Cell(i, 1).Value);

                    yield return [i, i];
                }
            }
        }

        [Test]
        public void Insert_of_two_empty_header_names_with_a_quote_prefix_gives_unique_names()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");

            table.Worksheet.Cell("A1").InsertData(new[] { new[] { "'", "'" } });

            Assert.AreEqual(3, Names(table).Distinct().Count());
            CollectionAssert.DoesNotContain(Names(table), "");
        }

        [Test]
        public void Append_of_fewer_values_keeps_the_totals_of_the_other_columns()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C", "D");
            table.ShowTotalsRow = true;
            table.Field("C").TotalsRowFormulaA1 = "SUM(C2:C4)";
            table.Field("D").TotalsRowLabel = "Total";

            table.AppendData(new[] { new object[] { 1, 2 } });

            Assert.AreEqual("SUM(C2:C4)", table.Field("C").TotalsRowFormulaA1);
            Assert.AreEqual("SUM(C2:C4)", table.Worksheet.Cell("C6").FormulaA1);
            Assert.AreEqual("Total", table.Worksheet.Cell("D6").Value);
        }

        [Test]
        public void Fields_without_a_header_row_go_with_their_columns()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowHeaderRow = false;
            var ws = table.Worksheet;
            var lastValue = ws.Cell("C2").Value;

            // Excel refuses a move of the cells of only some rows of the table. The fields stay.
            Assert.Throws<InvalidOperationException>(() => ws.Range("A2:A3").InsertColumnsBefore(1));
            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));
            Assert.Throws<InvalidOperationException>(() => ws.Range("A2:A3").Delete(XLShiftDeletedCells.ShiftCellsLeft));
            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));

            ws.Column(2).Delete();
            Assert.AreEqual(new[] { "A", "C" }, Names(table));
            Assert.AreEqual(lastValue, table.Field("C").DataCells.First().Value);

            ws.Column(2).InsertColumnsBefore(1);
            Assert.AreEqual(new[] { "A", "Column2", "C" }, Names(table));
            Assert.AreEqual(lastValue, table.Field("C").DataCells.First().Value);
        }

        [TestCase(true, 1)]
        [TestCase(true, 2)]
        [TestCase(true, 3)]
        [TestCase(false, 1)]
        [TestCase(false, 2)]
        [TestCase(false, 3)]
        public void Delete_of_a_table_column_removes_only_its_field(bool showHeaderRow, int column)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowLabel = "Label";
            table.Field("B").TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field("C").TotalsRowFunction = XLTotalsRowFunction.Maximum;
            table.ShowHeaderRow = showHeaderRow;
            if (!showHeaderRow)
            {
                // The method finds the field with the text of the first cell.
                table.DataRange.FirstRow().Cell(column).Value = table.Field(column - 1).Name;
            }

            var expected = GetFields();
            expected.RemoveAt(column - 1);

            table.Column(column).Delete();

            CollectionAssert.AreEqual(expected, GetFields());
            CollectionAssert.AreEqual(new[] { 0, 1 }, table.Fields.Select(f => f.Index));
            using var loaded = SaveAndLoad(wb);
            table = loaded.Worksheet(1).Table("T");
            CollectionAssert.AreEqual(expected, GetFields());

            List<(string, XLTotalsRowFunction, string)> GetFields()
            {
                return table.Fields.Select(f => (f.Name, f.TotalsRowFunction, f.TotalsRowLabel)).ToList();
            }
        }

        [Test]
        public void Delete_of_all_columns_of_a_table_removes_the_table([Values] bool showHeaderRow)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A");
            table.ShowHeaderRow = showHeaderRow;
            table.FirstRow().Cell(1).Value = "A";

            table.Column(1).Delete();

            Assert.IsFalse(table.RangeAddress.IsValid);
            Assert.IsFalse(wb.Worksheet(1).Tables.Any());
        }

        [Test]
        public void New_first_columns_of_a_table_without_header_row_keep_the_other_fields_at_their_columns()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowHeaderRow = false;
            var lastValue = table.Field("B").DataCells.First().Value;

            table.InsertColumnsBefore(2, true);

            Assert.AreEqual("A2:D4", table.RangeAddress.ToString());
            Assert.AreEqual(new[] { "Column1", "Column2", "A", "B" }, Names(table));
            Assert.AreEqual(lastValue, table.Field("B").DataCells.First().Value);
        }

        [TestCase("")]
        [TestCase(null)]
        public void Field_does_not_accept_an_empty_name(string name)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");

            Assert.Throws<ArgumentException>(() => table.Field(0).Name = name);

            Assert.AreEqual(new[] { "A", "B" }, Names(table));
            Assert.AreEqual("A", table.Worksheet.Cell("A1").Value);
        }

        [Test]
        public void Insert_of_a_column_ignores_a_table_that_is_out_of_the_sheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Range("A1048575:B1048576").CreateTable("T");
            table.ShowHeaderRow = false;
            ws.Row(2).InsertRowsAbove(5);
            Assert.IsFalse(table.RangeAddress.IsValid);

            Assert.DoesNotThrow(() => ws.Column(1).InsertColumnsBefore(1));
        }

        [Test]
        public void Fields_are_correct_when_two_changes_give_the_first_area_again()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            Assert.AreEqual(new[] { "A", "B", "C" }, Names(table));

            // No code reads the fields between the two changes.
            ws.Column(1).Delete();
            ws.Column(2).InsertColumnsBefore(1);

            Assert.AreEqual("A1:C4", table.RangeAddress.ToString());
            Assert.AreEqual(new[] { "B", "Column2", "C" }, Names(table));
        }

        [TestCase(true)]
        [TestCase(false)]
        public void Blank_header_cell_keeps_the_total_of_its_field_after_a_move_of_the_table(bool isLoaded)
        {
            using var created = new XLWorkbook();
            var createdTable = AddTable(created, "A", "B");
            createdTable.ShowTotalsRow = true;
            createdTable.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            using var loaded = SaveAndLoad(created);
            var table = isLoaded ? loaded.Worksheets.Single().Tables.Single() : createdTable;
            var ws = table.Worksheet;

            // No code reads the fields between the move and the change of the header cell.
            ws.Row(1).InsertRowsAbove(1);
            ws.Cell("A2").Value = Blank.Value;

            Assert.AreEqual(new[] { "Column1", "B" }, Names(table));
            Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field(0).TotalsRowFunction);
            Assert.AreEqual("SUBTOTAL(109,[Column1])", ws.Cell("A6").FormulaA1);
            Assert.AreEqual(90, ws.Cell("A6").Value);
        }

        [Test]
        public void New_name_of_a_field_goes_to_its_column_after_an_insert_of_a_column()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "X", "Y");
            table.ShowTotalsRow = true;
            var field = table.Field("Y");
            field.TotalsRowFunction = XLTotalsRowFunction.Sum;
            var ws = table.Worksheet;

            ws.Column(2).InsertColumnsBefore(1);
            field.Name = "New";

            Assert.AreEqual(new[] { "X", "Column2", "New" }, Names(table));
            Assert.AreEqual("New", ws.Cell("C1").Value);
            Assert.AreEqual("SUBTOTAL(109,[New])", ws.Cell("C5").FormulaA1);
            Assert.False(ws.Cell("B5").HasFormula);
        }

        [Test]
        public void Name_that_is_too_long_for_a_cell_does_not_change_the_field()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");

            Assert.Catch<ArgumentException>(() => table.Field("A").Name = new string('x', 32768));

            Assert.AreEqual("A", table.Field(0).Name);
            table.Field(0).Name = "Z";
            Assert.AreEqual(new[] { "Z", "B" }, Names(table));
        }

        [Test]
        public void Name_of_a_deleted_column_is_free_in_a_table_without_header_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            table.ShowHeaderRow = false;

            table.Worksheet.Column(3).Delete();
            table.Field("A").Name = "C";

            Assert.AreEqual(new[] { "C", "B" }, Names(table));
        }

        [TestCase(true)]
        [TestCase(false)]
        public void Transposed_records_are_read_one_time(bool isAppend)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var reads = 0;
            var data = new[] { Record(1, 2), Record(3) };

            if (isAppend)
                table.AppendData(data, transpose: true);
            else
                table.ReplaceData(data, transpose: true);

            Assert.AreEqual(2, reads);
            var ws = table.Worksheet;
            var row = isAppend ? 5 : 2;
            Assert.AreEqual(1, ws.Cell(row, 1).Value);
            Assert.AreEqual(3, ws.Cell(row, 2).Value);
            Assert.AreEqual(2, ws.Cell(row + 1, 1).Value);
            Assert.AreEqual(row + 1, table.RangeAddress.LastAddress.RowNumber);

            IEnumerable<int> Record(params int[] values)
            {
                reads++;
                foreach (var value in values)
                    yield return value;
            }
        }

        [Test]
        public void Function_that_was_set_without_a_totals_row_appears_with_the_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Custom;

            table.ShowTotalsRow = true;

            Assert.AreEqual("SUBTOTAL(109,[A])", table.Worksheet.Cell("A5").FormulaA1);
            Assert.IsFalse(table.Worksheet.Cell("B5").HasFormula);
        }

        [Test]
        public void Label_with_a_quote_prefix_is_saved_with_the_text_of_the_cell()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowTotalsRow = true;
            table.Field("A").TotalsRowLabel = "'2020";

            Assert.AreEqual(new[] { "2020", null }, SavedLabels(wb));
            using var loaded = SaveAndLoad(wb);
            var loadedTable = loaded.Worksheets.Single().Table("T");
            Assert.AreEqual("2020", loadedTable.Field("A").TotalsRowLabel);
            Assert.AreEqual("2020", loadedTable.Field("A").TotalsCell.Value);
            Assert.AreEqual(new[] { "2020", null }, SavedLabels(loaded));
        }

        [Test]
        public void Label_that_the_cell_does_not_have_is_not_saved()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B", "C");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            foreach (var field in table.Fields)
                field.TotalsRowLabel = "Total";

            ws.Cell("A5").FormulaA1 = "1+1";
            ws.Cell("B5").Clear(XLClearOptions.Contents);
            ws.Cell("B5").Style.Font.Bold = true;

            Assert.AreEqual(new[] { null, null, "Total" }, SavedLabels(wb));
            using var saved = SaveAndLoad(wb);
            var savedSheet = saved.Worksheet(1);
            Assert.AreEqual("1+1", savedSheet.Cell("A5").FormulaA1);
            Assert.AreEqual(Blank.Value, savedSheet.Cell("B5").Value);
            Assert.AreEqual("Total", savedSheet.Cell("C5").Value);
        }

        [Test]
        public void Load_keeps_the_function_of_a_column_that_also_has_a_label()
        {
            // Earlier versions wrote the label together with the function.
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var table = AddTable(wb, "A", "B");
                table.ShowTotalsRow = true;
                table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
                wb.SaveAs(ms);
            }

            ChangeTable(ms, table => table.TableColumns.Elements<TableColumn>().First().TotalsRowLabel = "Total");

            using var loaded = new XLWorkbook(ms);
            var field = loaded.Worksheet(1).Table("T").Field(0);
            Assert.AreEqual(XLTotalsRowFunction.Sum, field.TotalsRowFunction);
            Assert.IsNull(field.TotalsRowLabel);
            Assert.AreEqual("SUBTOTAL(109,[A])", loaded.Worksheet(1).Cell("A5").FormulaA1);
        }

        [Test]
        public void Total_follows_the_name_of_its_field()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var ws = table.Worksheet;
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;

            table.Field(0).Name = "New";
            ws.Cell("B1").Value = "New name";

            Assert.AreEqual("SUBTOTAL(109,[New])", ws.Cell("A5").FormulaA1);
            Assert.AreEqual("SUBTOTAL(109,T[New name])", ws.Cell("B5").FormulaA1);
            Assert.AreEqual(90, ws.Cell("A5").Value);
            Assert.AreEqual(93, ws.Cell("B5").Value);
        }

        [TestCase("Price [EUR]", "SUBTOTAL(109,T[Price '[EUR']])")]
        [TestCase("a]b", "SUBTOTAL(109,[a']b])")]
        [TestCase("a[b", "SUBTOTAL(109,[a'[b])")]
        [TestCase("a'b", "SUBTOTAL(109,[a''b])")]
        [TestCase("a#b", "SUBTOTAL(109,[a'#b])")]
        [TestCase("x'[#]", "SUBTOTAL(109,[x'''['#']])")]
        [TestCase(" a]", "SUBTOTAL(109,T[[ a']]])")]
        public void Total_escapes_the_special_characters_of_a_field_name(string name, string formula)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.Field(0).Name = name;
            table.ShowTotalsRow = true;

            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;

            Assert.AreEqual(formula, table.Worksheet.Cell("A5").FormulaA1);
            Assert.AreEqual(90, table.Worksheet.Cell("A5").Value);
            using var saved = SaveAndLoad(wb);
            Assert.AreEqual(formula, saved.Worksheet(1).Cell("A5").FormulaA1);
            Assert.AreEqual(name, saved.Worksheet(1).Table("T").Field(0).Name);
        }

        [TestCase("a\nb")]
        [TestCase("a_x000a_b")]
        [TestCase("a\u0001b")]
        public void Label_stays_the_same_after_a_save_and_a_load(string label)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A");
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowLabel = label;

            using var saved = SaveAndLoad(wb);

            Assert.AreEqual(label, saved.Worksheet(1).Table("T").Field(0).TotalsRowLabel);
            Assert.AreEqual(label, saved.Worksheet(1).Cell("A5").Value);
        }

        [Test]
        public void Load_decodes_a_label()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var table = AddTable(wb, "A");
                table.ShowTotalsRow = true;
                table.Field(0).TotalsRowLabel = "a\nb";
                wb.SaveAs(ms);
            }

            ChangeTable(ms, table => table.TableColumns.Elements<TableColumn>().First().TotalsRowLabel = "a_x000a_b");

            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual("a\nb", loaded.Worksheet(1).Cell("A5").Value);
        }

        #endregion Totals row

        #region Header row, name and sort

        [Test]
        public void Header_row_of_a_table_in_the_first_row_moves_the_table_down()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            var ws = table.Worksheet;
            table.ShowHeaderRow = false;
            ws.Row(1).Delete();
            ws.Cell("C1").Value = "right";
            Assert.AreEqual("A1:B3", table.RangeAddress.ToString());

            table.ShowHeaderRow = true;

            Assert.AreEqual("A1:B4", table.RangeAddress.ToString());
            Assert.AreEqual(new XLCellValue[] { "A", "B" }, ws.Cells("A1:B1").Select(c => c.Value));
            Assert.AreEqual(new XLCellValue[] { 20, 30, 40 }, ws.Cells("A2:A4").Select(c => c.Value));
            Assert.AreEqual("right", ws.Cell("C1").Value);
            using var saved = SaveAndLoad(wb);
            Assert.AreEqual("A1:B4", saved.Worksheet(1).Table("T").RangeAddress.ToString());
        }

        [Test]
        public void Load_uses_the_display_name_of_a_table()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var table = AddTable(wb, "A");
                table.Worksheet.Cell("D1").FormulaA1 = "SUM(T[A])";
                wb.SaveAs(ms);
            }

            ChangeTable(ms, table => table.Name = "Internal");

            using var loaded = new XLWorkbook(ms);
            loaded.RecalculateAllFormulas();
            Assert.AreEqual("T", loaded.Worksheet(1).Tables.Single().Name);
            Assert.AreEqual(90, loaded.Worksheet(1).Cell("D1").Value);
        }

        [Test]
        public void Load_uses_the_name_of_a_table_without_a_display_name()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                AddTable(wb, "A");
                wb.SaveAs(ms);
            }

            ChangeTable(ms, table => table.DisplayName = "");

            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual("T", loaded.Worksheet(1).Tables.Single().Name);
        }

        [TestCase("First Name", XLSortOrder.Ascending, 20)]
        [TestCase("First Name", XLSortOrder.Descending, 40)]
        [TestCase("First Name DESC", XLSortOrder.Ascending, 40)]
        [TestCase("First Name  asc", XLSortOrder.Descending, 20)]
        [TestCase("Key Desc", XLSortOrder.Ascending, 20)]
        [TestCase("Key Desc Desc, First Name", XLSortOrder.Ascending, 40)]
        [TestCase("1 DESC", XLSortOrder.Ascending, 40)]
        public void Sort_accepts_a_field_name_with_spaces(string sortBy, XLSortOrder order, int firstValue)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "First Name", "Key Desc");
            table.Worksheet.Cell("A2").Value = 30;
            table.Worksheet.Cell("B2").Value = 31;
            table.Worksheet.Cell("A3").Value = 20;
            table.Worksheet.Cell("B3").Value = 21;

            table.Sort(sortBy, order);

            Assert.AreEqual(firstValue, table.Worksheet.Cell("A2").Value);
        }

        [Issue("230")]
        [TestCase("A, x", "B", "A, x", "20,30,40")]
        [TestCase("A, x", "B", "A, x DESC", "40,30,20")]
        [TestCase("A, x", "B", "B DESC, A, x", "40,20,30")]
        [TestCase("A, x", "B", "A, x desc, B", "40,30,20")]
        [TestCase("A,", "B", "A, , B", "20,30,40")]
        [TestCase("A", "A, x", "A, x", "30,20,40")]
        [TestCase("1,500", "B", "1,500 DESC", "40,30,20")]
        [TestCase("B", "2024", "2024", "30,20,40")]
        [TestCase("B", "2024", "2024 DESC, B", "40,20,30")]
        [TestCase("2", "1", "2", "20,30,40")]
        [TestCase("2", "1", "1 DESC", "40,20,30")]
        [TestCase("B", "A ", "A ", "30,20,40")]
        [TestCase("B", " A", " A DESC", "40,20,30")]
        public void Sort_finds_a_field_with_a_comma_or_only_digits_or_spaces_around_its_name(string first, string second, string sortBy, string expected)
        {
            using var wb = new XLWorkbook();
            var table = AddTableToSort(wb, first, second);

            table.Sort(sortBy);

            Assert.AreEqual(expected, GetFirstDataColumn(table));
        }

        [Issue("230")]
        [TestCase("A, x", "20,30,40")]
        [TestCase("A, 2", "20,30,40")]
        [TestCase("A, x DESC, 1", "20,30,40")]
        public void Sort_splits_the_text_at_each_comma_if_each_part_has_a_meaning(string sortBy, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("A1").InsertData(new object[]
            {
                ("A", "x", "A, x", "A, 2"), (30, 1, 7, 7), (20, 2, 8, 8), (40, 3, 5, 5),
            }).CreateTable();

            table.Sort(sortBy);

            Assert.AreEqual(expected, GetFirstDataColumn(table));

            // The number of the column has only one meaning.
            table.Sort(table.Field("A, x").Index + 1);

            Assert.AreEqual("40,30,20", GetFirstDataColumn(table));
        }

        [TestCase("First Name")]
        [TestCase("First, Third")]
        [TestCase("First,")]
        [TestCase("First, DESC")]
        [TestCase("")]
        public void Sort_by_an_unknown_field_throws(string sortBy)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "First", "Second");

            Assert.Throws<ArgumentOutOfRangeException>(() => table.Sort(sortBy));
        }

        [Issue("230")]
        [TestCase("A", "B, C", "A, B", "C", "A, B, C", "1 2")]
        [TestCase("A", "B", " B DESC", "C", "A, B DESC", "1 2D")]
        [TestCase("A", "B", " B DESC", "C", "B,  B DESC", "2 2D")]
        [TestCase("A", " 4", "B", "C", "A, 4", "1 4")]
        [TestCase("A", " B", "C", "D", "A, B DESC, C", "1 2D 3")]
        [TestCase("A", " B DESC", "C", "D", "A, B DESC, C", "1 2 3")]
        public void Sort_uses_the_shortest_names_first_and_then_the_spaces_around_them(string name1, string name2, string name3, string name4, string sortBy, string expected)
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, name1, name2, name3, name4);

            table.Sort(sortBy);

            var columns = table.SortColumns.Select(column => column.ElementNumber + (column.SortOrder == XLSortOrder.Descending ? "D" : ""));
            Assert.AreEqual(expected, string.Join(' ', columns));
        }

        [Test]
        public void Sort_by_a_number_that_is_not_in_the_table_throws_and_changes_nothing([Values(-1, 0, 3)] int column)
        {
            using var wb = new XLWorkbook();
            var ws = AddTableToSort(wb, "First", "Second").Worksheet;
            ws.Column(1).InsertColumnsBefore(2);
            ws.Cell("B2").InsertData(new[] { 3, 2, 1 });
            var table = ws.Tables.Single();
            table.SortColumns.Add(2);

            Assert.Throws<ArgumentException>(() => table.Sort(column.ToString()));
            Assert.Throws<ArgumentException>(() => table.Sort(column));

            Assert.AreEqual("40,20,30", GetFirstDataColumn(table));
            Assert.AreEqual(2, table.SortColumns.Single().ElementNumber);
        }

        [Test]
        public void Sort_by_a_number_returns_the_range_of_the_table()
        {
            using var wb = new XLWorkbook();
            var table = AddTableToSort(wb, "First", "Second");

            Assert.AreEqual("A1:B4", table.Sort(1).RangeAddress.ToString());
            Assert.AreEqual("A1:B4", table.Sort().RangeAddress.ToString());
            Assert.AreEqual("A2:B4", table.Sort("First").RangeAddress.ToString());
        }

        [TestCase(1, "20,30,40")]
        [TestCase(2, "30,20,40")]
        public void Sort_by_a_column_number_keeps_the_header_row_and_the_totals_row(int column, string expected)
        {
            using var wb = new XLWorkbook();
            var table = AddTableToSort(wb, "First", "Second");
            table.ShowTotalsRow = true;
            table.Field("First").TotalsRowLabel = "Total";

            table.Sort(column);

            Assert.AreEqual(expected, GetFirstDataColumn(table));
            Assert.AreEqual("First", table.HeadersRow().Cell(1).Value);
            Assert.AreEqual("Total", table.TotalsRow().Cell(1).Value);

            table.Sort(column, XLSortOrder.Descending);

            Assert.AreEqual(string.Join(',', expected.Split(',').Reverse()), GetFirstDataColumn(table));
        }

        [Test]
        public void Sort_without_a_parameter_uses_the_sort_columns_of_the_table()
        {
            using var wb = new XLWorkbook();
            var table = AddTableToSort(wb, "First", "Second");

            table.Sort();
            Assert.AreEqual("20,30,40", GetFirstDataColumn(table));

            table.SortColumns.Clear();
            table.SortColumns.Add(2, XLSortOrder.Descending);
            table.Sort();

            Assert.AreEqual("40,20,30", GetFirstDataColumn(table));
            Assert.AreEqual("First", table.HeadersRow().Cell(1).Value);
        }

        #endregion Header row, name and sort

        /// <summary>
        /// Adds the table T with three data rows in the rows 2 to 4. A value is ten times the row plus the position of the column.
        /// </summary>
        private static IXLTable AddTable(XLWorkbook wb, params string[] headers)
        {
            var ws = wb.AddWorksheet();
            for (var column = 0; column < headers.Length; ++column)
            {
                ws.Cell(1, column + 1).Value = headers[column];
                for (var row = 2; row <= 4; ++row)
                    ws.Cell(row, column + 1).Value = row * 10 + column;
            }

            return ws.Range(1, 1, 4, headers.Length).CreateTable("T");
        }

        /// <summary>
        /// Adds a table with a different order of the rows for each of its two columns.
        /// </summary>
        private static IXLTable AddTableToSort(XLWorkbook wb, string first, string second)
        {
            return wb.AddWorksheet().Cell("A1").InsertData(new object[] { (first, second), (40, 3), (20, 2), (30, 1) }).CreateTable();
        }

        private static string GetFirstDataColumn(IXLTable table)
        {
            return string.Join(',', table.DataRange.Column(1).Cells().Select(cell => cell.GetString()));
        }

        private static void ChangeSheet(IXLTable table, string change)
        {
            var ws = table.Worksheet;
            switch (change)
            {
                case "none":
                    break;
                case "append":
                    table.AppendData(new[] { new object[] { 1, 2, 3 }, new object[] { 4, 5, 6 } });
                    break;
                case "shorter data":
                    table.ReplaceData(new[] { new object[] { 1, 2, 3 } });
                    break;
                case "move down":
                    ws.Row(1).InsertRowsAbove(2);
                    break;
                case "move right":
                    ws.Column(1).InsertColumnsBefore(1);
                    break;
                case "insert of cells in the table":
                    table.AsRange().InsertColumnsBefore(1);
                    break;
                case "insert of cells without a header row":
                    table.ShowHeaderRow = false;
                    table.AsRange().InsertColumnsBefore(1);
                    break;
                case "delete of a column without a header row":
                    table.ShowHeaderRow = false;
                    table.Field("B").Delete();
                    break;
                case "delete of a column after the header row is back":
                    table.ShowHeaderRow = false;
                    table.ShowHeaderRow = true;
                    table.Field("B").Delete();
                    break;
                case "delete of a column after an append":
                    ChangeSheet(table, "append");
                    table.Field("B").Delete();
                    break;
                case "append and shorter data":
                    ChangeSheet(table, "append");
                    table.ReplaceData(new[] { new object[] { 1, 2, 3 }, new object[] { 4, 5, 6 }, new object[] { 7, 8, 9 } });
                    break;
                case "delete of column D":
                    ws.Column(4).Delete();
                    break;
                case "delete of row 5":
                    ws.Row(5).Delete();
                    break;
                case "delete of the column outside the table":
                    ws.Column(5).Delete();
                    break;
                case "delete of the first two data rows":
                    ws.Row(2).Delete();
                    ws.Row(2).Delete();
                    break;
                case "delete of rows below":
                    // The hidden totals row has no row in the sheet, so the row below has the number 7.
                    ws.Row(table.ShowTotalsRow ? 8 : 7).Delete();
                    break;
                case "insert of a column":
                    ws.Column(2).InsertColumnsBefore(1);
                    break;
                case "delete of a column":
                    table.Field("B").Delete();
                    break;
                case "delete of cells to the left":
                    ws.Range("A1:A20").Delete(XLShiftDeletedCells.ShiftCellsLeft);
                    break;
                case "delete of cells below":
                    ws.Range(table.LastRow().RowNumber() + 2, 1, table.LastRow().RowNumber() + 3, 3).Delete(XLShiftDeletedCells.ShiftCellsUp);
                    break;
                case "new name of the sheet":
                    ws.Name = "New name";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(change));
            }
        }

        private static List<string> Names(IXLTable table) => table.Fields.Select(f => f.Name).ToList();

        private static XLWorkbook SaveAndLoad(XLWorkbook wb)
        {
            var ms = new MemoryStream();
            wb.SaveAs(ms, validate: true);
            return new XLWorkbook(ms);
        }

        private static string[] SavedLabels(XLWorkbook wb)
        {
            using var ms = new MemoryStream();
            wb.SaveAs(ms, validate: true);
            using var document = SpreadsheetDocument.Open(ms, false);
            var table = document.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table!;
            return table.TableColumns.Elements<TableColumn>().Select(c => c.TotalsRowLabel?.Value).ToArray();
        }

        private static void ChangeTable(MemoryStream ms, Action<Table> change)
        {
            using var document = SpreadsheetDocument.Open(ms, true);
            change(document.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table!);
        }
    }
}
