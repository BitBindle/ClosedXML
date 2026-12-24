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

            // The copy of a cell does not change the field. The insert of a column makes the table read the header row.
            ws.Cell("A1").CopyTo(ws.Cell("B1"));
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
            var table = AddTable(wb, "X", "Column3");
            table.ShowHeaderRow = false;

            table.Worksheet.Column(2).InsertColumnsBefore(1);

            Assert.AreEqual(new[] { "X", "Column3", "Column4" }, Names(table));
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

                if (change == "append")
                    table.AppendData(new[] { new object[] { 1, 2, 3 }, new object[] { 4, 5, 6 } });
                else if (change == "shorter data")
                    table.ReplaceData(new[] { new object[] { 1, 2, 3 } });
                else if (change == "move down")
                    ws.Row(1).InsertRowsAbove(2);
                else if (change == "move right")
                    ws.Column(1).InsertColumnsBefore(1);
                else if (change == "delete of a column")
                    table.Field("B").Delete();
                else if (change == "delete of cells to the left")
                    ws.Range("A1:A20").Delete(XLShiftDeletedCells.ShiftCellsLeft);
                else if (change == "change of another sheet")
                    wb.Worksheet("Rate").Row(1).InsertRowsAbove(1);
                else
                    wb.Worksheet("Rate").Name = "Price";

                table.ShowTotalsRow = true;

                var cell = table.Field("C").TotalsCell;
                Assert.AreEqual(expectedFormula, cell.FormulaA1);
                Assert.AreEqual(totalsRow, cell.Address.RowNumber);
            }
        }

        [Test]
        public void Copy_of_a_table_keeps_the_formula_of_the_hidden_totals_row()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "A", "B");
            table.ShowTotalsRow = true;
            table.Field("B").TotalsRowFormulaA1 = "SUM(B2:B4)";
            table.ShowTotalsRow = false;

            var copy = table.CopyTo(wb.AddWorksheet());
            copy.ShowTotalsRow = true;

            Assert.AreEqual("SUM(B2:B4)", copy.Field("B").TotalsRowFormulaA1);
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

        [Test]
        public void Sort_by_an_unknown_field_throws()
        {
            using var wb = new XLWorkbook();
            var table = AddTable(wb, "First", "Second");

            Assert.Throws<ArgumentOutOfRangeException>(() => table.Sort("First Name"));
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
