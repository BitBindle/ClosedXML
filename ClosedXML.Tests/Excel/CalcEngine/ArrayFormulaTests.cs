using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    public class ArrayFormulaTests
    {
        [Test]
        public void ArrayFormulaIsSaved()
        {
            TestHelper.CreateAndCompare(wb =>
            {
                var ws = wb.AddWorksheet();
                ws.Range("A1:B2").FormulaArrayA1 = "1+2";
            }, @"Other\Formulas\ArrayFormula.xlsx");
        }

        [Test]
        public void ArrayFormulaCanBeLoaded()
        {
            TestHelper.LoadAndAssert(wb =>
            {
                var ws = wb.Worksheets.First();

                foreach (var arrayFormulaCell in ws.Range("A1:B2").Cells())
                {
                    Assert.AreEqual("1+2", arrayFormulaCell.FormulaA1);
                    Assert.AreEqual("A1:B2", arrayFormulaCell.FormulaReference.ToStringRelative());
                }

                var outsideCell = ws.Cell("A3");
                Assert.IsEmpty(outsideCell.FormulaA1);
                Assert.Null(outsideCell.FormulaReference);
            }, @"Other\Formulas\ArrayFormula.xlsx");
        }

        [Test]
        public void CanBeOnlyForOneCell()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var oneCell = ws.Cell("B3");

            oneCell.AsRange().FormulaArrayA1 = "2+5";

            Assert.True(oneCell.HasArrayFormula);
            Assert.AreEqual("2+5", oneCell.FormulaA1);
            Assert.AreEqual("B3:B3", oneCell.FormulaReference.ToStringRelative());
        }

        [Test]
        [Issue("112")]
        public void Array_formula_in_one_cell_in_the_first_cell_of_the_sheet_has_a_reference()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");

            cell.AsRange().FormulaArrayA1 = "2+5";

            Assert.AreEqual("A1:A1", cell.FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("112")]
        public void Array_formula_in_one_cell_in_the_first_cell_of_the_sheet_is_saved_and_loaded()
        {
            using var stream = new System.IO.MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet().Cell("A1").AsRange().FormulaArrayA1 = "2+5";
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var cell = loaded.Worksheet(1).Cell("A1");
            Assert.True(cell.HasArrayFormula);
            Assert.AreEqual("2+5", cell.FormulaA1);
            Assert.AreEqual("A1:A1", cell.FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("112")]
        public void Array_formula_reference_cannot_be_set_to_null()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            var cell = ws.Cell("B2");

            Assert.Throws<ArgumentException>(() => cell.FormulaReference = null);
            Assert.AreEqual("B2:C3", cell.FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("112")]
        public void Data_table_reference_cannot_be_set_to_null()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);
            var cell = ws.Cell("B2");

            Assert.Throws<ArgumentException>(() => cell.FormulaReference = null);
            Assert.AreEqual("B2:C3", cell.FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("112")]
        public void Normal_formula_reference_can_be_set_to_null()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("B2");
            cell.FormulaA1 = "2+5";

            cell.FormulaReference = null;

            Assert.IsNull(cell.FormulaReference);
            Assert.AreEqual("2+5", cell.FormulaA1);
        }

        private static readonly object[] PartialWrites =
        {
            new object[] { "value", (Action<IXLWorksheet>)(ws => ws.Cell("C3").Value = 7) },
            new object[] { "blank value", (Action<IXLWorksheet>)(ws => ws.Cell("B2").Value = Blank.Value) },
            new object[] { "set value", (Action<IXLWorksheet>)(ws => ws.Cell("C3").SetValue(7)) },
            new object[] { "date", (Action<IXLWorksheet>)(ws => ws.Cell("C3").Value = new DateTime(2020, 1, 1)) },
            new object[] { "A1 formula", (Action<IXLWorksheet>)(ws => ws.Cell("C3").FormulaA1 = "1+1") },
            new object[] { "no A1 formula", (Action<IXLWorksheet>)(ws => ws.Cell("C3").FormulaA1 = null) },
            new object[] { "R1C1 formula", (Action<IXLWorksheet>)(ws => ws.Cell("C3").FormulaR1C1 = "1+1") },
            new object[] { "dynamic formula", (Action<IXLWorksheet>)(ws => ws.Cell("C3").SetDynamicFormulaA1("1+1")) },
            new object[] { "value of a range", (Action<IXLWorksheet>)(ws => ws.Range("A1:B3").Value = 7) },
            new object[] { "set value of a range", (Action<IXLWorksheet>)(ws => ws.Range("A1:B3").SetValue(7)) },
            new object[] { "A1 formula of a range", (Action<IXLWorksheet>)(ws => ws.Range("A1:B3").FormulaA1 = "1+1") },
            new object[] { "R1C1 formula of a range", (Action<IXLWorksheet>)(ws => ws.Range("A1:B3").FormulaR1C1 = "1+1") },
            new object[] { "value of ranges", (Action<IXLWorksheet>)(ws => ws.Ranges("A1,B2:B3").Value = 7) },
            new object[] { "value of cells", (Action<IXLWorksheet>)(ws => ws.Cells("A1,B2:B3").Value = 7) },
            new object[] { "A1 formula of cells", (Action<IXLWorksheet>)(ws => ws.Cells("A1,B2:B3").FormulaA1 = "1+1") },
            new object[] { "R1C1 formula of cells", (Action<IXLWorksheet>)(ws => ws.Cells("A1,B2:B3").FormulaR1C1 = "1+1") },
        };

        [TestCaseSource(nameof(PartialWrites))]
        [Issue("173")]
        public void Write_to_part_of_array_formula_throws_and_keeps_the_cells(string write, Action<IXLWorksheet> change)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 4;
            ws.Range("B2:C3").FormulaArrayA1 = "A1*2";
            Assert.AreEqual(8, ws.Cell("C3").Value);

            Assert.That(() => change(ws),
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("The operation changes only part of the array formula or data table in B2:C3. Change all cells of the range, or remove the formula first."),
                write);

            Assert.AreEqual(4, ws.Cell("A1").Value, write);
            Assert.AreEqual(0, ws.Cell("C3").Style.NumberFormat.NumberFormatId, write);

            // A change of the source cell calculates all cells.
            ws.Cell("A1").Value = 5;
            foreach (var cell in ws.Range("B2:C3").Cells())
            {
                Assert.AreEqual(10, cell.Value, write);
                Assert.AreEqual("B2:C3", cell.FormulaReference?.ToStringRelative(), write);
            }
        }

        private static readonly object[] FullWrites =
        {
            new object[] { "value", "", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").Value = 7) },
            new object[] { "set value", "", (Action<IXLWorksheet>)(ws => ws.Range("A2:D4").SetValue(7)) },
            new object[] { "A1 formula", "3+4", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaA1 = "3+4") },
            new object[] { "R1C1 formula", "3+4", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaR1C1 = "3+4") },
            new object[] { "value of ranges", "", (Action<IXLWorksheet>)(ws => ws.Ranges("B2:B3,C2:C3").Value = 7) },
            new object[] { "value of cells", "", (Action<IXLWorksheet>)(ws => ws.Cells("B2,B3,C2:C3").Value = 7) },
            new object[] { "A1 formula of cells", "3+4", (Action<IXLWorksheet>)(ws => ws.Cells("B2:C3").FormulaA1 = "3+4") },
            new object[] { "R1C1 formula of cells", "3+4", (Action<IXLWorksheet>)(ws => ws.Cells("B2:C3").FormulaR1C1 = "3+4") },
        };

        [TestCaseSource(nameof(FullWrites))]
        [Issue("173")]
        public void Write_to_all_cells_of_array_formula_removes_the_formula(string write, string expectedFormula, Action<IXLWorksheet> change)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5*2";

            change(ws);
            wb.RecalculateAllFormulas();

            foreach (var cell in ws.Range("B2:C3").Cells())
            {
                Assert.False(cell.HasArrayFormula, write);
                Assert.AreEqual(expectedFormula, cell.FormulaA1, write);
                Assert.AreEqual(7, cell.Value, write);
            }

            // The check is active again.
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            Assert.Throws<InvalidOperationException>(() => ws.Cell("B2").Value = 1);
        }

        [Test]
        [Issue("173")]
        public void Write_to_array_formula_in_one_cell_removes_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:B2").FormulaArrayA1 = "2+5";
            ws.Range("C2:C2").FormulaArrayA1 = "2+5";

            ws.Cell("B2").Value = 1;
            ws.Cell("C2").FormulaA1 = "1+1";

            Assert.False(ws.Cell("B2").HasFormula);
            Assert.False(ws.Cell("C2").HasArrayFormula);
            Assert.AreEqual(2, ws.Cell("C2").Value);
        }

        [Test]
        [Issue("173")]
        public void Write_to_cell_of_data_table_throws()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true));

            // Only the first cell of a data table has the formula.
            Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").Value = 1);
            Assert.Throws<InvalidOperationException>(() => ws.Range("B2:C2").Value = 1);
            ws.Range("B2:C3").Value = 1;

            Assert.False(ws.Cell("B2").HasFormula);
            Assert.AreEqual(1, ws.Cell("C3").Value);
        }

        private static readonly object[] FormulaRemovals =
        {
            new object[] { "empty A1 formula", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaA1 = "") },
            new object[] { "no A1 formula", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaA1 = null!) },
            new object[] { "equal sign", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaA1 = "=") },
            new object[] { "empty R1C1 formula", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaR1C1 = "") },
            new object[] { "no R1C1 formula", (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaR1C1 = null!) },
        };

        [TestCaseSource(nameof(FormulaRemovals))]
        [Issue("173")]
        public void Empty_formula_for_all_cells_removes_the_array_formula_and_keeps_the_values(string write, Action<IXLWorksheet> change)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            wb.RecalculateAllFormulas();

            change(ws);

            foreach (var cell in ws.Range("B2:C3").Cells())
            {
                Assert.False(cell.HasFormula, write);
                Assert.AreEqual(7, cell.Value, write);
            }
        }

        private static readonly object[] MergedWrites =
        {
            new object[] { "value of a range", 1, (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").Value = 1) },
            new object[] { "value of cells", 1, (Action<IXLWorksheet>)(ws => ws.Cells("B2:C3").Value = 1) },
            new object[] { "value of ranges", 1, (Action<IXLWorksheet>)(ws => ws.Ranges("B2:C2,B3:C3").Value = 1) },
            new object[] { "A1 formula", 1, (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaA1 = "2-1") },
            new object[] { "R1C1 formula", 1, (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").FormulaR1C1 = "2-1") },
            new object[] { "clear", Blank.Value, (Action<IXLWorksheet>)(ws => ws.Range("B2:C3").Clear(XLClearOptions.Contents)) },
        };

        [TestCaseSource(nameof(MergedWrites))]
        [Issue("173")]
        public void Write_removes_the_array_formula_from_merged_cells(string write, object expectedValue, Action<IXLWorksheet> change)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            ws.Range("B2:C2").Merge(false);

            change(ws);
            wb.RecalculateAllFormulas();

            foreach (var cell in ws.Range("B2:C3").Cells())
                Assert.False(cell.HasArrayFormula, write);

            Assert.AreEqual(expectedValue, ws.Cell("B2").Value, write);
            Assert.AreEqual(expectedValue, ws.Cell("C3").Value, write);
        }

        [Test]
        [Issue("173")]
        public void Write_to_a_range_removes_an_array_formula_that_has_only_skipped_merged_cells([Values] bool clear)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("C2:C3").FormulaArrayA1 = "2+5";
            ws.Range("B2:C2").Merge(false);
            ws.Range("B3:C3").Merge(false);

            // A write to one skipped cell changes nothing.
            ws.Cell("C2").Value = 1;
            Assert.True(ws.Cell("C2").HasArrayFormula);

            if (clear)
                ws.Range("B2:C3").Clear(XLClearOptions.Contents);
            else
                ws.Range("B2:C3").Value = 1;

            Assert.False(ws.Range("B2:C3").Cells().Any(cell => cell.HasFormula));
        }

        [TestCase("1+", false)]
        [TestCase("1+", true)]
        [Issue("173")]
        public void Formula_that_the_parser_cannot_read_keeps_the_array_formula(string formula, bool dynamic)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:B2").FormulaArrayA1 = "2+5";
            ws.Range("C2:C3").FormulaArrayA1 = "2+5";
            Assert.AreEqual(7, ws.Cell("C3").Value);

            if (dynamic)
                Assert.Catch(() => ws.Cell("B2").SetDynamicFormulaA1(formula));
            else
                Assert.Catch(() => ws.Range("B2:C3").FormulaA1 = formula);

            foreach (var cell in ws.Cells("B2,C2:C3"))
                Assert.True(cell.HasArrayFormula);

            Assert.AreEqual(7, ws.Cell("B2").Value);
        }

        [TestCase("C3:C4")]
        [TestCase("B2:B2")]
        [Issue("173")]
        public void Array_formula_over_a_part_of_a_data_table_throws(string range)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true));

            Assert.Throws<InvalidOperationException>(() => ws.Range(range).FormulaArrayA1 = "2+5");
            Assert.AreEqual(1, ws.Internals.CellsCollection.FormulaSlice.GetDataTables().Count);

            ws.Range("B2:C4").FormulaArrayA1 = "2+5";
            Assert.IsEmpty(ws.Internals.CellsCollection.FormulaSlice.GetDataTables());
            Assert.AreEqual(7, ws.Cell("C3").Value);
        }

        [Test]
        [Issue("173")]
        public void Table_writes_replace_an_array_formula()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var table = ws.Cell("A2").InsertTable(new[] { new { a = 1, b = 2 }, new { a = 3, b = 4 } }, "Data");
            table.ShowTotalsRow = true;
            table.Field("a").TotalsRowFormulaR1C1 = "1+2";
            table.Field("b").TotalsRowFormulaA1 = "2+2";
            ws.SetArrayFormula(XLCellFormula.Array("7", Area.Parse("A2:B2"), false));
            ws.SetArrayFormula(XLCellFormula.Array("7", Area.Parse("A5:B5"), false));

            table.Field(0).Name = "x";
            table.Field("x").TotalsRowFormulaR1C1 = "3+4";

            Assert.False(ws.Cells("A2:B5").Any<IXLCell>(cell => cell.HasArrayFormula));
            Assert.AreEqual("x", ws.Cell("A2").Value);
            Assert.AreEqual("3+4", ws.Cell("A5").FormulaA1);
        }

        [Test]
        [Issue("173")]
        public void Copy_of_a_row_or_a_column_over_a_part_of_an_array_formula_throws([Values] bool row, [Values] bool dataTable)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            SetRangeFormula(ws, "B2:C3", dataTable);
            ws.Cells("B10:C10").Value = 5;
            ws.Cells("J2:J3").Value = 5;

            Assert.Throws<InvalidOperationException>(() => CopyLine(ws, row));

            Assert.True(HasRangeFormula(ws, dataTable));
            Assert.AreNotEqual(5, ws.Cell("B2").CachedValue);
        }

        [Test]
        [Issue("173")]
        public void Copy_of_a_row_or_a_column_over_a_full_array_formula_removes_it([Values] bool row, [Values] bool dataTable)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            SetRangeFormula(ws, row ? "B2:C2" : "B2:B3", dataTable);
            ws.Cells("B10:C10").Value = 5;
            ws.Cells("J2:J3").Value = 5;

            CopyLine(ws, row);

            Assert.False(HasRangeFormula(ws, dataTable));
            Assert.AreEqual(5, ws.Cell("B2").Value);
            Assert.AreEqual(5, ws.Cell(row ? "C2" : "B3").Value);

            // The operation ended, so a write to one cell has the check again.
            SetRangeFormula(ws, "E5:F6", dataTable);
            Assert.Throws<InvalidOperationException>(() => ws.Cell("E5").Value = 1);
        }

        private static void CopyLine(XLWorksheet ws, bool row)
        {
            if (row)
                ws.Cell("A2").CopyFrom(ws.Row(10));
            else
                ws.Cell("B1").CopyFrom(ws.Column("J"));
        }

        private static void SetRangeFormula(XLWorksheet ws, string range, bool dataTable)
        {
            if (dataTable)
                ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse(range), new Point(1, 1), false, true));
            else
                ws.Range(range).FormulaArrayA1 = "2+5";
        }

        private static bool HasRangeFormula(XLWorksheet ws, bool dataTable)
        {
            return dataTable
                ? ws.Internals.CellsCollection.FormulaSlice.GetDataTables().Count > 0
                : ws.Cells("B2:C3").Any<IXLCell>(cell => cell.HasArrayFormula);
        }

        private static readonly Action<IXLRange>[] RangeChanges =
        [
            range => range.Value = 7,
            range => range.SetValue(7),
            range => range.FormulaA1 = "1+1",
            range => range.FormulaR1C1 = "1+1",
            range => range.Clear(),
            range => range.Clear(XLClearOptions.Contents),
            range => range.Delete(XLShiftDeletedCells.ShiftCellsUp)
        ];

        [Test]
        [Issue("173")]
        public void Change_of_a_range_with_corners_in_a_different_order_checks_all_its_cells(
            [Range(0, 6)] int change, [Values("B1:A3", "A3:B1", "B3:A1")] string address)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:C3").FormulaArrayA1 = "2+5";

            Assert.Throws<InvalidOperationException>(() => RangeChanges[change](ws.Range(address)));
            Assert.True(ws.Cells("A1:C3").All<IXLCell>(cell => cell.HasArrayFormula));
        }

        [TestCase("B1:A3")]
        [TestCase("A3:B1")]
        [TestCase("B3:A1")]
        [Issue("173")]
        public void Change_of_a_range_with_corners_in_a_different_order_removes_the_array_formula(string address)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:B3").FormulaArrayA1 = "2+5";

            ws.Range(address).FormulaA1 = "1+1";

            foreach (var cell in ws.Cells("A1:B3"))
            {
                Assert.False(cell.HasArrayFormula);
                Assert.AreEqual("1+1", cell.FormulaA1);
                Assert.AreEqual("A1:B3", cell.FormulaReference.ToString());
            }
        }

        [Test]
        [Issue("173")]
        public void Array_formula_ignores_merged_ranges_and_tables_that_an_insert_moved_out_of_the_sheet([Values] bool isTable)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            if (isTable)
                ws.Range("A1048575:B1048576").CreateTable("T");
            else
                ws.Range("A2:B1048576").Merge();

            ws.Row(1).InsertRowsAbove(5);
            ws.Range("D2:E3").FormulaArrayA1 = "1+1";

            Assert.AreEqual(2, ws.Cell("E3").Value);

            ws.Range("D2:E3").CopyTo(ws.Cell("G2"));
            Assert.AreEqual(2, ws.Cell("H3").Value);
            ws.Cell("J2").InsertTable(new[] { new { Value = 1 } }, "Inserted");
            Assert.AreEqual("J2:J3", ws.Table("Inserted").RangeAddress.ToString());
        }

        [TestCase("B1:A3")]
        [TestCase("A3:B1")]
        [TestCase("B3:A1")]
        [Issue("173")]
        public void Array_formula_for_a_range_with_corners_in_a_different_order_checks_all_its_cells(string address)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();

            ws.Range("B2:C2").Merge();
            Assert.Throws<InvalidOperationException>(() => ws.Range(address).FormulaArrayA1 = "2+5");
            ws.Range("B2:C2").Unmerge();

            var table = ws.Range("B2:C4").CreateTable();
            Assert.Throws<InvalidOperationException>(() => ws.Range(address).FormulaArrayA1 = "2+5");
            ws.Tables.Remove(table.Name);

            SetRangeFormula(ws, "B2:C2", dataTable: false);
            Assert.Throws<InvalidOperationException>(() => ws.Range(address).FormulaArrayA1 = "2+5");

            ws.Range("B2:C2").Clear();
            SetRangeFormula(ws, "A1:B1", dataTable: false);
            ws.Range(address).FormulaArrayA1 = "2+5";
            Assert.AreEqual("A1:B3", ws.Cell("B2").FormulaReference.ToString());
        }

        [Test]
        [Issue("173")]
        public void Array_formula_that_the_parser_cannot_read_does_not_change_the_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C2").FormulaArrayA1 = "2+5";
            ws.Cell("B3").FormulaA1 = "1+1";
            Assert.AreEqual(7, ws.Cell("C2").Value);

            Assert.Catch(() => ws.Range("B2:C3").FormulaArrayA1 = "1+");

            Assert.AreEqual("B2:C2", ws.Cell("B2").FormulaReference.ToString());
            Assert.AreEqual("1+1", ws.Cell("B3").FormulaA1);
            Assert.False(ws.Cell("C3").HasFormula);
            Assert.AreEqual(7, ws.Cell("C2").Value);
        }

        private static readonly object[] Shifts =
        {
            new object[] { "delete of a row", "E5+1", "B4:C7", (Action<IXLWorksheet>)(ws => ws.Row(1).Delete()) },
            new object[] { "delete of cells", "E5+1", "B4:C7", (Action<IXLWorksheet>)(ws => ws.Range("A1:F1").Delete(XLShiftDeletedCells.ShiftCellsUp)) },
            new object[] { "delete of a column", "F1+1", "A5:B8", (Action<IXLWorksheet>)(ws => ws.Column(1).Delete()) },
            new object[] { "insert of cells above", "E5+1", "B6:C9", (Action<IXLWorksheet>)(ws => ws.Range("A1:F1").InsertRowsAbove(1)) },
            new object[] { "insert of cells before", "F1+1", "C5:D8", (Action<IXLWorksheet>)(ws => ws.Range("A1:A9").InsertColumnsBefore(1)) },
        };

        [TestCaseSource(nameof(Shifts))]
        [Issue("173")]
        public void Shift_of_other_formula_keeps_the_data_table(string shift, string formula, string expectedRange, Action<IXLWorksheet> change)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse("B5:C8"), new Point(1, 10), false, true));
            ws.Cell("E6").FormulaA1 = formula;

            change(ws);

            var range = Area.Parse(expectedRange);
            Assert.AreEqual(range, ws.Internals.CellsCollection.FormulaSlice.GetDataTables().Single().Range, shift);
            Assert.Throws<InvalidOperationException>(() => ws.Cell(range.BottomRow, range.RightColumn).Value = 1, shift);
        }

        [Test]
        [Issue("173")]
        public void Field_names_replace_an_array_formula_in_the_header_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("E1").InsertData(new[] { 1, 2, 3 });
            ws.Range("A1:C2").FormulaArrayA1 = "TRANSPOSE(E1:E3)";
            wb.RecalculateAllFormulas();

            var names = ws.Range("A1:C5").AsTable().Fields.Select(field => field.Name).ToList();
            wb.RecalculateAllFormulas();

            Assert.AreEqual(new[] { "1", "2", "3" }, names);
            Assert.AreEqual("2", ws.Cell("B1").Value);
            Assert.AreEqual(2, ws.Cell("B2").Value);
            Assert.False(ws.Range("A1:C2").Cells().Any(cell => cell.HasFormula));
        }

        [Test]
        [Issue("173")]
        public void Load_and_save_accept_array_formulas_in_the_header_and_the_totals_row_of_a_table()
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = (XLWorksheet)wb.AddWorksheet();
                ws.Cell("A1").InsertTable(new[] { new { a = 1, b = 2, c = 3 } }, "Data").SetShowTotalsRow(true);
                ws.Table("Data").Field("a").TotalsRowLabel = "Total";
                ws.Table("Data").Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
                ws.Table("Data").Field("c").TotalsRowFormulaA1 = "1+2";
                ws.SetArrayFormula(XLCellFormula.Array("{\"a\",\"b\",\"c\"}", Area.Parse("A1:C1"), false));
                ws.SetArrayFormula(XLCellFormula.Array("7", Area.Parse("A3:C3"), false));
                wb.SaveAs(original);
            }

            // The header cells have numbers, so the table writes the names of the fields.
            using (var package = SpreadsheetDocument.Open(original, true))
            {
                var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var headerCells = worksheet.Descendants<Row>().First().Elements<Cell>().ToList();

                // The save writes the names of the fields and not the formula. A different program can write the formula.
                Assert.IsNull(headerCells[0].CellFormula);
                headerCells[0].CellFormula = new CellFormula("{\"a\",\"b\",\"c\"}") { FormulaType = CellFormulaValues.Array, Reference = "A1:C1" };
                for (var i = 0; i < headerCells.Count; ++i)
                {
                    headerCells[i].DataType = null;
                    headerCells[i].CellValue = new CellValue(i + 1);
                }

                worksheet.Save();

                // The save writes the formula of each totals cell. A different program can write a label or a function.
                var tablePart = package.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single();
                var columns = tablePart.Table!.Descendants<TableColumn>().ToList();
                foreach (var column in columns.Take(2))
                {
                    column.TotalsRowFunction = null;
                    column.TotalsRowFormula = null;
                }

                columns[0].TotalsRowLabel = "Total";
                columns[1].TotalsRowFunction = TotalsRowFunctionValues.Sum;
                tablePart.Table.Save();
            }

            using var loaded = new XLWorkbook(original);
            using var saved = new MemoryStream();
            Assert.DoesNotThrow(() => loaded.SaveAs(saved));

            var sheet = loaded.Worksheet(1);
            Assert.False(sheet.Cells("A1:C3").Any(cell => cell.HasArrayFormula));
            Assert.AreEqual("1", sheet.Cell("A1").Value);
            Assert.AreEqual("Total", sheet.Cell("A3").Value);
            // The names of the fields are the texts of the header cells.
            Assert.AreEqual("SUBTOTAL(109,[2])", sheet.Cell("B3").FormulaA1);
            // The save wrote the formula of the cell to the table part.
            Assert.AreEqual("7", sheet.Cell("C3").FormulaA1);
        }

        [TestCase("B2")]
        [TestCase("C3")]
        [Issue("173")]
        public void Inserted_data_removes_the_data_table_from_all_its_cells(string address)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.SetDataTable(XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true));

            ws.Cell(address).InsertData(new[] { 5 });

            Assert.False(ws.Cell("B2").HasFormula);
            Assert.AreEqual(5, ws.Cell(address).Value);
            Assert.IsEmpty(ws.Internals.CellsCollection.FormulaSlice.GetDataTables());
            Assert.DoesNotThrow(() => ws.Cell("C2").Value = 1);
        }

        [TestCase("B2:B3", XLClearOptions.All)]
        [TestCase("B2:B3", XLClearOptions.Contents)]
        [TestCase("A1:B2", XLClearOptions.All)]
        [TestCase("C:C", XLClearOptions.Contents)]
        [Issue("115")]
        public void Clear_of_part_of_array_formula_throws_and_keeps_the_cells(string clearedRange, XLClearOptions clearOptions)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            ws.Cell("A1").Value = 4;

            Assert.That(() => ws.Range(clearedRange).Clear(clearOptions),
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("The operation changes only part of the array formula or data table in B2:C3. Change all cells of the range, or remove the formula first."));

            Assert.AreEqual(4, ws.Cell("A1").Value);
            foreach (var cell in ws.Range("B2:C3").Cells())
            {
                Assert.True(cell.HasArrayFormula);
                Assert.AreEqual("B2:C3", cell.FormulaReference?.ToStringRelative());
            }
        }

        [Test]
        [Issue("115")]
        public void Clear_of_one_cell_of_array_formula_throws_and_keeps_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").Clear());

            Assert.True(ws.Cell("C3").HasArrayFormula);
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [TestCase("B2:C3")]
        [TestCase("A1:D4")]
        [Issue("115")]
        public void Clear_of_all_cells_of_array_formula_removes_the_formula(string clearedRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            ws.Range(clearedRange).Clear(XLClearOptions.Contents);

            Assert.That(ws.Range("B2:C3").Cells(), Has.None.Matches<IXLCell>(cell => cell.HasFormula));
        }

        [Test]
        [Issue("115")]
        public void Clear_of_cell_with_array_formula_in_one_cell_removes_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B2").AsRange().FormulaArrayA1 = "2+5";

            ws.Cell("B2").Clear();

            Assert.False(ws.Cell("B2").HasFormula);
        }

        [Test]
        [Issue("115")]
        public void Clear_of_formats_of_part_of_array_formula_keeps_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            ws.Range("B2:C3").Style.Font.Bold = true;

            ws.Range("B2:B3").Clear(XLClearOptions.AllFormats);
            ws.Cell("C3").Clear(XLClearOptions.AllFormats);

            Assert.False(ws.Cell("B2").Style.Font.Bold);
            Assert.False(ws.Cell("C3").Style.Font.Bold);
            Assert.True(ws.Cell("C2").Style.Font.Bold);
            Assert.True(ws.Cell("B2").HasArrayFormula);
            Assert.AreEqual("B2:C3", ws.Cell("B2").FormulaReference?.ToStringRelative());
        }

        private static readonly object[] PartialCollectionClears =
        {
            new object[] { "cells", (Action<IXLWorksheet>)(ws => ws.Cells("A1,C3").Clear()) },
            new object[] { "ranges", (Action<IXLWorksheet>)(ws => ws.Ranges("A1,B2:B3").Clear()) },
            new object[] { "rows", (Action<IXLWorksheet>)(ws => ws.Rows("1,3").Clear()) },
            new object[] { "columns", (Action<IXLWorksheet>)(ws => ws.Columns("A,C").Clear()) },
            new object[] { "range rows", (Action<IXLWorksheet>)(ws => ws.Range("A1:D4").Rows(1, 2).Clear()) },
            new object[] { "range columns", (Action<IXLWorksheet>)(ws => ws.Range("A1:D4").Columns(1, 2).Clear()) },
            new object[] { "table rows", (Action<IXLWorksheet>)(ws => ws.Table("Data").DataRange.Rows(1, 1).Clear()) },
            new object[] { "tables", (Action<IXLWorksheet>)(ws => ws.Tables.Clear()) },
        };

        [TestCaseSource(nameof(PartialCollectionClears))]
        [Issue("115")]
        public void Clear_of_collection_checks_all_parts_before_the_first_clear(string collection, Action<IXLWorksheet> clear)
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.Cell("A1").Value = "Header";
            ws.Cell("B1").Value = "Result";
            ws.Range("A2:A3").Value = 4;
            ws.Range("A1:B3").CreateTable("Data");

            // The public methods do not allow a table over an array formula. A file from another producer can have it.
            var arrayRange = Area.Parse("B2:C3");
            ws.Internals.CellsCollection.FormulaSlice.SetArray(arrayRange, XLCellFormula.Array("2+5", arrayRange, false));

            Assert.Throws<InvalidOperationException>(() => clear(ws), collection);

            Assert.AreEqual("Header", ws.Cell("A1").Value, collection);
            Assert.AreEqual(4, ws.Cell("A2").Value, collection);
            Assert.True(ws.Cell("C3").HasArrayFormula, collection);
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative(), collection);
        }

        private static readonly object[] CollectionClearsOutsideArrayFormula =
        {
            new object[] { "range rows", (Action<IXLWorksheet>)(ws => ws.Range("A2:A3").Rows(1, 2).Clear()) },
            new object[] { "range columns", (Action<IXLWorksheet>)(ws => ws.Range("A2:A3").Columns(1, 1).Clear()) },
            new object[] { "table rows", (Action<IXLWorksheet>)(ws => ws.Table("Data").DataRange.Rows(1, 2).Clear()) },
            new object[] { "tables", (Action<IXLWorksheet>)(ws => ws.Tables.Clear()) },
        };

        [TestCaseSource(nameof(CollectionClearsOutsideArrayFormula))]
        [Issue("115")]
        public void Clear_of_collection_outside_array_formula_clears_the_cells(string collection, Action<IXLWorksheet> clear)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Header";
            ws.Range("A2:A3").Value = 4;
            ws.Range("A1:A3").CreateTable("Data");
            ws.Range("C2:D3").FormulaArrayA1 = "2+5";

            clear(ws);

            Assert.AreEqual(Blank.Value, ws.Cell("A2").Value, collection);
            Assert.AreEqual(Blank.Value, ws.Cell("A3").Value, collection);
            Assert.AreEqual("C2:D3", ws.Cell("D3").FormulaReference?.ToStringRelative(), collection);
        }

        [Test]
        [Issue("115")]
        public void Clear_of_merged_cell_in_collection_checks_the_merged_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:B1").FormulaArrayA1 = "2+5";

            // Merge does not allow an array formula in merged cells. A file from another producer can have it.
            ws.Range("A1:A2").Merge(false);

            // The clear of A2 clears the merged range A1:A2. A1 is a cell of the array formula.
            Assert.Throws<InvalidOperationException>(() => ws.Cells("A2").Clear());

            Assert.AreEqual("A1:B1", ws.Cell("A1").FormulaReference?.ToStringRelative());
            Assert.AreEqual("A1:B1", ws.Cell("B1").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("115")]
        public void Clear_of_collection_with_all_cells_of_array_formula_removes_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            ws.Cells("B2:C3").Clear(XLClearOptions.Contents);

            Assert.That(ws.Range("B2:C3").Cells(), Has.None.Matches<IXLCell>(cell => cell.HasFormula));
        }

        [Test]
        [Issue("115")]
        public void Clear_of_ranges_that_together_contain_the_array_formula_removes_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            ws.Ranges("B2:C2,B2:B3,C3").Clear(XLClearOptions.Contents);

            Assert.That(ws.Range("B2:C3").Cells(), Has.None.Matches<IXLCell>(cell => cell.HasFormula));
        }

        [Test]
        [Issue("115")]
        public void Clear_of_part_of_data_table_throws()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            // The data table has its formula only in the first cell, so the clear starts in another cell.
            Assert.Throws<InvalidOperationException>(() => ws.Range("C3:D4").Clear());
            Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").Clear());

            Assert.AreSame(formula, ws.Internals.CellsCollection.FormulaSlice.Get(new Point(2, 2)));
        }

        [Test]
        [Issue("115")]
        public void Clear_of_part_of_data_table_after_insert_throws()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            ws.Row(1).InsertRowsAbove(2);

            Assert.AreEqual("B4:C5", formula.Range.ToString());
            Assert.Throws<InvalidOperationException>(() => ws.Cell("C5").Clear());
            Assert.DoesNotThrow(() => ws.Cell("C3").Clear());
        }

        [Test]
        [Issue("115")]
        public void Clear_after_removal_of_data_table_does_not_throw()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.Cell("C3").Value = 5;
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            ws.Range("B2:C3").Clear();
            ws.Cell("C3").Value = 6;

            Assert.DoesNotThrow(() => ws.Cell("C3").Clear());
            Assert.IsEmpty(ws.Internals.CellsCollection.FormulaSlice.GetDataTables());
        }

        [TestCase("B2:C3")]
        [TestCase("B2:C4")]
        [TestCase("A1:D7")]
        public void SettingValueToContainingRangeClearsArrayFormula(string containingRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var arrayFormulaRange = ws.Range("B2:C3");
            arrayFormulaRange.FormulaArrayA1 = "5";

            ws.Range(containingRange).Value = Blank.Value;

            foreach (var cell in arrayFormulaRange.Cells())
            {
                Assert.AreEqual(Blank.Value, cell.Value);
                Assert.False(cell.HasArrayFormula);
                Assert.IsEmpty(cell.FormulaA1);
                Assert.Null(cell.FormulaReference);
            }
        }

        [TestCase("B2:D3")]
        [TestCase("A1:E4")]
        public void SettingFormulaToContainingRangeClearsOriginalArrayFormula(string overlapRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:D3").FormulaArrayA1 = "1";

            Assert.DoesNotThrow(() => ws.Range(overlapRange).FormulaArrayA1 = "2");
        }

        [TestCase("B2:B2")]
        [TestCase("B2:B3")]
        [TestCase("A1:C3")]
        [TestCase("D2:F3")]
        [TestCase("C:C")]
        [TestCase("2:2")]
        public void ArrayFormulaCantPartiallyOverlapWithAnotherArrayFormula(string partialOverlapRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:D3").FormulaArrayA1 = "1";

            Assert.That(() => ws.Range(partialOverlapRange).FormulaArrayA1 = "2",
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("Can't create array function that partially covers another array function."));
        }

        [TestCase("A1:B2")]
        [TestCase("A2")]
        public void ArrayFormulaCantOverlapWithMergedRange(string partialOverlapRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A2").Merge();

            Assert.That(() => ws.Range(partialOverlapRange).FormulaArrayA1 = "1",
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("Can't create array function over a merged range."));
        }

        [TestCase("A1:B2")]
        [TestCase("A1:C1")]
        public void ArrayFormulaCantOverlapWithTable(string formulaRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("A2").Value = 5;
            ws.Range("A1:A2").CreateTable();

            Assert.That(() => ws.Range(formulaRange).FormulaArrayA1 = "1",
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("Can't create array function over a table."));
        }

        [TestCase("A1:B3")]
        [TestCase("B1:C4")]
        [Issue("118")]
        public void Table_cannot_be_created_over_array_formula_with_more_than_one_cell(string tableRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            Assert.That(() => ws.Range(tableRange).CreateTable(),
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("The table range has cells of the array formula or data table in B2:C3. A table cannot contain an array formula or a data table with more than one cell."));

            Assert.IsEmpty(ws.Tables);
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Table_can_be_created_over_array_formula_in_one_cell()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("A2").AsRange().FormulaArrayA1 = "2+5";

            var table = ws.Range("A1:A2").CreateTable();

            Assert.AreEqual("A1:A2", table.RangeAddress.ToStringRelative());
            Assert.True(ws.Cell("A2").HasArrayFormula);
        }

        [Test]
        [Issue("118")]
        public void Table_cannot_be_created_over_part_of_data_table()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            // The data table has its formula only in its first cell, B2. The table range does not contain B2.
            Assert.Throws<InvalidOperationException>(() => ws.Range("C3:D4").CreateTable());
            Assert.IsEmpty(ws.Tables);
        }

        [Test]
        [Issue("118")]
        public void Table_resize_over_array_formula_with_more_than_one_cell_throws()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Range("A2:A3").Value = 5;
            var table = ws.Range("A1:A3").CreateTable();
            ws.Range("C2:D3").FormulaArrayA1 = "2+5";

            Assert.Throws<InvalidOperationException>(() => table.Resize(ws.Range("A1:C3")));

            Assert.AreEqual("A1:A3", table.RangeAddress.ToStringRelative());
            Assert.AreEqual("C2:D3", ws.Cell("D3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Workbook_with_array_formula_in_table_is_loaded()
        {
            using var stream = new System.IO.MemoryStream();
            using (var wb = new XLWorkbook())
            {
                // Other producers can write a table with an array formula. The public methods do not allow it.
                var ws = (XLWorksheet)wb.AddWorksheet();
                ws.Cell("A1").Value = "Name";
                ws.Cell("B1").Value = "Value";
                ws.Range("A1:B3").CreateTable("Data");
                var arrayRange = Area.Parse("A2:B3");
                ws.Internals.CellsCollection.FormulaSlice.SetArray(arrayRange, XLCellFormula.Array("2+5", arrayRange, false));
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var loadedSheet = loaded.Worksheet(1);
            Assert.AreEqual("A1:B3", loadedSheet.Table("Data").RangeAddress.ToStringRelative());
            Assert.AreEqual("A2:B3", loadedSheet.Cell("B3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Insert_of_table_over_array_formula_with_more_than_one_cell_throws_and_keeps_the_sheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            var data = new[] { new { Name = "a", Value = 1, Other = 2 }, new { Name = "b", Value = 3, Other = 4 } };

            Assert.That(() => ws.Cell("A1").InsertTable(data),
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("The table range has cells of the array formula or data table in B2:C3. A table cannot contain an array formula or a data table with more than one cell."));

            Assert.IsEmpty(ws.Tables);
            Assert.True(ws.Cell("A1").Value.IsBlank);
            Assert.True(ws.Cell("A2").Value.IsBlank);
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Insert_of_table_next_to_array_formula_creates_the_table()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("C2:D3").FormulaArrayA1 = "2+5";
            var data = new[] { new { Name = "a", Value = 1 }, new { Name = "b", Value = 3 } };

            var table = ws.Cell("A1").InsertTable(data);

            Assert.AreEqual("A1:B3", table.RangeAddress.ToStringRelative());
            Assert.AreEqual("b", ws.Cell("A3").GetString());
            Assert.AreEqual("C2:D3", ws.Cell("D3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Insert_of_data_without_table_over_array_formula_does_not_check_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            var data = new[] { new { Name = "a", Value = 1 } };

            var table = ws.Cell("A1").InsertTable(data, createTable: false);

            Assert.AreEqual("A1:B2", table.RangeAddress.ToStringRelative());
            Assert.IsEmpty(ws.Tables);
        }

        [Test]
        [Issue("118")]
        public void Table_copy_to_sheet_with_array_formula_throws()
        {
            using var wb = new XLWorkbook();
            var source = wb.AddWorksheet("Source");
            source.Cell("A1").Value = "Name";
            source.Cell("B1").Value = "Value";
            var table = source.Range("A1:B3").CreateTable("Data");
            var target = wb.AddWorksheet("Target");
            target.Range("B2:C3").FormulaArrayA1 = "2+5";

            Assert.Throws<InvalidOperationException>(() => table.CopyTo(target));

            Assert.IsEmpty(target.Tables);
            Assert.True(target.Cell("A1").Value.IsBlank);
            Assert.AreEqual("B2:C3", target.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("118")]
        public void Array_formula_in_one_cell_of_table_can_be_created()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("A2").Value = 5;
            ws.Range("A1:A2").CreateTable();

            ws.Cell("A2").AsRange().FormulaArrayA1 = "2+5";

            Assert.True(ws.Cell("A2").HasArrayFormula);
            Assert.AreEqual("A2:A2", ws.Cell("A2").FormulaReference?.ToStringRelative());
        }

        [TestCase("B2:C2")]
        [TestCase("B2:C3")]
        [TestCase("A1:D4")]
        [Issue("119")]
        public void Merge_over_array_formula_throws_and_keeps_the_sheet(string mergeRange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            Assert.That(() => ws.Range(mergeRange).Merge(),
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("The merge range has cells of the array formula or data table in B2:C3. Merged cells cannot contain an array formula or a data table."));

            Assert.IsEmpty(ws.MergedRanges);
            Assert.AreEqual("B2:C3", ws.Cell("C2").FormulaReference?.ToStringRelative());
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("119")]
        public void Merge_over_array_formula_in_one_cell_throws()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").AsRange().FormulaArrayA1 = "2+5";

            Assert.Throws<InvalidOperationException>(() => ws.Range("A1:B1").Merge());

            Assert.IsEmpty(ws.MergedRanges);
            Assert.True(ws.Cell("A1").HasArrayFormula);
        }

        [Test]
        [Issue("119")]
        public void Merge_over_part_of_data_table_throws()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            // The data table has its formula only in its first cell, B2. The merge range does not contain B2.
            Assert.Throws<InvalidOperationException>(() => ws.Range("C3:D3").Merge());
            Assert.IsEmpty(ws.MergedRanges);
        }

        [Test]
        [Issue("119")]
        public void Merge_next_to_array_formula_merges_the_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";

            ws.Range("D2:E3").Merge();

            Assert.AreEqual("D2:E3", ws.MergedRanges.Single().RangeAddress.ToStringRelative());
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("119")]
        public void Workbook_with_array_formula_in_merged_range_is_loaded()
        {
            using var stream = new System.IO.MemoryStream();
            using (var wb = new XLWorkbook())
            {
                // Other producers can write a merged range over an array formula. Merge(false) does not check it.
                var ws = wb.AddWorksheet();
                ws.Range("B2:C3").FormulaArrayA1 = "2+5";
                ws.Range("B2:C2").Merge(false);
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var loadedSheet = loaded.Worksheet(1);
            Assert.AreEqual("B2:C2", loadedSheet.MergedRanges.Single().RangeAddress.ToStringRelative());
            Assert.AreEqual("B2:C3", loadedSheet.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("125")]
        public void Sheet_copy_keeps_array_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 3;
            ws.Range("B2:C3").FormulaArrayA1 = "A1*2";

            var copy = ws.CopyTo("Copy");

            Assert.True(copy.Cell("C3").HasArrayFormula);
            Assert.AreEqual("A1*2", copy.Cell("C3").FormulaA1);
            Assert.AreEqual("B2:C3", copy.Cell("C3").FormulaReference?.ToStringRelative());

            // The cells of the copy share one formula, and the source keeps its own formula.
            var copyFormula = ((XLCell)copy.Cell("B2")).Formula;
            Assert.AreSame(copyFormula, ((XLCell)copy.Cell("C3")).Formula);
            Assert.AreNotSame(((XLCell)ws.Cell("B2")).Formula, copyFormula);

            copy.Cell("A1").Value = 5;
            Assert.AreEqual(10, copy.Cell("C3").Value);
            Assert.AreEqual(6, ws.Cell("C3").Value);
        }

        [Test]
        [Issue("125")]
        public void Sheet_copy_keeps_data_table()
        {
            using var stream = new System.IO.MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = (XLWorksheet)wb.AddWorksheet("Source");
                var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
                ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

                var copy = (XLWorksheet)ws.CopyTo("Copy");

                var copyFormula = copy.Internals.CellsCollection.FormulaSlice.Get(new Point(2, 2));
                Assert.NotNull(copyFormula);
                Assert.AreNotSame(formula, copyFormula);
                Assert.AreEqual(FormulaType.DataTable, copyFormula!.Type);
                Assert.AreEqual(Area.Parse("B2:C3"), copyFormula.Range);
                Assert.AreSame(copyFormula, copy.Internals.CellsCollection.FormulaSlice.GetDataTables().Single());
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var loadedCopy = (XLWorksheet)loaded.Worksheet("Copy");
            var loadedFormula = loadedCopy.Internals.CellsCollection.FormulaSlice.GetDataTables().Single();
            Assert.AreEqual(Area.Parse("B2:C3"), loadedFormula.Range);
            Assert.True(loadedFormula.IsRowDataTable);
        }

        [Test]
        [Issue("125")]
        public void Sheet_copy_keeps_array_formula_in_merged_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Other producers can write a merged range over an array formula.
            ws.Range("B2:C3").FormulaArrayA1 = "2+5";
            ws.Range("B2:C2").Merge(false);

            var copy = ws.CopyTo("Copy");

            Assert.AreEqual("B2:C2", copy.MergedRanges.Single().RangeAddress.ToStringRelative());
            Assert.AreEqual("B2:C3", copy.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("125")]
        public void Range_copy_keeps_array_formula_and_moves_relative_references()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "$A$1+A1";

            ws.Range("B2:C3").CopyTo(ws.Cell("E5"));

            foreach (var cell in ws.Range("E5:F6").Cells())
            {
                Assert.True(cell.HasArrayFormula);
                Assert.AreEqual("$A$1+D4", cell.FormulaA1);
                Assert.AreEqual("E5:F6", cell.FormulaReference?.ToStringRelative());
            }

            Assert.AreEqual("$A$1+A1", ws.Cell("C3").FormulaA1);
            Assert.AreEqual("B2:C3", ws.Cell("C3").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("125")]
        public void Range_copy_to_other_workbook_keeps_array_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "A1+1";
            using var targetWb = new XLWorkbook();
            var target = targetWb.AddWorksheet();

            ws.Range("A1:C3").CopyTo(target.Cell("A1"));

            Assert.AreEqual("A1+1", target.Cell("C3").FormulaA1);
            Assert.AreEqual("B2:C3", target.Cell("C3").FormulaReference?.ToStringRelative());
            target.Cell("A1").Value = 4;
            Assert.AreEqual(5, target.Cell("C3").Value);
        }

        [Test]
        [Issue("125")]
        public void Range_copy_of_part_of_array_formula_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "1+1";
            ws.Cell("E5").Value = "Target";

            Assert.That(() => ws.Range("B2:B3").CopyTo(ws.Cell("E5")),
                Throws.InvalidOperationException.With.Message.EqualTo("The copy has only part of the array formula in B2:C3. Copy all cells of the range."));

            Assert.AreEqual("Target", ws.Cell("E5").Value);
            Assert.False(ws.Cell("E6").HasFormula);
        }

        [Test]
        [Issue("125")]
        public void Range_copy_of_data_table_copies_only_the_values()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet();
            ws.Cell("B2").Value = 7;
            ws.Cell("C3").Value = 8;
            var formula = XLCellFormula.DataTable1D(Area.Parse("B2:C3"), new Point(1, 1), false, true);
            ws.Internals.CellsCollection.FormulaSlice.Set(new Point(2, 2), formula);

            ws.Range("B2:C3").CopyTo(ws.Cell("E5"));

            Assert.False(ws.Cell("E5").HasFormula);
            Assert.AreEqual(7, ws.Cell("E5").Value);
            Assert.AreEqual(8, ws.Cell("F6").Value);
            Assert.AreSame(formula, ws.Internals.CellsCollection.FormulaSlice.GetDataTables().Single());
        }

        [Test]
        [Issue("125")]
        public void Cell_copy_of_array_formula_in_one_cell_keeps_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2").FormulaArrayA1 = "A1+1";

            ws.Cell("D4").CopyFrom(ws.Cell("B2"));

            Assert.True(ws.Cell("D4").HasArrayFormula);
            Assert.AreEqual("C3+1", ws.Cell("D4").FormulaA1);
            Assert.AreEqual("D4:D4", ws.Cell("D4").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("125")]
        public void Cell_copy_of_part_of_array_formula_throws()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "1+1";

            Assert.Throws<InvalidOperationException>(() => ws.Cell("E5").CopyFrom(ws.Cell("C3")));
            Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").CopyTo(ws.Cell("E5")));

            Assert.False(ws.Cell("E5").HasFormula);
        }

        [Test]
        [Issue("125")]
        public void Cell_copy_to_part_of_array_formula_throws()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "1+1";
            ws.Cell("A1").Value = 5;

            Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").CopyFrom(ws.Cell("A1")));
            Assert.True(ws.Cell("C3").HasArrayFormula);

            // A copy of only the format does not change the contents of the cell.
            ((XLCell)ws.Cell("C3")).CopyFrom(ws.Cell("A1"), XLCellCopyOptions.Styles);
            Assert.True(ws.Cell("C3").HasArrayFormula);
        }

        [Test]
        [Issue("125")]
        public void Row_copy_keeps_array_formula_in_the_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C2").FormulaArrayA1 = "A2*3";

            ws.Row(2).CopyTo(ws.Row(10));

            Assert.AreEqual("A10*3", ws.Cell("C10").FormulaA1);
            Assert.AreEqual("B10:C10", ws.Cell("C10").FormulaReference?.ToStringRelative());
        }

        [Test]
        [Issue("125")]
        public void Row_copy_of_part_of_array_formula_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "1+1";
            ws.Cell("A10").Value = "Target";

            Assert.Throws<InvalidOperationException>(() => ws.Row(2).CopyTo(ws.Row(10)));

            Assert.AreEqual("Target", ws.Cell("A10").Value);
        }

        [Test]
        [Issue("125")]
        public void Column_copy_of_part_of_array_formula_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C3").FormulaArrayA1 = "1+1";
            ws.Cell("J1").Value = "Target";

            Assert.Throws<InvalidOperationException>(() => ws.Column(2).CopyTo(ws.Column(10)));

            Assert.AreEqual("Target", ws.Cell("J1").Value);
        }

        [Test]
        [Issue("125")]
        public void Range_copy_of_array_formula_over_table_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("B1").Value = "Value";
            ws.Cell("A2").Value = "Target";
            ws.Range("A1:B3").CreateTable();
            ws.Range("E5:F6").FormulaArrayA1 = "1+1";

            var ex = Assert.Throws<InvalidOperationException>(() => ws.Range("E5:F6").CopyTo(ws.Cell("A2")));

            StringAssert.Contains("A2:B3", ex!.Message);
            Assert.AreEqual("Target", ws.Cell("A2").Value);
            Assert.False(ws.Cell("A2").HasArrayFormula);
        }

        [Test]
        [Issue("125")]
        public void Range_copy_of_array_formula_in_one_cell_to_table_keeps_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("B1").Value = "Value";
            ws.Range("A1:B3").CreateTable();
            ws.Range("E5").FormulaArrayA1 = "1+1";

            ws.Range("E5").CopyTo(ws.Cell("A2"));

            Assert.True(ws.Cell("A2").HasArrayFormula);
            Assert.AreEqual("A2:A2", ws.Cell("A2").FormulaReference.ToString());
        }

        [Test]
        [Issue("125")]
        public void Row_copy_of_array_formula_over_table_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A4").Value = "Name";
            ws.Cell("B4").Value = "Value";
            ws.Cell("A5").Value = "Target";
            ws.Range("A4:B6").CreateTable();
            ws.Range("A1:B1").FormulaArrayA1 = "1+1";

            Assert.Throws<InvalidOperationException>(() => ws.Row(1).CopyTo(ws.Row(5)));

            Assert.AreEqual("Target", ws.Cell("A5").Value);
        }

        [Test]
        [Issue("125")]
        public void Cell_copy_of_array_formula_to_merged_cell_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1").FormulaArrayA1 = "1+1";
            ws.Range("C3:D3").Merge();
            ws.Cell("C3").Value = "Target";

            var ex = Assert.Throws<InvalidOperationException>(() => ws.Cell("C3").CopyFrom(ws.Cell("A1")));

            StringAssert.Contains("C3", ex!.Message);
            Assert.AreEqual("Target", ws.Cell("C3").Value);
        }

        [Test]
        [Issue("125")]
        public void Range_copy_of_array_formula_after_last_column_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:B1").FormulaArrayA1 = "1+1";
            ws.Cell("XFD3").Value = "Target";

            Assert.Throws<InvalidOperationException>(() => ws.Range("A1:B1").CopyTo(ws.Cell("XFD3")));

            Assert.AreEqual("Target", ws.Cell("XFD3").Value);
            Assert.False(ws.Cell("XFD3").HasArrayFormula);
        }

        [Test]
        [Issue("125")]
        public void Sheet_copy_keeps_table_with_array_formula()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet("Source");
            ws.Cell("A1").Value = "Name";
            ws.Cell("B1").Value = "Value";
            ws.Range("A1:B3").CreateTable();

            // A loaded file can have an array formula in a table. The public setter does not allow it.
            ws.Internals.CellsCollection.FormulaSlice.SetArray(Area.Parse("A2:B3"), XLCellFormula.Array("1+1", Area.Parse("A2:B3"), false));

            var copy = ws.CopyTo("Copy");

            Assert.AreEqual(1, copy.Tables.Count());
            Assert.AreEqual("A1:B3", copy.Tables.Single().RangeAddress.ToString());
            Assert.AreEqual("Name", copy.Cell("A1").Value);
            Assert.True(copy.Cell("B3").HasArrayFormula);
            Assert.AreEqual("A2:B3", copy.Cell("B3").FormulaReference.ToString());
        }

        [Test]
        [Issue("125")]
        public void Table_copy_keeps_array_formula_in_the_table()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet("Source");
            ws.Cell("A1").Value = "Name";
            ws.Cell("B1").Value = "Value";
            var table = ws.Range("A1:B3").CreateTable();

            // A loaded file can have an array formula in a table. The public setter does not allow it.
            ws.Internals.CellsCollection.FormulaSlice.SetArray(Area.Parse("A2:B3"), XLCellFormula.Array("1+1", Area.Parse("A2:B3"), false));
            var target = wb.AddWorksheet("Target");

            table.CopyTo(target);

            Assert.AreEqual("A1:B3", target.Tables.Single().RangeAddress.ToString());
            Assert.True(target.Cell("B3").HasArrayFormula);
            Assert.AreEqual("A2:B3", target.Cell("B3").FormulaReference!.ToString());
        }

        [Test]
        public void SettingArrayFormulaInvalidatesCells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            Assert.False(ws.Cell("A1").NeedsRecalculation);
            Assert.False(ws.Cell("A2").NeedsRecalculation);

            ws.Range("A1:A2").FormulaArrayA1 = "ABS(-3)";

            Assert.True(ws.Cell("A1").NeedsRecalculation);
            Assert.True(ws.Cell("A2").NeedsRecalculation);
        }

        [Test]
        public void ReferencingItselfIsCircularError()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "A2";
            ws.Range("A2").FormulaArrayA1 = "A1";

            Assert.That(() => _ = ws.Cell("A2").Value,
                Throws.TypeOf<InvalidOperationException>()
                    .With.Message.EqualTo("Formula in a cell Sheet1!A1 is part of a cycle."));
        }
    }
}
