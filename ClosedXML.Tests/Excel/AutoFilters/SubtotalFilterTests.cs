using System;
using System.IO;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters
{
    /// <summary>
    /// <c>SUBTOTAL</c> ignores the rows that a filter hides. A change of a filter does not set a value of a cell, but it
    /// changes the result of the function.
    /// </summary>
    [TestFixture]
    public class SubtotalFilterTests
    {
        [Test]
        [Issue("212")]
        public void Filter_marks_only_subtotals_and_their_dependents()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            ws.Cell("C2").FormulaA1 = "C1*10";
            ws.Cell("C3").FormulaA1 = "SUM(A2:A4)";
            wb.RecalculateAllFormulas();

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);

            Assert.IsTrue(ws.Cell("C1").NeedsRecalculation);
            Assert.IsTrue(ws.Cell("C2").NeedsRecalculation);
            Assert.IsFalse(ws.Cell("C3").NeedsRecalculation);
            Assert.AreEqual(5, ws.Cell("C1").Value);
            Assert.AreEqual(50, ws.Cell("C2").Value);
        }

        private static readonly TestCaseData[] FilterChanges =
        [
            Change("new condition", ws => ws.AutoFilter.Column(1).EqualTo(3), 3),
            Change("no condition", ws => ws.AutoFilter.Column(1).Clear(), 6),
            Change("no filter", ws => ws.AutoFilter.Clear(), 6),
            Change("no filter of the range", ws => ws.Range("A1:A4").SetAutoFilter(false), 6),
            Change("sort", ws => ws.AutoFilter.Sort(1, XLSortOrder.Descending), 5),
            Change("reapply after a new value", ws =>
            {
                ws.Cell("A2").Value = 10;
                ws.AutoFilter.Reapply();
            }, 15),

            // The filter does not hide a row again, but the hidden row is not a row of the filter.
            Change("disabled filter", ws => ws.AutoFilter.IsEnabled = false, 6),
            Change("range without the hidden row", ws => ws.Range("A2:A4").SetAutoFilter(), 6),
            Change("removed condition without a reapply", ws => ws.AutoFilter.Column(1).Clear(false), 6)
        ];

        [TestCaseSource(nameof(FilterChanges))]
        [Issue("212")]
        public void Subtotal_has_the_result_after_a_change_of_the_filter(Action<IXLWorksheet> change, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);
            Assert.AreEqual(5, ws.Cell("C1").Value);

            change(ws);

            Assert.AreEqual(expected, ws.Cell("C1").Value);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(expected, ws.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void First_condition_makes_a_hidden_row_a_row_of_the_filter()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            ws.Row(4).Hide();
            var filter = ws.Range("A1:A4").SetAutoFilter();
            Assert.AreEqual(6, ws.Cell("C1").Value);

            filter.Column(1).GreaterThan(1, false);

            Assert.AreEqual(3, ws.Cell("C1").Value);
        }

        [TestCase("Total")]
        [TestCase("LET(x,A2:A4,SUBTOTAL(9,x))")]
        [TestCase("LAMBDA(x,SUBTOTAL(9,x))(A2:A4)")]
        [TestCase("IF(TRUE,LAMBDA(x,SUBTOTAL(9,x)),LAMBDA(x,1))(A2:A4)")]
        [TestCase("SUBTOTAL(9,INDIRECT(\"A2:A4\"))")]
        [Issue("212")]
        public void Filter_marks_a_formula_that_calls_the_function_indirectly(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            wb.DefinedNames.Add("Total", "SUBTOTAL(9,Data!$A$2:$A$4)");
            ws.Cell("C1").FormulaA1 = formula;
            Assert.AreEqual(6, ws.Cell("C1").Value);

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);

            Assert.AreEqual(5, ws.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void Filter_marks_a_formula_of_another_sheet_after_a_rename()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            var report = wb.AddWorksheet("Report");
            report.Cell("A1").FormulaA1 = "SUBTOTAL(9,Data!A2:A4)";
            report.Range("B1:B2").FormulaArrayA1 = "SUBTOTAL(9,Data!A2:A4)+1";
            report.Cell("C1").FormulaA1 = "A1+B2";
            Assert.AreEqual(13, report.Cell("C1").Value);
            report.Name = "Result";
            wb.RecalculateDirtyFormulas();

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);

            Assert.AreEqual(11, report.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void Filter_does_not_mark_a_replaced_formula()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            ws.Cell("C2").FormulaA1 = "C1+1";
            Assert.AreEqual(7, ws.Cell("C2").Value);
            ws.Cell("C1").Value = 1;
            Assert.AreEqual(2, ws.Cell("C2").Value);

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);

            Assert.IsFalse(ws.Cell("C2").NeedsRecalculation);
        }

        [Test]
        [Issue("212")]
        public void Filter_marks_only_subtotals_of_a_loaded_workbook()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = AddData(wb);
                ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
                ws.Cell("C2").FormulaA1 = "C1*10";
                ws.Cell("C3").FormulaA1 = "SUM(A2:A4)";
                ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);
                wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
            }

            using var loaded = new XLWorkbook(stream);
            var sheet = loaded.Worksheet("Data");

            // The load of the filter is not a change.
            Assert.IsFalse(sheet.Cell("C1").NeedsRecalculation);

            sheet.AutoFilter.Column(1).EqualTo(3);

            Assert.IsFalse(sheet.Cell("C3").NeedsRecalculation);
            Assert.AreEqual(3, sheet.Cell("C1").Value);
            Assert.AreEqual(30, sheet.Cell("C2").Value);
        }

        [Test]
        [Issue("212")]
        public void Filter_of_a_loaded_table_marks_subtotals()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = AddData(wb);
                ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
                ws.Range("A1:A4").CreateTable("T").AutoFilter.Column(1).GreaterThan(1);
                wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
            }

            using var loaded = new XLWorkbook(stream);
            var sheet = loaded.Worksheet("Data");
            Assert.IsFalse(sheet.Cell("C1").NeedsRecalculation);
            Assert.AreEqual(5, sheet.Cell("C1").Value);

            sheet.Table("T").AutoFilter.Column(1).EqualTo(3);

            Assert.AreEqual(3, sheet.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void Each_filter_of_a_sheet_marks_subtotals()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("A11").InsertData(new object[] { "Name", 10, 20, 30 });
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4,A12:A14)";
            Assert.AreEqual(66, ws.Cell("C1").Value);

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(1);
            Assert.AreEqual(65, ws.Cell("C1").Value);

            ws.Range("A11:A14").CreateTable("T").AutoFilter.Column(1).GreaterThan(10);
            Assert.AreEqual(55, ws.Cell("C1").Value);

            ws.AutoFilter.Clear();
            Assert.AreEqual(56, ws.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void Filter_without_a_condition_marks_subtotals_only_if_it_shows_rows()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(109,A2:A4)";
            ws.Row(4).Hide();
            Assert.AreEqual(3, ws.Cell("C1").Value);

            ws.Range("A1:A4").SetAutoFilter();
            Assert.IsFalse(ws.Cell("C1").NeedsRecalculation);

            // The method shows all rows of the range.
            ws.AutoFilter.Clear();
            Assert.AreEqual(6, ws.Cell("C1").Value);
        }

        private static readonly TestCaseData[] TableChanges =
        [
            Change("new condition", ws => ws.Table("T").AutoFilter.Column(1).EqualTo(3), 3),
            Change("no filter", ws => ws.Table("T").ShowAutoFilter = false, 6),
            Change("no header row", ws => ws.Table("T").ShowHeaderRow = false, 6),
            Change("no table", ws => ws.Tables.Remove("T"), 6),
            Change("table without the hidden row", ws =>
            {
                ws.Table("T").AutoFilter.Column(1).LessThan(3);
                Assert.AreEqual(3, ws.Cell("C1").Value);
                ws.Table("T").Resize("A1:A3");
            }, 6),
            Change("table that comes back", ws =>
            {
                var table = ws.Table("T");
                ws.Tables.Remove("T");
                Assert.AreEqual(6, ws.Cell("C1").Value);
                ws.Tables.Add(table);
            }, 5),
            Change("header row that comes back", ws =>
            {
                ws.Table("T").ShowHeaderRow = false;
                Assert.AreEqual(6, ws.Cell("C1").Value);
                ws.Table("T").ShowHeaderRow = true;
            }, 5)
        ];

        [TestCaseSource(nameof(TableChanges))]
        [Issue("212")]
        public void Subtotal_has_the_result_after_a_change_of_the_filter_of_a_table(Action<IXLWorksheet> change, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            ws.Cell("C1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            ws.Range("A1:A4").CreateTable("T").AutoFilter.Column(1).GreaterThan(1);
            Assert.AreEqual(5, ws.Cell("C1").Value);

            change(ws);

            Assert.AreEqual(expected, ws.Cell("C1").Value);
        }

        [Test]
        [Issue("212")]
        public void Totals_row_of_a_table_has_the_result_after_a_change_of_the_filter()
        {
            using var wb = new XLWorkbook();
            var ws = AddData(wb);
            var table = ws.Range("A1:A4").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            Assert.AreEqual(6, ws.Cell("A5").Value);

            table.AutoFilter.Column(1).GreaterThan(1);

            Assert.AreEqual(5, ws.Cell("A5").Value);
        }

        private static IXLWorksheet AddData(XLWorkbook wb)
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new object[] { "Name", 1, 2, 3 });
            return ws;
        }

        private static TestCaseData Change(string name, Action<IXLWorksheet> change, double expected)
        {
            return new TestCaseData(change, expected).SetArgDisplayNames(name);
        }
    }
}
