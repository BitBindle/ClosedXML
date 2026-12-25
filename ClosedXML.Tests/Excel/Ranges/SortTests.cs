using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;
using System;
using System.Threading;

namespace ClosedXML.Tests.Excel.Ranges
{
    [TestFixture]
    public class SortTests
    {
        [Test]
        public void Values_are_sorted_by_type_first()
        {
            // The values in asc order are number, text, logical, error, blanks.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var values = new XLCellValue[]
            {
                1,
                "",
                "#VALUE!",
                "1",
                "Text",
                "TRUE",
                true,
                XLError.IncompatibleValue,
                Blank.Value,
            };

            // Assign in reverse order
            for (var row = 1; row <= values.Length; ++row)
                ws.Cell(row, 1).Value = values[^row];

            ws.Range(1, 1, values.Length, 1).Sort("1 ASC");

            for (var row = 1; row <= values.Length; ++row)
            {
                var sortedValue = ws.Cell(row, 1).Value;
                Assert.AreEqual(values[row - 1], sortedValue);
            }
        }

        [TestCase(XLSortOrder.Ascending)]
        [TestCase(XLSortOrder.Descending)]
        public void Blanks_are_always_last(XLSortOrder sortOrder)
        {
            // When range contains blank, it is always last, no matter
            // if the sort order is ascending or descending
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var values = new XLCellValue[]
            {
                1,
                Blank.Value,
                2,
            };
            for (var row = 1; row <= values.Length; ++row)
                ws.Cell(row, 1).Value = values[row - 1];

            ws.Range(1, 1, values.Length, 1).Sort("1", sortOrder);

            Assert.AreEqual(Blank.Value, ws.Cell(3, 1).Value);
        }

        [Test]
        public void IgnoreBlanks_set_to_false_treats_blanks_as_empty_strings()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            ws.Cell("A1").Value = "Text";
            ws.Cell("A2").Value = Blank.Value;
            ws.Cell("A3").Value = string.Empty;

            ws.Range("A1:A3").Sort(1, ignoreBlanks: false);

            // Since blank is treated as empty string, it is not shuffled to the end.
            Assert.AreEqual(Blank.Value, ws.Cell("A1").Value);
            Assert.AreEqual(string.Empty, ws.Cell("A2").Value);
            Assert.AreEqual("Text", ws.Cell("A3").Value);
        }

        [TestCase(true, "a", "A")]
        [TestCase(false, "A", "a")]
        [SetCulture("en-US")]
        public void MatchCase_flag_determines_if_texts_are_compared_case_sensitive(bool matchCase, string expectedFirst, string expectedSecond)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // In US locale, lower-case is before upper case.
            ws.Cell("A1").Value = "A";
            ws.Cell("A2").Value = "a";

            ws.Range("A1:A2").Sort(1, matchCase: matchCase);

            Assert.AreEqual(expectedFirst, ws.Cell("A1").Value);
            Assert.AreEqual(expectedSecond, ws.Cell("A2").Value);
        }

        [Test]
        public void Sort_can_use_multiple_columns()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.FirstCell().InsertData(new object[]
            {
                new [] { 1, 2 },
                new [] { 2, 2 },
                new [] { 1, 1 },
            });

            ws.Range("A1:B4").Sort("2 ASC, 1 DESC");

            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual(1, ws.Cell("B1").Value);
            Assert.AreEqual(2, ws.Cell("A2").Value);
            Assert.AreEqual(2, ws.Cell("B2").Value);
            Assert.AreEqual(1, ws.Cell("A3").Value);
            Assert.AreEqual(2, ws.Cell("B3").Value);
        }

        [Test]
        public void Sort_columns_in_range_by_rows()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.FirstCell().InsertData(new object[]
            {
                new [] { 2, 2, 1 },
                new [] { 1, 2, 1 },
            });

            // Doesn't have parameters, so it is first rows ASC, second row ASC.
            ws.Range("A1:C2").SortLeftToRight();

            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual(1, ws.Cell("A2").Value);
            Assert.AreEqual(2, ws.Cell("B1").Value);
            Assert.AreEqual(1, ws.Cell("B2").Value);
            Assert.AreEqual(2, ws.Cell("C1").Value);
            Assert.AreEqual(2, ws.Cell("C2").Value);
        }

        [Test, Issue("188")]
        public void Sort_of_rows_calculates_the_formulas()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "3+0";
            ws.Cell("A2").FormulaA1 = "1+0";
            ws.Cell("A3").FormulaA1 = "2+0";

            ws.Range("A1:A3").Sort(1);

            CollectionAssert.AreEqual(new[] { 1, 2, 3 }, ws.Range("A1:A3").Cells().Select(cell => (int)cell.Value.GetNumber()));
        }

        [Test, Issue("188")]
        public void Sort_of_columns_calculates_the_formulas()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "3+0";
            ws.Cell("B1").FormulaA1 = "1+0";
            ws.Cell("C1").FormulaA1 = "2+0";

            ws.Range("A1:C1").SortLeftToRight();

            CollectionAssert.AreEqual(new[] { 1, 2, 3 }, ws.Range("A1:C1").Cells().Select(cell => (int)cell.Value.GetNumber()));
        }

        [Test, Issue("188")]
        public void Sort_uses_the_stored_values_if_the_calculation_fails()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 3;
            ws.Cell("A2").Value = 1;
            ws.Cell("A3").FormulaA1 = "A3+1";

            Assert.DoesNotThrow(() => ws.Range("A1:A3").Sort(1));

            Assert.AreEqual(1, ws.Cell("A1").CachedValue);
            Assert.AreEqual(3, ws.Cell("A2").CachedValue);
        }

        [Test, Issue("188")]
        public void Sort_calculates_the_formulas_when_a_formula_of_another_cell_fails()
        {
            using var wb = new XLWorkbook();
            var other = wb.AddWorksheet();
            other.Cell("A1").FormulaA1 = "A1+1";
            other.Cell("A2").FormulaA1 = "A1+1";
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "3+0";
            ws.Cell("A2").FormulaA1 = "1+0";
            ws.Cell("A3").FormulaA1 = "2+0";

            ws.Range("A1:A3").Sort(1);

            CollectionAssert.AreEqual(new[] { 1, 2, 3 }, ws.Range("A1:A3").Cells().Select(cell => (int)cell.CachedValue.GetNumber()));

            // The formula of a failed cell must not look calculated.
            Assert.IsTrue(other.Cell("A1").NeedsRecalculation);
            Assert.IsTrue(other.Cell("A2").NeedsRecalculation);
            Assert.Throws<InvalidOperationException>(() => _ = other.Cell("A1").Value);
        }

        [Test, Issue("188")]
        public void Cancellation_of_the_calculation_stops_the_sort()
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "TRIM(\"B\")";
            ws.Cell("A2").FormulaA1 = "TRIM(\"A\")";
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => ws.Range("A1:A2").Sort(1));
        }

        [TestCase(true)]
        [TestCase(false)]
        [Issue("188")]
        public void Cancellation_of_the_calculation_keeps_a_failed_formula_dirty(bool hasDynamicFormula)
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "A1+1";
            ws.Cell("A2").FormulaA1 = "A1+1";
            if (hasDynamicFormula)
                ws.Cell("D1").SetDynamicFormulaA1("SEQUENCE(2)");

            // The formula in a cycle fails before a function reads the token.
            ws.Cell("A3").FormulaA1 = "TRIM(\"A\")";
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => ws.Range("A1:A3").Sort(1));

            Assert.IsTrue(ws.Cell("A1").NeedsRecalculation);
            Assert.IsTrue(ws.Cell("A2").NeedsRecalculation);
        }

        // One formula has too many arguments and the other one has a wrong syntax.
        [TestCase("SIN(1,2)", "1,2")]
        [TestCase("SIN(1,2)", "1,3")]
        [TestCase("SIN(", "1,2")]
        [TestCase("SIN(", "1,3")]
        [Issue("188")]
        public void Sort_of_rows_moves_a_formula_that_the_parser_cannot_read(string formula, string columns)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 2;
            ws.Cell("A2").Value = 1;
            ws.Range("B1:B2").FormulaA1 = "1+0";
            ws.Cell("C1").FormulaA1 = "3+0";
            ws.Cell("C2").FormulaA1 = formula;

            ws.Range("A1:C2").Sort(columns);

            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual(formula, ws.Cell("C1").FormulaA1);
            Assert.AreEqual("3+0", ws.Cell("C2").FormulaA1);
            AssertCellCanChange(ws, "C1");
        }

        [TestCase("SIN(1,2)")]
        [TestCase("SIN(")]
        [Issue("188")]
        public void Sort_of_columns_moves_a_formula_that_the_parser_cannot_read(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 2;
            ws.Cell("B1").Value = 1;
            ws.Range("A2:B2").FormulaA1 = "1+0";
            ws.Cell("A3").FormulaA1 = "3+0";
            ws.Cell("B3").FormulaA1 = formula;

            ws.Range("A1:B3").SortLeftToRight();

            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual(formula, ws.Cell("A3").FormulaA1);
            Assert.AreEqual("3+0", ws.Cell("B3").FormulaA1);
            AssertCellCanChange(ws, "A3");
        }

        [TestCase("SIN(1,2)")]
        [TestCase("SIN(")]
        [Issue("188")]
        public void Transpose_moves_a_formula_that_the_parser_cannot_read(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "1+0";
            ws.Cell("B1").FormulaA1 = formula;
            wb.RecalculateAllFormulas(new List<IXLCell>());

            ws.Range("A1:B2").Transpose(XLTransposeOptions.MoveCells);

            Assert.AreEqual(formula, ws.Cell("A2").FormulaA1);
            Assert.IsFalse(ws.Cell("B1").HasFormula);
            AssertCellCanChange(ws, "A2");
        }

        [Test, Issue("188")]
        public void Sort_after_a_formula_that_the_parser_rejected_moves_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "2+0";
            ws.Cell("A2").FormulaA1 = "1+0";
            Assert.AreEqual(2, ws.Cell("A1").Value);
            Assert.Throws<ExpressionParseException>(() => ws.Cell("B2").FormulaA1 = "SIN(");

            ws.Range("A1:B2").Sort(1);

            Assert.AreEqual("SIN(", ws.Cell("B1").FormulaA1);
            AssertCellCanChange(ws, "B1");
            Assert.AreEqual(1, ws.Cell("A1").Value);
        }

        [Test, Issue("188")]
        public void Formula_that_the_parser_rejected_can_change()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "2+0";
            Assert.AreEqual(2, ws.Cell("A1").Value);
            Assert.Throws<ExpressionParseException>(() => ws.Cell("B2").FormulaA1 = "SIN(");

            AssertCellCanChange(ws, "B2");
        }

        [Issue("188")]
        [TestCase(true, false)]
        [TestCase(true, true)]
        [TestCase(false, false)]
        [TestCase(false, true)]
        public void Sort_that_must_move_an_array_formula_changes_no_cell(bool isRowSort, bool isKey)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("F1").Value = 3;
            ws.Cell("F2").Value = 1;
            var area = isKey ? "A1:A2" : "B1:B2";
            var other = isKey ? "B" : "A";
            ws.Cell(other + "1").Value = 3;
            ws.Cell(other + "2").Value = 1;
            if (isRowSort)
            {
                ws.Range(area).FormulaArrayA1 = "F1:F2*1";
                Assert.Throws<InvalidOperationException>(() => ws.Range("A1:B2").Sort(1));
                Assert.AreEqual(3, ws.Cell("A1").Value);
                Assert.AreEqual(3, ws.Cell("B1").Value);
                Assert.AreEqual(1, ws.Cell("A2").Value);
                Assert.AreEqual(1, ws.Cell("B2").Value);
            }
            else
            {
                ws.Cell("A3").Value = 3;
                ws.Cell("B3").Value = 1;
                ws.Range("A4:B4").FormulaArrayA1 = "A3:B3*1";
                var range = isKey ? "A4:B4" : "A3:B4";
                Assert.Throws<InvalidOperationException>(() => ws.Range(range).SortLeftToRight());
                Assert.AreEqual(3, ws.Cell("A3").Value);
                Assert.AreEqual(3, ws.Cell("A4").Value);
                Assert.AreEqual(1, ws.Cell("B4").Value);
            }
        }

        [Test, Issue("188")]
        public void Sort_that_does_not_move_an_array_formula_works()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "1+0";
            ws.Cell("A2").Value = 3;
            ws.Cell("A3").Value = 2;
            ws.Range("B1:B1").FormulaArrayA1 = "A2:A2*1";

            ws.Range("A1:B3").Sort(1);

            Assert.AreEqual(2, ws.Cell("A2").Value);
            Assert.AreEqual(2, ws.Cell("B1").Value);
        }

        private static void AssertCellCanChange(IXLWorksheet ws, string address)
        {
            ws.Cell(address).FormulaA1 = null;
            Assert.IsFalse(ws.Cell(address).HasFormula);

            ws.Cell(address).FormulaA1 = "4+1";
            Assert.AreEqual(5, ws.Cell(address).Value);
        }

        [Test, Issue("188")]
        public void Sort_of_columns_uses_all_rows_of_the_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 1 }, new[] { 1, 1 }, new[] { 2, 1 } });

            ws.Range("A1:B3").SortLeftToRight();

            Assert.AreEqual(1, ws.Cell("A3").Value);
            Assert.AreEqual(2, ws.Cell("B3").Value);
        }

        [Test, Issue("188")]
        public void Sort_of_columns_uses_no_rows_below_the_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 1, 1 }, new[] { 3, 2, 1 } });
            ws.Cell("A1").Style.Font.Bold = true;

            ws.Range("A1:C1").SortLeftToRight();

            Assert.IsTrue(ws.Cell("A1").Style.Font.Bold);
            Assert.IsFalse(ws.Cell("C1").Style.Font.Bold);
        }

        [Test]
        public void Sort_by_a_number_below_one_throws([Values(-1, 0)] int number)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A2").InsertData(new[] { new[] { 1, 2 }, new[] { 3, 1 }, new[] { 2, 3 } });
            var range = ws.Range("B3:B4");

            Assert.Throws<ArgumentException>(() => range.Sort(number));
            Assert.Throws<ArgumentException>(() => range.Sort(number.ToString()));

            Assert.AreEqual(1, ws.Cell("B3").Value);
        }

        [Test, Issue("188")]
        public void Sort_of_columns_uses_all_used_rows_of_full_columns()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 1 }, new[] { 1, 1 }, new[] { 2, 1 } });

            var range = ws.Range("A:B");
            range.SortLeftToRight();

            Assert.AreEqual(1, ws.Cell("A3").Value);
            Assert.AreEqual(2, ws.Cell("B3").Value);
            Assert.AreEqual(3, range.SortRows.Count());
        }

        [Test, Issue("188")]
        public void Sort_of_columns_uses_no_rows_below_the_last_used_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A4").InsertData(new[] { new[] { 1, 1 }, new[] { 2, 1 } });

            var range = ws.Range("A3:B1048576");
            range.SortLeftToRight();

            Assert.AreEqual(1, ws.Cell("A5").Value);
            Assert.AreEqual(3, range.SortRows.Count());
        }
    }
}
