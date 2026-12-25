using System;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters
{
    /// <summary>
    /// A filter reads the stored values of the cells. The result must not depend on an earlier read of a formula value.
    /// </summary>
    [TestFixture]
    [Issue("302")]
    public class FormulaFilterTests
    {
        private static readonly TestCaseData[] Conditions =
        [
            Condition("regular value", column => column.AddFilter(8), 2),
            Condition("several regular values", column => column.AddFilter(8, false).AddFilter(6), 2, 4),
            Condition("comparison", column => column.GreaterThan(7), 2),
            Condition("two comparisons", column => column.Between(6, 7), 3, 4),
            Condition("pattern", column => column.NotContains("8"), 2, 3, 4),
            Condition("top", column => column.Top(1), 2),
            Condition("bottom percent", column => column.Bottom(50, XLTopBottomType.Percent), 3, 4),
            Condition("above average", column => column.AboveAverage(), 2),
            Condition("below average", column => column.BelowAverage(), 4)
        ];

        private static TestCaseData Condition(string name, Action<IXLFilterColumn> addCondition, params int[] visibleRows)
        {
            return new TestCaseData(addCondition, visibleRows).SetArgDisplayNames(name);
        }

        [TestCaseSource(nameof(Conditions))]
        public void Condition_calculates_the_formulas_of_a_sheet_filter(Action<IXLFilterColumn> addCondition, int[] visibleRows)
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);

            addCondition(ws.Range("A1:A4").SetAutoFilter().Column(1));

            AssertVisibleRows(ws, visibleRows);
        }

        [TestCaseSource(nameof(Conditions))]
        public void Condition_calculates_the_formulas_of_a_table_filter(Action<IXLFilterColumn> addCondition, int[] visibleRows)
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);
            var table = ws.Range("A1:A4").CreateTable("T");

            // The filter does not have the totals row, so it must not calculate this row.
            table.ShowTotalsRow = true;
            ws.Cell("A5").FormulaA1 = "1+1";

            addCondition(table.AutoFilter.Column(1));

            AssertVisibleRows(ws, visibleRows);
        }

        [Test]
        public void Filter_does_not_calculate_for_the_totals_row_and_the_header_row()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);
            var table = ws.Range("A1:A4").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
            var range = ws.Range("C1:C3");
            ws.Cell("C1").FormulaA1 = "\"h\"";
            ws.Cell("C2").Value = 1;
            ws.Cell("C3").Value = 2;
            wb.RecalculateAllFormulas();
            ws.Cell("A5").InvalidateFormula();
            ws.Cell("C1").InvalidateFormula();

            table.AutoFilter.Column(1).GreaterThan(7);
            range.SetAutoFilter().Column(1).GreaterThan(1);

            Assert.IsTrue(ws.Cell("A5").NeedsRecalculation);
            Assert.IsTrue(ws.Cell("C1").NeedsRecalculation);
        }

        [Test]
        public void Date_group_matches_the_calculated_dates([Values] bool hasSecondValue)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "h";
            ws.Cell("A2").FormulaA1 = "DATE(2020,2,1)";
            ws.Cell("A3").FormulaA1 = "DATE(2020,3,15)";
            ws.Cell("A4").FormulaA1 = "DATE(2020,3,20)";
            ws.Range("A2:A3").Style.NumberFormat.Format = "yyyy-mm-dd";

            // The cell A4 has no date format, so its value is not a date.
            var column = ws.Range("A1:A4").SetAutoFilter().Column(1);
            if (hasSecondValue)
                column.AddDateGroupFilter(new DateTime(1999, 1, 1), XLDateTimeGrouping.Year, false);

            column.AddDateGroupFilter(new DateTime(2020, 3, 1), XLDateTimeGrouping.Month);

            AssertVisibleRows(ws, 3);
        }

        [TestCase(-1)]
        [TestCase(60)]
        [TestCase(60.5)]
        [TestCase(2958466)]
        public void Date_group_does_not_match_a_number_that_is_not_a_date(double number)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new object[] { "h", number, new DateTime(1900, 3, 1), Blank.Value });
            ws.Cell("A2").Style.NumberFormat.Format = "yyyy-mm-dd";

            ws.Range("A1:A4").SetAutoFilter().Column(1).AddDateGroupFilter(new DateTime(1900, 3, 1), XLDateTimeGrouping.Year);

            AssertVisibleRows(ws, 3);
        }

        [Test]
        public void Reapply_calculates_a_formula_after_a_change_of_its_input()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulasWithInput(wb);
            ws.Range("A1:B4").SetAutoFilter().Column(2).GreaterThan(15);
            AssertVisibleRows(ws, 3, 4);

            ws.Cell("A2").Value = 9;
            ws.Cell("A3").Value = 0;

            // Only a reapply and a change of the filter apply the conditions.
            wb.RecalculateAllFormulas();
            AssertVisibleRows(ws, 3, 4);

            ws.Cell("A4").Value = 1;
            ws.AutoFilter.Reapply();
            AssertVisibleRows(ws, 2);
        }

        [Test]
        public void Reapply_calculates_the_formulas_after_a_load()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = AddFormulasWithInput(wb);
                ws.Range("A1:B4").SetAutoFilter().Column(2).GreaterThan(15);
                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream);
            var sheet = loaded.Worksheet("Data");
            sheet.Cell("A2").Value = 9;
            AssertVisibleRows(sheet, 3, 4);

            sheet.AutoFilter.Reapply();

            AssertVisibleRows(sheet, 2, 3, 4);
        }

        [Test]
        public void Load_and_save_do_not_calculate_and_do_not_change_the_rows()
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = AddFormulas(wb);
                var column = ws.Range("A1:A4").SetAutoFilter().Column(1);
                column.GreaterThan(7, false);
                ws.Row(4).Hide();
                wb.SaveAs(stream);
                Assert.IsTrue(ws.Cell("A2").NeedsRecalculation);
            }

            using var loaded = new XLWorkbook(stream);
            var sheet = loaded.Worksheet("Data");
            loaded.SaveAs(new MemoryStream());

            Assert.IsTrue(sheet.Cell("A2").NeedsRecalculation);
            AssertVisibleRows(sheet, 2, 3);
        }

        [Test]
        public void Sort_of_the_filter_calculates_the_moved_formulas()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new object[] { "Key", 3, 2, 1 });
            ws.Cell("B1").Value = "Product";

            // The result depends on the row, so the sort changes it.
            AddProductFormulas(ws, "ROW()");
            var filter = ws.Range("A1:B4").SetAutoFilter();
            filter.Column(2).GreaterThan(5);
            AssertVisibleRows(ws, 2, 3);

            filter.Sort(1);

            CollectionAssert.AreEqual(new[] { 2, 6, 12 }, ws.Range("B2:B4").Cells().Select(cell => (int)cell.CachedValue.GetNumber()));
            AssertVisibleRows(ws, 3, 4);
        }

        [Test]
        public void Reapply_calculates_the_formulas_after_an_insert_and_a_delete()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);
            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(6);
            AssertVisibleRows(ws, 2, 3);

            ws.Row(2).InsertRowsAbove(2);
            ws.AutoFilter.Reapply();
            Assert.AreEqual("A1:A6", ws.AutoFilter.Range!.RangeAddress.ToString());
            CollectionAssert.AreEqual(new int[0], GetVisibleRows(ws, 6));

            ws.Rows(2, 3).Delete();
            ws.AutoFilter.Reapply();
            AssertVisibleRows(ws, 2, 3);
        }

        [Test]
        public void Filter_does_not_calculate_for_a_column_without_a_condition()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulasWithInput(wb);
            var filter = ws.Range("A1:B4").SetAutoFilter();
            filter.Reapply();
            filter.Column(1).GreaterThan(1);
            filter.Column(2).Clear();

            Assert.IsTrue(ws.Cell("B2").NeedsRecalculation);
            AssertVisibleRows(ws, 3, 4);
        }

        [Test]
        public void Filter_without_data_rows_does_not_calculate()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);

            ws.Range("A1:A1").SetAutoFilter().Column(1).GreaterThan(1);

            Assert.IsTrue(ws.Cell("A2").NeedsRecalculation);
        }

        [TestCase("A3+1")]
        [TestCase("SUM(")]
        public void Filter_uses_the_stored_value_of_a_formula_that_fails(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);
            ws.Cell("A3").FormulaA1 = formula;

            ws.Range("A1:A4").SetAutoFilter().Column(1).GreaterThan(5);

            // The cell has no stored value, and a blank does not match a comparison.
            AssertVisibleRows(ws, 2, 4);
            Assert.IsTrue(ws.Cell("A3").NeedsRecalculation);
        }

        [Test]
        public void Cancellation_of_the_calculation_does_not_change_the_rows()
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new[] { "h", "a", "b", "a" });
            ws.Cell("A4").FormulaA1 = "TRIM(\"c\")";
            var filter = ws.Range("A1:A4").SetAutoFilter();
            filter.Column(1).EqualTo("a");
            AssertVisibleRows(ws, 2);

            ws.Cell("A3").Value = "a";
            ws.Cell("A4").InvalidateFormula();
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => filter.Reapply());
            AssertVisibleRows(ws, 2);

            Assert.Throws<OperationCanceledException>(() => filter.Column(1).AboveAverage(false));
            Assert.AreEqual(XLFilterType.Custom, filter.Column(1).FilterType);
        }

        private static readonly TestCaseData[] Changes =
        [
            Condition("regular value", column => column.AddFilter("b")),
            Condition("date group", column => column.AddDateGroupFilter(new DateTime(2020, 1, 1), XLDateTimeGrouping.Year)),
            Condition("pattern", column => column.EqualTo("b")),
            Condition("comparison", column => column.GreaterThan("b")),
            Condition("two comparisons", column => column.Between("b", "c")),
            Condition("two other comparisons", column => column.NotBetween("a", "b")),
            Condition("top", column => column.Top(1)),
            Condition("above average", column => column.AboveAverage())
        ];

        [TestCaseSource(nameof(Changes))]
        public void Cancellation_keeps_the_condition_of_the_column(Action<IXLFilterColumn> change, int[] _)
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = AddTexts(wb);
            var column = ws.Range("A1:B4").SetAutoFilter().Column(1);
            column.EqualTo("a");
            ws.Cell("A4").InvalidateFormula();
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => change(column));

            AssertHasOnlyFirstText(ws, column);
        }

        [Test]
        public void Cancellation_keeps_the_values_of_the_column([Values] bool isClear)
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = AddTexts(wb);
            var filter = ws.Range("A1:B4").SetAutoFilter();
            var column = filter.Column(1);
            column.AddFilter("a").AddFilter("x");

            // The clear of the first column applies the condition of the second column.
            filter.Column(2).GreaterThan(0);
            ws.Cell("A4").InvalidateFormula();
            ws.Cell("B4").FormulaA1 = "LEN(TRIM(\"a\"))";
            cts.Cancel();

            if (isClear)
                Assert.Throws<OperationCanceledException>(() => column.Clear());
            else
                Assert.Throws<OperationCanceledException>(() => column.AddFilter("b"));

            Assert.AreEqual(XLFilterType.Regular, column.FilterType);
            CollectionAssert.AreEqual(new[] { "a", "x" }, ((XLFilterColumn)column).Select(condition => condition.Value));
            AssertVisibleRows(ws, 2);

            // The conditions of the column work without a calculation.
            ws.Cell("A3").Value = "x";
            ws.Range("A4:B4").Value = "a";
            filter.Reapply();
            AssertVisibleRows(ws, 2, 3);
        }

        [Test]
        public void Cancellation_keeps_a_new_filter_disabled()
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = AddTexts(wb);
            var filter = ws.Range("A1:B4").SetAutoFilter();
            filter.IsEnabled = false;
            ws.Cell("A4").InvalidateFormula();
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => filter.Column(1).EqualTo("a"));

            Assert.IsFalse(filter.IsEnabled);
            Assert.AreEqual(XLFilterType.None, filter.Column(1).FilterType);
            AssertVisibleRows(ws, 2, 3, 4);
        }

        [Test]
        public void Cancellation_of_the_calculation_stops_the_sort_before_the_move_of_the_cells()
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = AddTexts(wb);
            var filter = ws.Range("A1:B4").SetAutoFilter();
            filter.Column(1).EqualTo("a");

            // The sort does not compare the cells of the first column.
            ws.Cell("A4").InvalidateFormula();
            cts.Cancel();

            Assert.Throws<OperationCanceledException>(() => filter.Sort(2, XLSortOrder.Descending));

            CollectionAssert.AreEqual(new[] { 1, 2, 3 }, ws.Range("B2:B4").Cells().Select(cell => (int)cell.CachedValue.GetNumber()));
            Assert.IsFalse(filter.Sorted);
            AssertHasOnlyFirstText(ws, filter.Column(1));
        }

        [Test]
        public void Cancellation_after_the_move_of_the_cells_keeps_the_visible_rows()
        {
            using var cts = new CancellationTokenSource();
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = AddTexts(wb);
            var filter = ws.Range("A1:B4").SetAutoFilter();
            filter.Column(1).EqualTo("a");
            cts.Cancel();

            // The formula has a current result, but the move changes the formula.
            Assert.Throws<OperationCanceledException>(() => filter.Sort(2, XLSortOrder.Descending));

            CollectionAssert.AreEqual(new[] { 3, 2, 1 }, ws.Range("B2:B4").Cells().Select(cell => (int)cell.CachedValue.GetNumber()));
            Assert.IsTrue(filter.Sorted);
            AssertHasOnlyFirstText(ws, filter.Column(1));
        }

        [Test]
        public void Condition_that_throws_does_not_change_the_rows()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B2").Value = "a";
            ws.Row(2).Hide();

            // The range starts in the second column, so the sheet does not have the last column of the filter.
            var filter = ws.Range("B1:C2").SetAutoFilter();
            filter.Column(1).AddFilter("a", false);
            filter.Column(XLHelper.MaxColumnNumber).AddFilter("a", false);

            Assert.Catch<ArgumentException>(() => filter.Reapply());
            Assert.IsTrue(ws.Row(2).IsHidden);
        }

        [Test]
        public void Average_without_a_reapply_uses_the_calculated_values()
        {
            using var wb = new XLWorkbook();
            var ws = AddFormulas(wb);
            var column = ws.Range("A1:A4").SetAutoFilter().Column(1);

            column.AboveAverage(false);

            Assert.AreEqual(7, column.DynamicValue);
            AssertVisibleRows(ws, 2, 3, 4);
        }

        [Test]
        public void Filter_uses_the_cells_of_a_spill_range_from_a_different_column()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "h";
            ws.Cell("B1").Value = "i";
            ws.Cell("A2").SetDynamicFormulaA1("SEQUENCE(3,2)");

            ws.Range("A1:B4").SetAutoFilter().Column(2).GreaterThan(3);
            AssertVisibleRows(ws, 3, 4);

            ws.Cell("A2").SetDynamicFormulaA1("SEQUENCE(3,2,3)");
            ws.AutoFilter.Reapply();
            AssertVisibleRows(ws, 2, 3, 4);
        }

        [Test]
        public void Subtotal_in_the_filter_column_uses_the_rows_that_are_visible_before_the_filter()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new object[] { "Value", 1, 3, 4 });
            ws.Cell("B1").Value = "Part";
            AddProductFormulas(ws, "1/SUBTOTAL(9,A2:A4)");
            ws.Cell("D1").FormulaA1 = "SUBTOTAL(9,A2:A4)";
            var filter = ws.Range("A1:B4").SetAutoFilter();

            filter.Column(2).LessThan(0.4);

            // The parts are 1/8, 3/8 and 4/8.
            AssertVisibleRows(ws, 2, 3);

            // The filter changes the results of the function, but it does not apply itself again.
            Assert.IsTrue(ws.Cell("B2").NeedsRecalculation);
            Assert.AreEqual(4, ws.Cell("D1").Value);
            Assert.AreEqual(0.75, ws.Cell("B3").Value);
            AssertVisibleRows(ws, 2, 3);

            // The parts are now 1/4, 3/4 and 4/4.
            filter.Reapply();
            AssertVisibleRows(ws, 2);
            Assert.AreEqual(1, ws.Cell("D1").Value);
        }

        private static IXLWorksheet AddFormulas(XLWorkbook wb)
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").Value = "h";
            ws.Range("A2:A4").FormulaA1 = "10-ROW()";
            return ws;
        }

        /// <summary>
        /// Add the texts a, b and c and the numbers 1, 2 and 3. A cancellation stops the calculation of the last text.
        /// </summary>
        private static IXLWorksheet AddTexts(XLWorkbook wb)
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new[] { "Text", "a", "b" });
            ws.Cell("A4").FormulaA1 = "TRIM(\"c\")";
            ws.Cell("B1").InsertData(new object[] { "Number", 1, 2, 3 });
            return ws;
        }

        private static void AssertHasOnlyFirstText(IXLWorksheet ws, IXLFilterColumn column)
        {
            Assert.AreEqual(XLFilterType.Custom, column.FilterType);
            Assert.AreEqual("a", ((XLFilterColumn)column).Single().CustomValue);
            AssertVisibleRows(ws, 2);
        }

        private static IXLWorksheet AddFormulasWithInput(XLWorkbook wb)
        {
            var ws = wb.AddWorksheet("Data");
            ws.Cell("A1").InsertData(new object[] { "Input", 1, 2, 3 });
            ws.Cell("B1").Value = "Result";
            AddProductFormulas(ws, "10");
            return ws;
        }

        /// <summary>
        /// Add the products of the numbers in the first column and the factor to the second column.
        /// </summary>
        private static void AddProductFormulas(IXLWorksheet ws, string factor)
        {
            for (var row = 2; row <= 4; ++row)
                ws.Cell(row, 2).FormulaA1 = $"A{row}*{factor}";
        }

        private static void AssertVisibleRows(IXLWorksheet ws, params int[] rows)
        {
            CollectionAssert.AreEqual(rows, GetVisibleRows(ws, 4));
        }

        private static int[] GetVisibleRows(IXLWorksheet ws, int lastRow)
        {
            return Enumerable.Range(2, lastRow - 1).Where(row => !ws.Row(row).IsHidden).ToArray();
        }
    }
}
