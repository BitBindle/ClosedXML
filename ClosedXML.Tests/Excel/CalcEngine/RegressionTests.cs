using System;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("20")]
public class RegressionTests
{
    [Test]
    public void LinEst_example_of_offices_from_documentation()
    {
        using var wb = new XLWorkbook();
        var ws = CreateOffices(wb);
        ws.Range("G1:K5").FormulaArrayA1 = "LINEST(E1:E11,A1:D11,TRUE,TRUE)";
        AssertRange(ws.Range("G1:K5"), 1e-9, new object[,]
        {
            { -234.2371644712024, 2553.210660391538, 12529.76816708675, 27.64138736602028, 52317.83050729132 },
            { 13.26801147550036, 530.6691519303783, 400.0668381939531, 5.429374041545315, 12237.36160286235 },
            { 0.9967479933845101, 970.5784629285062, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable },
            { 459.7536742253925, 6, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable },
            { 1732393319.229251, 5652135.31620397, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable }
        });
    }

    [Test]
    public void LinEst_without_constant_has_no_standard_error_of_constant()
    {
        using var wb = new XLWorkbook();
        var ws = CreateOffices(wb);
        ws.Range("G1:K5").FormulaArrayA1 = "LINEST(E1:E11,A1:D11,FALSE,TRUE)";
        AssertRange(ws.Range("G1:K5"), 1e-9, new object[,]
        {
            { -250.1350323841831, 1248.795224964755, 12540.26186015256, 50.71193750640333, 0 },
            { 23.71906246935139, 808.5983028790049, 745.0407107904917, 1.114377349765296, XLError.NoValueAvailable },
            { 0.9999076735088338, 1807.533164313512, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable },
            { 18952.72317334814, 7, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable },
            { 247687539767.0193, 22870232.98065252, XLError.NoValueAvailable, XLError.NoValueAvailable, XLError.NoValueAvailable }
        });
    }

    [TestCase("LINEST({1;9;5;7},{0;4;2;3},,FALSE)", new[] { 2d, 1 })] // Example from documentation
    [TestCase("LINEST({1,9;5,7},{0,4;2,3})", new[] { 2d, 1 })] // The arrays have a different shape than a list
    [TestCase("LINEST({3,5,7})", new[] { 2d, 1 })]
    [TestCase("LINEST({3,5,7},,TRUE)", new[] { 2d, 1 })]
    [TestCase("LINEST({2,4,6},,FALSE)", new[] { 2d, 0 })]
    [TestCase("LINEST(5)", new[] { 0d, 5 })]
    [TestCase("LINEST({5;5;5},{0.1;0.1;0.1})", new[] { 0d, 5 })]
    [TestCase("LINEST({0;0;0},{1;1;1})", new[] { 0d, 0 })]
    // Each row of x-values is a variable for a row of y-values.
    [TestCase("LINEST({9,7,17,19},{1,2,3,4;3,1,5,5})", new[] { 2d, 2, 1 })]
    // A column that is a multiple of a different column has the factor 0.
    [TestCase("LINEST({1;2;4},{1,2;2,4;3,6})", new[] { 0.75, 0, -2 / 3d })]
    [TestCase("LINEST({3;5;7},{1,8;2,8;3,8})", new[] { 0d, 2, 1 })]
    // Dates are far from 0, but they are not equal numbers.
    [TestCase("LINEST({10;12;14},{45000;45001;45002})", new[] { 2d, -89990 })]
    // The powers of x are the variables of a polynomial.
    [TestCase("LINEST({1;3;2;5;8;7;20},{1;2;3;4;5;6;7}^{1,2,3})", new[] { 0.25, -2.345238095238095, 7.547619047619048, -4.714285714285714 })]
    [TestCase("LOGEST({6;18;54})", new[] { 3d, 2 })]
    [TestCase("LOGEST({3;9;27},,FALSE)", new[] { 3d, 1 })]
    [TestCase("LOGEST({6;18;54},{1,2;2,4;3,6})", new[] { 1.7320508075688772, 1, 2 })]
    public void Parameters_of_trend(string formula, double[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        _ = ws.Cell("A1").Value;
        var actual = ws.Row(1).CellsUsed().Select(cell => (double)cell.Value).ToArray();
        Assert.AreEqual(expected.Length, actual.Length);
        for (var i = 0; i < expected.Length; ++i)
            Assert.AreEqual(expected[i], actual[i], Math.Max(1, Math.Abs(expected[i])) * 1e-12);
    }

    [Test]
    public void LogEst_has_statistics_of_logarithms()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B5").FormulaArrayA1 = "LOGEST({2;5;7;20;31},,TRUE,TRUE)";
        AssertRange(ws.Range("A1:B5"), 1e-12, new object[,]
        {
            { Math.Exp(0.6867974408970292), Math.Exp(0.0752506213266115) },
            { 0.05837480095200021, 0.1936073119694659 },
            { 0.9787869596399556, 0.1845973289672861 },
            { 138.4224434160141, 3 },
            { 4.716907248227084, 0.1022285215855693 }
        });
    }

    [Test]
    public void LinEst_without_degrees_of_freedom_has_no_f_statistic()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B5").FormulaArrayA1 = "LINEST({3;4},{0.1;0.3},TRUE,TRUE)";
        AssertRange(ws.Range("A1:B5"), 1e-12, new object[,]
        {
            { 5, 2.5 },
            { 0, 0 },
            { 1, 0 },
            { XLError.NumberInvalid, 0 },
            { 0.5, 0 }
        });

        ws.Range("D1:E5").FormulaArrayA1 = "LINEST({4;4;4},,TRUE,TRUE)";
        AssertRange(ws.Range("D1:E5"), 1e-12, new object[,]
        {
            { 0, 4 },
            { 0, 0 },
            { 1, 0 },
            { XLError.NumberInvalid, 1 },
            { 0, 0 }
        });
    }

    [Test]
    public void Trend_example_of_sales_from_documentation()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(1, 6));
        ws.Cell("B1").InsertData(new[] { 3100, 4500, 4400, 5400, 7500, 8100 });

        Assert.AreEqual(11000, (double)ws.Evaluate("SUM(LINEST(B1:B6, A1:A6)*{9,1})"), 1e-9);
        Assert.AreEqual(11000, (double)ws.Evaluate("TREND(B1:B6,A1:A6,9)"), 1e-9);
        Assert.AreEqual(11000, (double)ws.Evaluate("TREND(B1:B6,,9)"), 1e-9);
    }

    [Test]
    public void Growth_example_from_documentation()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(11, 8));
        ws.Cell("B1").InsertData(new[] { 33100, 47300, 69000, 102000, 150000, 220000 });
        ws.Range("C1:C6").FormulaArrayA1 = "GROWTH(B1:B6,A1:A6)";
        ws.Range("C7:C8").FormulaArrayA1 = "GROWTH(B1:B6,A1:A6,A7:A8)";
        AssertRange(ws.Range("C1:C8"), 0.5, new object[,]
        {
            { 32618 }, { 47729 }, { 69841 }, { 102197 }, { 149542 }, { 218822 }, { 320197 }, { 468536 }
        });
    }

    [TestCase("TREND({3;5;7})", "3;5;7")]
    [TestCase("TREND({3,5;7,9})", "3,5;7,9")]
    [TestCase("TREND({3,5,7},,{4,5;6,7})", "9,11;13,15")]
    [TestCase("TREND({2;4;6},,,FALSE)", "2;4;6")]
    [TestCase("TREND({2;4;6},{1;2;3},{5;6},FALSE)", "10;12")]
    [TestCase("TREND({9;7;17;19},{1,3;2,1;3,5;4,5},{0,0;10,1})", "1;23")]
    [TestCase("TREND({9,7,17,19},{1,2,3,4;3,1,5,5},{0,10;0,1})", "1,23")]
    [TestCase("GROWTH({6;18;54},,{4;5})", "162;486")]
    [TestCase("GROWTH({3;9;27},,4,FALSE)", "81")]
    public void Values_of_trend(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        _ = ws.Cell("A1").Value;
        var rows = ws.RowsUsed().Select(row => string.Join(",", row.CellsUsed().Select(cell => Math.Round((double)cell.Value, 9).ToInvariantString())));
        Assert.AreEqual(expected, string.Join(";", rows));
    }

    [Test]
    public void Statistics_that_are_too_large_are_num_errors()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B5").FormulaArrayA1 = "LINEST({1E200;2E200;4E200},,TRUE,TRUE)";
        AssertRange(ws.Range("A1:B5"), 1e-12, new object[,]
        {
            { 1.5E200, -2 / 3d * 1E200 },
            { 0.28867513459481287 * 1E200, 0.62360956446232356 * 1E200 },
            { 27 / 28d, 0.40824829046386302 * 1E200 },
            { 27, 1 },
            { XLError.NumberInvalid, XLError.NumberInvalid }
        });

        ws.Range("D1:E5").FormulaArrayA1 = "LINEST({1E308;-1E308;1E308},{1E-300;2E-300;4E-300},TRUE,TRUE)";
        foreach (var address in new[] { "D1", "D2", "D5", "E5" })
            Assert.AreEqual(XLError.NumberInvalid, ws.Cell(address).Value, address);
    }

    // The squares of the values are not in the range of a double.
    [TestCase("LINEST({3;5;7},{1E200;2E200;3E200})", 2E-200, 1)]
    [TestCase("LINEST({3;5;7},{1E-200;2E-200;3E-200})", 2E200, 1)]
    [TestCase("LINEST({3E-200;5E-200;7E-200},{1;2;3})", 2E-200, 1E-200)]
    [TestCase("LOGEST({6;18;54},{1E200;2E200;3E200})", 1, 2)]
    public void Scale_of_values_has_no_effect_on_line(string formula, double expectedFactor, double expectedConstant)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").FormulaArrayA1 = formula;
        Assert.AreEqual(expectedFactor, (double)ws.Cell("A1").Value, expectedFactor * 1e-12);
        Assert.AreEqual(expectedConstant, (double)ws.Cell("B1").Value, expectedConstant * 1e-12);
    }

    [Test]
    public void Memory_does_not_grow_with_square_of_number_of_variables()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").FormulaArrayA1 = "TREND({1,2},SEQUENCE(70000,2))";
        ws.Cell("A2").FormulaA1 = "SUM(LINEST({1,2},SEQUENCE(70000,2),FALSE)*0)";
        Assert.AreEqual(1, (double)ws.Cell("A1").Value, 1e-12);
        Assert.AreEqual(2, (double)ws.Cell("B1").Value, 1e-12);
        Assert.AreEqual(0, ws.Cell("A2").Value);
    }

    [Test]
    public void Memory_limit_includes_arrays_of_regression()
    {
        const string formula = "SUM(TREND({1,2},SEQUENCE(30000,2)))";
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 100_000_000 });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;
        Assert.AreEqual(3, (double)ws.Cell("A1").Value, 1e-12);

        // The copy of the arguments is smaller than this limit, but not all arrays together.
        using var wbWithLimit = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 2_000_000 });
        var wsWithLimit = wbWithLimit.AddWorksheet();
        wsWithLimit.Cell("A1").FormulaA1 = formula;
        Assert.Throws<LimitExceededException>(() => _ = wsWithLimit.Cell("A1").Value);
    }

    // The points are not more than the variables, so the function goes through all points.
    [TestCase("LINEST({1;2;4},{1,0,2,5;0,1,7,2;3,1,1,9},TRUE,TRUE)")]
    [TestCase("LINEST({1;2;4},{1,0,2,5;0,1,7,2;3,1,1,9},FALSE,TRUE)")]
    [TestCase("LINEST({5},{1,2,3,4},FALSE,TRUE)")]
    [TestCase("LINEST({5},{1,2,3,4},TRUE,TRUE)")]
    public void More_variables_than_points(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:E5").FormulaArrayA1 = formula;
        Assert.AreEqual(1, ws.Cell("A3").Value);
        Assert.AreEqual(0, ws.Cell("B4").Value);
        Assert.AreEqual(0, ws.Cell("B5").Value);
    }

    [TestCase("LINEST({3;5;7},,{TRUE;FALSE})", 2, 17 / 7d)]
    [TestCase("LINEST({3;5;7},,,{TRUE;FALSE})", 2, 2)]
    [TestCase("LOGEST({3;9;27},,{TRUE;FALSE})", 3, 3)]
    [TestCase("TREND({3;5;7},,,{TRUE;FALSE})", 3, 17 / 7d)]
    [TestCase("TREND({3;5;7},{1;2;3},,{TRUE;FALSE})", 3, 17 / 7d)]
    [TestCase("GROWTH({3;9;27},,,{TRUE;FALSE})", 3, 3)]
    // A blank cell is FALSE, but an omitted argument is TRUE.
    [TestCase("LINEST({3;5;7},,D1:D2)", 17 / 7d, 17 / 7d)]
    public void Omitted_argument_has_default_value_for_each_item_of_other_argument(string formula, double expected1, double expected2)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A2").FormulaArrayA1 = formula;
        Assert.AreEqual(expected1, (double)ws.Cell("A1").Value, 1e-12);
        Assert.AreEqual(expected2, (double)ws.Cell("A2").Value, 1e-12);
    }

    [TestCase("LINEST({3;5;7},,D1)", 17 / 7d)]
    [TestCase("LINEST({3;5;7},,IFERROR(D1,1))", 17 / 7d)]
    [TestCase("LINEST({3;5;7},,)", 2)]
    [TestCase("TREND({3;5;7},,,D1)", 17 / 7d)]
    [TestCase("TREND({3;5;7},,,)", 3)]
    public void Blank_cell_is_false_but_omitted_argument_is_true(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;
        ws.Range("B1:B1").FormulaArrayA1 = formula;
        Assert.AreEqual(expected, (double)ws.Cell("A1").Value, 1e-12);
        Assert.AreEqual(expected, (double)ws.Cell("B1").Value, 1e-12);
    }

    [TestCase("LINEST({1;2;3},{1;2})", XLError.CellReference)]
    [TestCase("LINEST({1,2;3,4},{1,2,3;4,5,6})", XLError.CellReference)]
    [TestCase("TREND({1;2;3},{1,2;2,3;3,5},{1;2})", XLError.CellReference)]
    [TestCase("TREND({1,2,3},{1,2,3;2,3,5},{1,2})", XLError.CellReference)]
    [TestCase("LINEST({1;TRUE;3})", XLError.IncompatibleValue)]
    [TestCase("LINEST({1;2;3},{1;\"2\";3})", XLError.IncompatibleValue)]
    [TestCase("LINEST(A1:A3)", XLError.IncompatibleValue)] // Blank cells are not skipped
    [TestCase("LINEST(A:A)", XLError.IncompatibleValue)]
    [TestCase("LINEST({1;#N/A;3})", XLError.IncompatibleValue)]
    [TestCase("LINEST({1;2;3},#DIV/0!)", XLError.DivisionByZero)]
    [TestCase("LINEST({1;2;3},,\"x\")", XLError.IncompatibleValue)]
    [TestCase("LINEST({1;2;3},,TRUE,\"x\")", XLError.IncompatibleValue)]
    [TestCase("TREND({1;2;3},,,\"x\")", XLError.IncompatibleValue)]
    [TestCase("TREND({1;2;3},,\"x\")", XLError.IncompatibleValue)]
    [TestCase("LOGEST({1;0;3})", XLError.NumberInvalid)]
    [TestCase("GROWTH({1;-1;3})", XLError.NumberInvalid)]
    [TestCase("GROWTH({1;1E300},,1000)", XLError.NumberInvalid)]
    public void Regression_error(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    private static IXLWorksheet CreateOffices(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[]
        {
            new double[] { 2310, 2, 2, 20, 142000 },
            new double[] { 2333, 2, 2, 12, 144000 },
            new double[] { 2356, 3, 1.5, 33, 151000 },
            new double[] { 2379, 3, 2, 43, 150000 },
            new double[] { 2402, 2, 3, 53, 139000 },
            new double[] { 2425, 4, 2, 23, 169000 },
            new double[] { 2448, 2, 1.5, 99, 126000 },
            new double[] { 2471, 2, 2, 34, 142900 },
            new double[] { 2494, 3, 3, 23, 163000 },
            new double[] { 2517, 4, 4, 55, 169000 },
            new double[] { 2540, 2, 3, 22, 149000 }
        });
        return ws;
    }

    /// <summary>
    /// Compare the values of a range. The tolerance is relative for a number above 1.
    /// </summary>
    private static void AssertRange(IXLRange range, double tolerance, object[,] expected)
    {
        for (var row = 0; row < expected.GetLength(0); ++row)
        {
            for (var column = 0; column < expected.GetLength(1); ++column)
            {
                var cell = range.Cell(row + 1, column + 1);
                if (expected[row, column] is XLError error)
                {
                    Assert.AreEqual(error, cell.Value, cell.Address.ToString());
                    continue;
                }

                var number = Convert.ToDouble(expected[row, column]);
                var limit = tolerance < 0.1 ? tolerance * Math.Max(1, Math.Abs(number)) : tolerance;
                Assert.AreEqual(number, (double)cell.Value, limit, cell.Address.ToString());
            }
        }
    }
}
