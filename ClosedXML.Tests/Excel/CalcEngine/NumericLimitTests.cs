using System.Globalization;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the last digits and of the limits of the matrix functions, <c>MOD</c> and <c>RANDBETWEEN</c>. The expected values
/// are results of Excel, if the test has no other text.
/// </summary>
[TestFixture]
[Issue("339")]
public class NumericLimitTests
{
    [TestCase(-3.280000000000012, 1, 1, "0.1,0.2,0.3;0.4,0.55,0.6;0.7,0.8,0.91")]
    [TestCase(19.039999999999996, 2, 2, "0.1,0.2,0.3;0.4,0.55,0.6;0.7,0.8,0.91")]
    [TestCase(1, 1, 1, "1,1E-8,0;1E-8,1,1E-8;0,1E-8,1")]
    [TestCase(0.297871076049977, 1, 2, "2.5,-3.7,1.1;0.9,4.2,-2.8;-1.6,0.4,5.3")]
    [TestCase(0.22071504124020877, 1, 3, "3.109,-4.779,-5.16,7.863;-5.347,-5.137,-3.771,-6.013;-0.849,1.135,-5.622,-3.404;3.511,-6.519,2.262,2.244")]
    [TestCase(0.22815984221189087, 4, 4, "3.95,3.079,-3.12,-3.865;-1.755,0.454,-5.438,2.608;-7.074,-3.114,-5.17,8.754;-0.739,0.345,1.085,4.084")]
    [TestCase(0.8980900721356887, 3, 3, "4.547,4.237,-5.462,-0.754;-0.777,1.576,-0.986,4.442;2.284,-6.087,2.379,2.565;2.285,1.794,-3.258,4.104")]
    [TestCase(0.5025252525252539, 1, 1, "100,99,98;99,100,99;98,99,100")]
    [TestCase(0.03193635083247579, 4, 4, "-1.136,5.789,1.743,8.904;-1.983,-3.08,8.302,-4.23;-1.524,-0.209,0.941,2.262;6.927,-6.668,4.489,6.759")]
    [TestCase(0.1531576528550074, 4, 3, "-4.172,2.579,0.976,-4.787;-0.595,-8.798,1.121,0.896;-4.088,5.889,-0.522,4.471;7.994,-0.702,-0.532,3.295")]
    [TestCase(0.04888383890981152, 4, 2, "-6.738,1.73,-6.663,7.518;-0.63,-7.29,6.066,-0.231;-1.729,-7.326,-4.668,-5.554;5.639,-0.107,-0.513,4.847")]
    [TestCase(21.499999999998938, 3, 3, "0,1,-1,2;-7,5,6,-5;-6,8,4,6;1,-1,-6,-6")]
    [TestCase(1.0000000000020615, 2, 2, "1.0000000000068836,-9.338285626591315E-12;7.2596845367843016E-12,0.9999999999979384")]
    [TestCase(-37.30597400972731, 4, 2, "2.247532266932198,-16.824351670250365,-2.487974033174376,-27.70068622640901;0.0006541738483119684,0.00652050780576486,0.007326120940300756,-0.0002602666980652185;-645.0700306171819,1660.0271459920793,5614.93328270886,-7941.37629944236;-47.31556973000908,141.2425777616495,-212.30409329993515,38.609677805547264")]
    public void Inverse_matrix_has_all_digits_of_Excel(double expected, int row, int column, string matrix)
    {
        Assert.AreEqual(expected, EvaluateMatrix($"INDEX(MINVERSE({{0}}),{row},{column})", matrix).GetNumber());
    }

    [TestCase(-78.00000000000001, "2,3,5;7,11,13;17,19,23")]
    [TestCase(-1.2E-154, "1E-154,1.2E-154;1,1E-154")]
    [TestCase(3.74929513231965E-12, "1,0.5,0.333333333333333,0.25,0.2;0.5,0.333333333333333,0.25,0.2,0.166666666666667;0.333333333333333,0.25,0.2,0.166666666666667,0.142857142857143;0.25,0.2,0.166666666666667,0.142857142857143,0.125;0.2,0.166666666666667,0.142857142857143,0.125,0.111111111111111")]
    public void Determinant_has_all_digits_of_Excel(double expected, string matrix)
    {
        Assert.AreEqual(expected, EvaluateMatrix("MDETERM({0})", matrix).GetNumber());
    }

    // The expected values come from the rules of Excel. They are not recorded results.
    [TestCase(6.661338147750939E-16, "1,2,3;4,5,6;7,8,9")]
    [TestCase(0, "1,2;2,4")]
    [TestCase(0, "0,0;0,1")]
    [TestCase(-1, "0,1;1,0")]
    [TestCase(-6, "2,1;0,-3")]
    [TestCase(6, "0,0,3;2,1,0;0,1,0")]
    public void Determinant_uses_largest_pivot(double expected, string matrix)
    {
        Assert.AreEqual(expected, EvaluateMatrix("MDETERM({0})", matrix).GetNumber());
    }

    // The expected values of this test and of the next two tests come from the rules of Excel. They are not recorded results.
    [TestCase("MDETERM({0})", "1,1.5E308;1,-1.5E308")]
    [TestCase("MDETERM({0})", "1,2.2250738585072014E-308,0;1,4.4501477170144023E-308,2;0,2.2250738585072014E-308,1")] // The pivot is too small
    [TestCase("MINVERSE({0})", "1,1.5E308;1,-1.5E308")]
    [TestCase("MINVERSE({0})", "1,2;2,4")]
    [TestCase("MINVERSE({0})", "1E-310,0;0,1")]
    [TestCase("MINVERSE({0})", "1E-300,1E10;0,1")]
    [TestCase("MMULT({0},{0})", "7E300,-2;-2E10,1E300")]
    public void Matrix_function_is_num_error_if_value_is_out_of_range(string formula, string matrix)
    {
        Assert.AreEqual(XLError.NumberInvalid, EvaluateMatrix(formula, matrix).GetError());
    }

    [Test]
    public void Determinant_of_one_item_is_the_item()
    {
        // The item is less than the smallest normal number.
        Assert.AreEqual(1E-310, EvaluateMatrix("MDETERM({0})", "1E-310").GetNumber());
        Assert.AreEqual(0, EvaluateMatrix("MDETERM({0})", "1E-310,0;0,1").GetNumber());
    }

    [Test]
    public void Product_below_normal_range_is_zero()
    {
        Assert.AreEqual(0, EvaluateMatrix("SUM(MMULT({0},{0}))", "1.2E-154,1.2E-154;0,0").GetNumber());
    }

    [TestCase(13.595298389045919, "-1.1100662514993884", "-12.247285574786622")]
    [TestCase(36.929412157676566, "-18.9207545727185,0.21946046897134508,16.998619439813105,13.142359910222531", "-7.861185332015692;17.305983700598233;-13.063500900448638;8.100018233147672")]
    public void Matrix_product_has_all_digits_of_Excel(double expected, string first, string second)
    {
        // Each number is in its own cell, because a constant in a formula has only 15 digits.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var row = first.Split(',');
        var column = second.Split(';');
        for (var i = 0; i < row.Length; i++)
        {
            ws.Cell(1, i + 1).Value = double.Parse(row[i], CultureInfo.InvariantCulture);
            ws.Cell(i + 2, 1).Value = double.Parse(column[i], CultureInfo.InvariantCulture);
        }

        Assert.AreEqual(expected, ws.Evaluate($"SUM(MMULT({ws.Range(1, 1, 1, row.Length).RangeAddress},{ws.Range(2, 1, row.Length + 1, 1).RangeAddress}))").GetNumber());
    }

    [TestCase("MMULT({-1},{0})")]
    [TestCase("MMULT({-1,-2},{0;0})")]
    [TestCase("MDETERM({1E-200,0,0;0,1E-200,0;0,0,-1})")]
    [TestCase("RANDBETWEEN(-0.5,-0.25)")]
    [TestCase("SLN(1,1,-1)")]
    public void Zero_has_no_sign(string formula)
    {
        var actual = XLWorkbook.EvaluateExpr(formula).GetNumber();
        Assert.AreEqual(0, actual);
        Assert.IsFalse(double.IsNegative(actual));
    }

    [TestCase(-1.2232472900445453E-296, 1.223247290044539E-296, 1.2232472900445453E-296)]
    [TestCase(-1.0000000000000001E-296, 1E-296, 1.0000000000000001E-296)]
    [TestCase(0, 0.1, 0)]
    [TestCase(3.657929092886049E-308, 1.632525430592591E109, 3.657929092886049E-308)]
    [TestCase(1.0274641546773746E-307, 1.6506859122772968E-145, 1.0274641546773746E-307)]
    [TestCase(2.0709249861094546E-306, -1.3775048149481984E-78, 0)]
    [TestCase(6.804058726880517E-306, 2.350156913542809E158, 6.804058726880517E-306)]
    [TestCase(7.554278654928351E-306, -7.069728080801675E209, 0)]
    [TestCase(-1.6418147205197238E-288, 2.4464945800896344E-296, 0)]
    [TestCase(2.2622231276838327E-308, -3.6170857131045484E135, 0)]
    public void Mod_of_extreme_numbers(double number, double divisor, double expected)
    {
        Assert.AreEqual(expected, EvaluateArguments("MOD(A1,B1)", number, divisor).GetNumber());
    }

    [TestCase(5.010420974691023E-293, -7.466108948036928E-301)]
    [TestCase(-1.917476264431749E-296, -4.450147717019276E-308)]
    [TestCase(1.8656187769464666E304, -3.019268498227255E-110)]
    [TestCase(-7.152252654947705E123, -3.778206806564358E-265)]
    [TestCase(1.0798099813971328E70, 1.4076580284847105E-75)]
    [TestCase(-3.8386022106191126E120, -1.679204973367134E-280)]
    [TestCase(-1.0000000000000002E-300, 1E-300)]
    [TestCase(1, 1E-308)]
    public void Mod_has_no_result(double number, double divisor)
    {
        Assert.AreEqual(XLError.NumberInvalid, EvaluateArguments("MOD(A1,B1)", number, divisor).GetError());
    }

    [TestCase(-4294967296.25, -4294967295.0000005, -4294967296)]
    [TestCase(-0.75, 0.9999999999999999, 0)]
    [TestCase(1.25, 2.25, 2)]
    [TestCase(1.75, 1.75, 2)]
    [TestCase(1E-310, 1E-310, 0)]
    public void RandBetween_with_one_possible_number(double lowerBound, double upperBound, double expected)
    {
        Assert.AreEqual(expected, EvaluateArguments("RANDBETWEEN(A1,B1)", lowerBound, upperBound).GetNumber());
    }

    [Test]
    public void RandBetween_is_num_error_for_infinite_range()
    {
        Assert.AreEqual(XLError.NumberInvalid, EvaluateArguments("RANDBETWEEN(A1,B1)", -1E308, 1E308).GetError());
    }

    private static XLCellValue EvaluateArguments(string formula, double first, double second)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = first;
        ws.Cell("B1").Value = second;
        return ws.Evaluate(formula);
    }

    /// <param name="formula">A formula with <c>{0}</c> as the range of the matrix.</param>
    /// <param name="matrix">The text of an array constant. The cells keep all digits, but a formula keeps only 15.</param>
    private static XLCellValue EvaluateMatrix(string formula, string matrix)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var rows = matrix.Split(';');
        for (var row = 0; row < rows.Length; row++)
        {
            var items = rows[row].Split(',');
            for (var column = 0; column < items.Length; column++)
                ws.Cell(row + 1, column + 1).Value = double.Parse(items[column], CultureInfo.InvariantCulture);
        }

        return ws.Evaluate(string.Format(CultureInfo.InvariantCulture, formula, ws.RangeUsed().RangeAddress));
    }
}
