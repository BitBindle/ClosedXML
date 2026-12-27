using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc. A calculation without the steps of Excel gives
/// different last digits.
/// </summary>
[TestFixture]
[Issue("339")]
public class StatisticalStepTests
{
    [TestCase("GEOMEAN", 539, 539)]
    [TestCase("GEOMEAN", 1E+100, 1E+100, 1E+100)]
    [TestCase("GEOMEAN", 20998.487716076976, 20998.487716076976)]
    [TestCase("GEOMEAN", 0.00013541325790510195, 0.00013541325790510195)]
    [TestCase("GEOMEAN", 2.225073858507202E-308, 2.225073858507202E-308, 2.225073858507202E-308)]
    [TestCase("HARMEAN", 3.214525821558802E+301, 1.0715086071862673E+301, 6E+307, 6E+307)]
    [TestCase("HARMEAN", 2.1430172143725346E+301, 1.0715086071862673E+301, 8.98846567431158E+307)]
    [TestCase("HARMEAN", 0.0019262962587177335, 0.0014575507868736608, 0.001554016937980557, 0.004389492486060444)]
    [TestCase("HARMEAN", 2.2227028597201955E+307, 1.4260028675022885E+307, 1.542145572594511E+307, 1.3538857294138757E+308)]
    [TestCase("HARMEAN", 1.8253253898585717E-274, 1.0603681467971587E+188, 3.650650779717144E-275, 1.889167953069819E+306, 3.7646610882741986E-196, 1.6437122691840459E+153)]
    [TestCase("KURT", -5.49974605324382, 4.37472956956435, 6.667577705590514, -7.634941094447541, -8.737695283039045)]
    [TestCase("KURT", -2.8348743268255863, 4.8573487446329064, -0.8895811463758395, -5.020007467426462, 6.61592908234964)]
    [TestCase("KURT", -0.7361232834918088, -122915.48393406387, 150149.01008749093, 420599.14843132504, -64030.65548193079)]
    [TestCase("KURT", 0.6023973598384167, -2.7209563060654345, 2.252523273287968, -2.5753710534023564, -1.4678178649683091, 7.238683483002856)]
    [TestCase("KURT", -2.065892392018263, 5.278464596763667, -0.8537406366683251, -0.7338605522575739, -0.3056063855025343, 4.1666810081901, 2.199881090041953)]
    [TestCase("MEDIAN", 2.355892710164348E-308, 2.463865820109915E-308, 2.355892710164348E-308)]
    [TestCase("MEDIAN", 2.2250738585072014E-308, 2.2250738585072014E-308, 4.4501477170144028E-308)]
    [TestCase("MEDIAN", 0.5000000000000001, 1.1099523569070038E-16, 1.0000000000000002)]
    [TestCase("MEDIAN", 4.667681707073524E-308, 5.051066485761781E-308, 4.667681707073524E-308)]
    [TestCase("MEDIAN", 4.4082924100948987E-308, 4.4082924100948987E-308, 4.585914481285606E-308)]
    [TestCase("MEDIAN", 4.1072522158844046E-308, 4.3436991621181436E-308, 4.1072522158844046E-308)]
    [TestCase("SKEW", 0.8989462624905569, 8.425239392341757, 3.317275210478406, 0.6775342776164942)]
    [TestCase("SKEW", -0.1760612520782027, 4.191402531731543, 4.741776665523399, 2.2970597042802985, 6.428787106666475)]
    [TestCase("SKEW", 1.1632057315670374, 0.04970135721259364, 0.5285926133469039, 6.399995461728425, 2.7375193043638384)]
    [TestCase("SKEW", -0.4118893832306428, 258.82126956116525, -194.14550676225562, 114.46486184085373, -350.98612487750876, 55.62731934636056)]
    [TestCase("SKEW", 0.022467892167931252, 6.500498880052341, -7.131701968790635, -4.108956172149058, 16.162121253726973, -14.285978019839849, 7.537591254022802)]
    [TestCase("STANDARDIZE", 0, 9.54141771974806E-307, 0, 65.85747891050356)]
    [TestCase("STANDARDIZE", 0, 2.2250738585072014E-308, 0, 8.684494350556545)]
    [TestCase("STANDARDIZE", 0, 2.767984293329495E-308, 0, 164.40837438074578)]
    [TestCase("STANDARDIZE", 0, -1.0259496959643497E-306, 0, 76.5552728667184)]
    [TestCase("STANDARDIZE", 0, 1.0011073342782805E-306, 0, 48.358782970622386)]
    public void Function_has_the_digits_of_Excel(string function, double expected, params double[] arguments)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var addresses = arguments.Select((argument, i) => SetColumn(ws, i + 1, argument)).ToArray();
        Assert.AreEqual(expected, (double)ws.Evaluate($"{function}({string.Join(',', addresses)})"));
    }

    [TestCase("FORECAST", 0.246913578, "0.123456789", "2;4;6;8", "1;2;3;4")]
    [TestCase("FORECAST", 0.2712962940549995, "0.123456789", "2;4.1;5.9;8.05", "1;2;3;4")]
    [TestCase("FORECAST", 0.2496899844483914, "0.123456789", "10.5;-3.25;7.75;22;0.125", "0.5;1.75;2.25;5;3.125")]
    [TestCase("FORECAST", -0.8, "0.5", "3;7", "10;20")]
    [TestCase("FORECAST", 0.3262906119194738, "2.5", "0.1;0.2;0.30000000000000004;0.4;0.5;0.6", "3;1;4;1.5;9;2.6")]
    [TestCase("FORECAST", 0.20000000000000018, "3", "3;7", "10;20")]
    [TestCase("FORECAST", 49.650000000000006, "3", "100;75.5;50.25;24;-1.5", "1;2;3;4;5")]
    [TestCase("FORECAST", 27777697702.662994, "7.77777", "1;2;3", "5;5.0000000001;5.0000000002")]
    [TestCase("FORECAST", 2.111108, "7.77777", "3;7", "10;20")]
    [TestCase("FORECAST", 12.971730894064414, "7.77777", "3.1;-1.4;15.9;2.65;35.8;-9.79;32.3;8.46;26.4;33.8;3.27;9.5", "2.71;8.28;1.82;8.45;9.04;5.23;5.36;2.87;4.71;3.52;6.6;2.87")]
    [TestCase("SKEW", 0, "7.067388259113537E+72;-7.067388259113537E+72;1.5182020950560345E-32;-5.7402847643923556E-33;3.68672618525263E-33;-7.267046252882407E-34;-7.815497954153495E-31")]
    [TestCase("SKEW", 0, "5.814709794364855E+135;-5.814709794364855E+135;3.0585105940160147E+32;3.181168500324077E+30")]
    [TestCase("SKEW", 0, "3.99583814440447E+146;-3.99583814440447E+146;-6.765643783746456E+41;-7.863522300154898E+41")]
    [TestCase("SKEW", 9.795179433298819E-308, "8.148143905337944E+90;-8.148143905337944E+90;1.4762672324597055E-13;-1.849380874708312E-13;1.6631722336813134E-13;4.28407559529924E-12")]
    [TestCase("SKEW.P", 0, "2.305843009213694E+18;-2.305843009213694E+18;1.1370058959620792E-86;1.9124461204582995E-86")]
    [TestCase("SKEW.P", 0, "3.1521604957115583E+116;-3.1521604957115583E+116;686597503216.3594;-49301796092.90454")]
    [TestCase("SKEW.P", 0, "1.329227995784916E+36;-1.329227995784916E+36;-1.8073292754116296E-70")]
    [TestCase("AVEDEV", 28.423999999999996, "38.03;-40.14;-2.24;31.21;-10.71;-0.35", "-45.87;4.08;37.08;-20.48;14.95;-37.35;-32.83;-23.21;87.83")]
    [TestCase("CORREL", 0.6546536707079772, "1;2;3", "2;5;4")]
    [TestCase("CORREL", 0.6546536707079772, "1;2;4", "3;1;5")]
    [TestCase("CORREL", 3.204937810639273E-17, "1.5;1.1103585498967172E-16;-1.5", "1;2;1")]
    [TestCase("RSQ", 0.4285714285714285, "1;2;3", "2;5;4")]
    [TestCase("RSQ", 0.42857142857142866, "1;2;4", "3;1;5")]
    [TestCase("STEYX", 3.0065532674784767E-154, "1.4916681462400413E-154;2.983336292480083E-154;5.966672584960166E-154;0", "0;3;1;2")]
    [TestCase("TRIMMEAN", -8421958.58615392, "-8421958.586153919;-8421958.586153919;-8421958.586153919;-8421958.586153919", "0.875112006244901")]
    [TestCase("TRIMMEAN", -392.61288482232766, "-778.39904;320.53;-6.826729644655201;-778.39904;-778.39904;-6.826729644655201", "0.5")]
    [TestCase("Z.TEST", 0.8413414993737063, "-752483.2678054895;7.353738106891694;1.5631180032588372E-05", "0.3113560029931461")]
    [TestCase("Z.TEST", 0.058658387109575875, "204.27748372707242;568.244720828232", "101.25")]
    [TestCase("Z.TEST", 0.5, "0;0;0;2E-154", "0")]
    [TestCase("RSQ", 0.07660759897951502, "1;-1;0;0", "2.159671883533676;-2.159671883533676;7.497992418106705;-7.497992418106705")]
    public void Function_of_lists_has_the_digits_of_Excel(string function, double expected, params string[] lists)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var addresses = lists.Select((list, i) =>
        {
            var numbers = list.Split(';').Select(number => double.Parse(number, CultureInfo.InvariantCulture)).ToArray();
            return SetColumn(ws, i + 1, numbers);
        }).ToArray();
        Assert.AreEqual(expected, (double)ws.Evaluate($"{function}({string.Join(',', addresses)})"));
    }

    [Test]
    public void Geometric_mean_reads_a_leading_bit_for_a_very_small_number()
    {
        // The difference is 2^-1023. A cell cannot have this number.
        Assert.AreEqual(1.291822508659917E-154, (double)XLWorkbook.EvaluateExpr("GEOMEAN(1.5*2^-1022-2^-1022,1)"));
        Assert.AreEqual(1.379957819440557E-308, (double)XLWorkbook.EvaluateExpr("GEOMEAN(1.5*2^-1022-2^-1022,1.75*2^-1022-2^-1022)"));
    }

    [TestCase("GEOMEAN(IF(SEQUENCE(1501)=1,1,0.5))", 1.287961920723572)]
    [TestCase("GEOMEAN(IF(SEQUENCE(1100)<=77,1,0.5))", 0)]
    [TestCase("GEOMEAN(IF(SEQUENCE(1100)<=76,1,0.5))", 1)]
    [TestCase("GEOMEAN(IF(SEQUENCE(1100)<=38,1,0.25))", 0.5)]
    public void Geometric_mean_of_many_numbers_has_the_error_of_Excel(string formula, double expected)
    {
        // Excel has 11 bits for the exponent of the product. A smaller exponent gives a different number.
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("GEOMEAN(IF(SEQUENCE(1100)<=1061,0.25,IF(SEQUENCE(1100)=1062,0.5,1)))")] // Excel has an infinite number
    [TestCase("T.TEST({0,1},{1E154,1E154},2,1)")]
    // The errors below come from the steps, and they are not recorded.
    [TestCase("T.TEST({0,1E-150},{1E300,1E300},2,2)")]
    [TestCase("F.TEST({0,1E-80},{0,1E76})")]
    [TestCase("F.TEST({0,1E76},{0,1E-80})")]
    [TestCase("F.TEST({-1E77,0,1E77},{0,1.2E-77})")]
    public void Number_that_is_too_large_is_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Single_blank_cell_or_error_of_a_sample_is_before_the_other_checks(
        [Values("CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "F.TEST", "FTEST", "INTERCEPT", "PEARSON", "RSQ", "SLOPE", "STEYX",
            "SUMX2PY2", "SUMX2MY2", "SUMXMY2", "FORECAST", "FORECAST.LINEAR", "CHISQ.TEST", "CHITEST")] string name)
    {
        // The results are recorded in Excel. The cell A1 is blank, B1:B3 has numbers and C1:C2 has an error.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").InsertData(new[] { 2, 4, 8 });
        ws.Cell("C1").Value = XLError.NoValueAvailable;
        ws.Cell("C2").Value = 4;
        var firstArgument = name.StartsWith("FORECAST") ? "1," : string.Empty;
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate("A1,2"));
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate("B1:B3,A1"));
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate("A1,#N/A"));
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate("#N/A,A1"));
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate("C1,A1"));
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate("C1:C2,A1"));

        XLCellValue Evaluate(string arguments) => ws.Evaluate($"{name}({firstArgument}{arguments})");
    }

    [Test]
    public void Error_of_the_type_null_in_a_sample_is_a_number_error(
        [Values("SLOPE", "INTERCEPT", "STEYX", "FORECAST", "CHISQ.TEST", "F.TEST", "T.TEST")] string name, [Values(1, 2, 3)] int type)
    {
        // The results are recorded in Excel.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new XLCellValue[] { 1, 3, 7, XLError.NullValue });
        ws.Cell("B1").InsertData(new XLCellValue[] { 3, 6, 8, 10 });
        var arguments = name == "T.TEST" ? $"2,{type}" : string.Empty;
        var firstArgument = name == "FORECAST" ? "1," : string.Empty;
        Assert.AreEqual(XLError.NumberInvalid, Evaluate("A1:A4,B1:B4"));
        Assert.AreEqual(XLError.NumberInvalid, Evaluate("B1:B4,A1:A4"));

        XLCellValue Evaluate(string samples) => ws.Evaluate($"{name}({firstArgument}{samples}{(arguments.Length > 0 ? "," : "")}{arguments})");
    }

    [TestCase("CHISQ.TEST({1;\"a\"},{\"b\";2})", 1)]
    [TestCase("SUMX2MY2({1;\"a\"},{\"b\";2})", 0)]
    [TestCase("T.TEST({0,1},{4E153,4E153},2,2)", 0)]
    public void Test_without_a_pair_or_with_a_small_probability_has_a_number(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("TRIMMEAN(A1:A2,2)", XLError.NoValueAvailable)]
    [TestCase("Z.TEST(#DIV/0!,#N/A)", XLError.DivisionByZero)]
    [TestCase("Z.TEST(#N/A,2,#DIV/0!)", XLError.NoValueAvailable)]
    [TestCase("Z.TEST(A1:A2,#DIV/0!)", XLError.DivisionByZero)]
    [TestCase("F.TEST((B1:B3,C1:C3),B1:B3)", XLError.IncompatibleValue)]
    [TestCase("T.TEST((B1:B3,C1:C3),B1:B3,2,3)", XLError.IncompatibleValue)]
    public void Order_of_the_errors_is_the_order_of_Excel(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = XLError.NoValueAvailable;
        ws.Cell("B1").InsertData(new[] { 1, 2, 4 });
        ws.Cell("C1").InsertData(new[] { 1, 2, 4 });
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [Test]
    public void T_test_examines_a_single_value_before_the_tails([Values("T.TEST", "TTEST")] string name, [Values(1, 2, 3)] int type)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Value = 3;
        ws.Cell("B2").Value = XLError.NoValueAvailable;
        Assert.AreEqual(XLError.NumberInvalid, Evaluate($"1,2,0,{type}"));
        Assert.AreEqual(XLError.DivisionByZero, Evaluate($"1,2,1,{type}"));
        Assert.AreEqual(XLError.IncompatibleValue, Evaluate($"A1,2,0,{type}"));
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate($"B2,2,0,{type}"));
        Assert.AreEqual(XLError.NumberInvalid, Evaluate($"B1:B2,2,0,{type}"));
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate("1,2,0,#N/A"));
        Assert.AreEqual(XLError.NoValueAvailable, Evaluate("1,2,#N/A,0"));

        XLCellValue Evaluate(string arguments) => ws.Evaluate($"{name}({arguments})");
    }

    [Test]
    public void Geometric_mean_accepts_a_product_that_is_too_large()
    {
        // The last digit of Excel is different.
        var result = (double)XLWorkbook.EvaluateExpr("GEOMEAN(IF(SEQUENCE(1025)=1,1,2))");
        Assert.That(result, Is.EqualTo(1.9986479748954993).Within(1).Ulps);
    }

    // Excel returns the error of the last number with an error.
    [TestCase("HARMEAN(0,1.5*2^-1022-2^-1022)", XLError.DivisionByZero)]
    [TestCase("HARMEAN(-1,2,1.5*2^-1022-2^-1022,3)", XLError.DivisionByZero)]
    [TestCase("HARMEAN(1.5*2^-1022-2^-1022,0)", XLError.NumberInvalid)]
    [TestCase("HARMEAN(1.5*2^-1022-2^-1022,2,-1,3)", XLError.NumberInvalid)]
    [TestCase("HARMEAN(1.5*2^-1022-2^-1022,2^-1022,2^-1022,2^-1022,2^-1022)", XLError.NumberInvalid)]
    [TestCase("HARMEAN(1.5*2^-1022-2^-1022)", XLError.DivisionByZero)]
    [TestCase("FORECAST(1,\"hello\",2)", XLError.DivisionByZero)]
    [TestCase("T.TEST(\"abc\",{2;3;5;6},2,2)", XLError.DivisionByZero)] // A sample ignores a text
    [TestCase("T.TEST(\"\",{2;3;5;6},2,2)", XLError.DivisionByZero)]
    [TestCase("F.TEST(\"abc\",{2,3,4})", XLError.DivisionByZero)]
    [TestCase("F.TEST({1,2,3},\"\")", XLError.DivisionByZero)]
    [TestCase("T.TEST({-6E153,6E153},{6E153,-6E153},2,1)", XLError.NumberInvalid)]
    [TestCase("T.TEST({\"a\"},{1E308,-1E308},2,2)", XLError.DivisionByZero)]
    [TestCase("T.TEST({1E308,-1E308},{\"a\"},2,3)", XLError.DivisionByZero)]
    [TestCase("STANDARDIZE(1,0,1.5*2^-1022-2^-1022)", XLError.DivisionByZero)]
    [TestCase("T.TEST({-9.727E+76,9.727E+76},{-9.727E+76,9.727E+76},2,3)", XLError.DivisionByZero)]
    [TestCase("T.TEST({-9.727E+76,9.727E+76},{9.727E+76,-8.727E+76},2,3)", XLError.NumberInvalid)]
    public void Function_has_the_error_of_Excel(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    /// <summary>
    /// A number in a formula has only 15 digits, so the arguments are in cells.
    /// </summary>
    private static string SetColumn(IXLWorksheet ws, int column, params double[] numbers)
    {
        for (var i = 0; i < numbers.Length; i++)
            ws.Cell(i + 1, column).Value = numbers[i];

        return ws.Range(1, column, numbers.Length, column).RangeAddress.ToString();
    }
}
