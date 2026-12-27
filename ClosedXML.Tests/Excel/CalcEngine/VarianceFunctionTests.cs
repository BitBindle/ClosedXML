using System;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the last digits of the variance and of the standard deviation. The expected values are results of Excel.
/// </summary>
[TestFixture]
[Issue("381")]
public class VarianceFunctionTests
{
    [TestCase("STDEV", 1.589772035390775, 8.84063020705693, 5.99611325573896, 8.648683829517811)]
    [TestCase("STDEV", 4.115215018683406, 11.073503117150548, 5.253710225647032)]
    [TestCase("STDEV", 8.420891426827447, 25.78505704048202, 13.876118177391312)]
    [TestCase("STDEV", 82.9325988238899, 128.20482034418194, 1.259081873276629E-07, 155.2401680396613)]
    [TestCase("STDEV.P", 24429.555335490364, 103555.65794629446, 59410.92431431748, 116469.6620756526)]
    [TestCase("STDEV.P", 20292950.303352, 61569685.03895192, 20983784.432247903)]
    [TestCase("STDEV.P", 435.2339141197524, 344, 606, 727, -207, -366)]
    [TestCase("STDEV.P", 245.0430456503033, 583.7919281149827, 93.70583681437621)]
    [TestCase("STDEV.S", 7.657116637452538, 65.4307151094731, 62.48165862412837, 50.941902215566806)]
    [TestCase("STDEV.S", 1.3768979528050551, 3.6871753704912975, 2.5197155613968056, 1.5323572060243185, 4.696513314314071)]
    [TestCase("STDEV.S", 4.649002836510663, 9.863587885663923, 1.409260233462936, 8.98798191876485)]
    [TestCase("STDEV.S", 2662138.8222040525, -4367803.841333052, 198711.24514392667, -4455443.659810489)]
    [TestCase("STDEVA", 1.894494280250127, 3.604365792295983, 6.2835852972639685)]
    [TestCase("STDEVA", 197460.77759443835, 488712.2319545543, 254575.78517022755, 96221.84300557115)]
    [TestCase("STDEVA", 576.2814705795539, -16, -875, 220)]
    [TestCase("STDEVA", 214.3113000598273, -486, -58, -292)]
    [TestCase("STDEVP", 2664.8086585766073, -14735.179115374518, -9405.561798221297)]
    [TestCase("STDEVP", 6.976242604161815, 17.665837085462268, 26.228398553124222, 18.99227767245876, 8.505742402634912, 7.571367430207065)]
    [TestCase("STDEVP", 412.5209758976573, -182, 819, 199)]
    [TestCase("STDEVP", 684879.3805175557, 1369762.3819635562, 3.6209284447826606)]
    [TestCase("STDEVPA", 2.0959557023237085, -7.778069635136507, -3.586158230489094)]
    [TestCase("STDEVPA", 8.164965809277259E149, 1E150, -1E150, 1)]
    [TestCase("STDEVPA", 567.7078696662197, 1138.7504230469842, 3.334683714544455)]
    [TestCase("STDEVPA", 3.9525304332014737, 8.131309912234496, 0.22624904583154704)]
    [TestCase("VAR", 41443758295.07759, -380607.07187012787, -92705.15004577595)]
    [TestCase("VAR", 82334.33333333331, 797, 224, 538)]
    [TestCase("VAR", 25514.333333333336, -79, -350, -68)]
    [TestCase("VAR", 1138114.3333333333, -866, 933, -960)]
    [TestCase("VAR.P", 2.946265057870758, 7.497643865692731, 4.1953698163771795, 8.100266441753542)]
    [TestCase("VAR.P", 61705699284.07867, 1.1255510820816752E-05, 526949.377905906, 0.00017295055591848407)]
    [TestCase("VAR.P", 855784564942215.5, -11528585.985744704, 7847517.205756412, 39245060.01283507, -28889304.473322008, 48047576.054592654)]
    [TestCase("VAR.P", 170016.88888888888, -247, 647, -207)]
    [TestCase("VAR.S", 0.01666666666666668, 0.1, 0.2, 0.3, 0.4)]
    [TestCase("VAR.S", 156867060987.52728, 560123.8774298052, 4.138467630555896)]
    [TestCase("VAR.S", 63068941.65965472, 11231.112292291955, 1.229612652099532E-07)]
    [TestCase("VAR.S", 30754.959105936483, 306.7017087538267, 5.979221884976258, 0.009512733645111005)]
    [TestCase("VARA", 39.552749361726, 20.873160175567563, 29.767287379709167)]
    [TestCase("VARA", 0.01666666666666668, 0.1, 0.2, 0.3, 0.4)]
    [TestCase("VARA", 5.585618668258078, 8.02933226976924, 4.686992170898966)]
    [TestCase("VARA", 89191297473534690, 422353637.30773026, 4.92346834836999E-07)]
    [TestCase("VARP", 0.11258416939482253, 1.73463866381733, 1.96165958570309, 1.1640622238139176)]
    [TestCase("VARP", 116294.88888888889, 84, -509, -722)]
    [TestCase("VARP", 461690.8888888889, -772, 828, -369)]
    [TestCase("VARP", 230881.44, 430, -990, -30, 70, -383)]
    [TestCase("VARPA", 0.12389495393401931, 0.0037871405718359653, 0.7077614410516738)]
    [TestCase("VARPA", 2136170268856877.2, 302.97025137379404, 292.0630640820732, 20970.37123821301, 106744753.18037118)]
    [TestCase("VARPA", 7.925525222330499, -2.0638941268040436, -7.694355998562167)]
    [TestCase("VARPA", 0.0008397590952613225, 1.0243676258069616E-08, 0.0579572046292337)]
    // The square of the smaller numbers is 0.
    [TestCase("VAR.S", 0, 1.4E-154, -1.4E-154)]
    [TestCase("VAR.S", 2.6666666666666666E-308, 2E-154, -2E-154, 1.4E-154, -1.4E-154)]
    [TestCase("VAR.P", 0, 2E-154, -2E-154, 1.4E-154, -1.4E-154)]
    // The mean of equal numbers.
    [TestCase("VAR.S", 0, 5, 5, 5)]
    [TestCase("STDEV.P", 0, 0, 0)]
    public void Last_digits_are_the_digits_of_Excel(string function, double expected, params double[] numbers)
    {
        Assert.AreEqual(expected, Evaluate(function, numbers));
    }

    // Excel calculates the square of a single number before it counts the numbers.
    [TestCase("STDEV", XLError.DivisionByZero, 1.3407807929942596E154)]
    [TestCase("STDEV", XLError.NumberInvalid, 1.3407807929942597E154)]
    [TestCase("VAR.S", XLError.DivisionByZero, 1.3407807929942596E154)]
    [TestCase("VAR.S", XLError.NumberInvalid, -2E154)]
    [TestCase("VARA", XLError.NumberInvalid, 1.7976931348623157E308)]
    public void Single_number_has_the_error_of_Excel(string function, XLError expected, double number)
    {
        Assert.AreEqual(expected, Evaluate(function, [number]));
    }

    [Test]
    public void Variance_without_numbers_is_an_error()
    {
        Assert.AreEqual(XLError.DivisionByZero, Evaluate("VAR.P", []));
    }

    [Test]
    public void Subtotal_has_the_digits_of_the_variance()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 0.1, 0.2, 0.3, 0.4 });
        Assert.AreEqual(0.01666666666666668, ws.Evaluate("VAR.S(A1:A4)"));
        Assert.AreEqual(0.01666666666666668, ws.Evaluate("SUBTOTAL(10,A1:A4)"));
        Assert.AreEqual(0.01666666666666668, ws.Evaluate("AGGREGATE(10,0,A1:A4)"));
    }

    private static XLCellValue Evaluate(string function, double[] numbers)
    {
        // A constant in a formula has only 15 digits, so the numbers are in cells.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(numbers);
        return ws.Evaluate($"{function}(A1:A{Math.Max(1, numbers.Length)})");
    }
}
