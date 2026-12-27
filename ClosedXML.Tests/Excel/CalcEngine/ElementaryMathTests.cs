using System;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("339")]
public class ElementaryMathTests
{
    // The recorded results of Excel for Windows in the repository DnaCalc/dnacalc.
    [TestCase("ACOS", 0.7227342478134147, 0.7500000000000006)]
    [TestCase("ACOS", 1.5766577783636966, -0.0058614180055858)]
    [TestCase("ACOS", 1.5707963267948966, -1.1102230246251562E-16)]
    [TestCase("ACOS", 2.75253131191125, -0.9252655193653346)]
    [TestCase("ASIN", -0.6380302661727877, -0.5956143687226679)]
    [TestCase("ASIN", 0.9436535239645188, 0.80970751056214)]
    [TestCase("ASIN", 0.3103814884790586, 0.30542191852164435)]
    [TestCase("SINH", -6.427140596896425E-16, -6.427140596896424E-16)]
    [TestCase("SINH", 0.013410296527662909, 0.013409894617721019)]
    [TestCase("SINH", -0.25261231680817, -0.25000000000000167)]
    [TestCase("SINH", -43772.13021268078, -11.379899778018284)]
    [TestCase("SINH", XLError.NumberInvalid, 710.4758600739435)]
    [TestCase("COSH", 1.1260602979897454, 0.49698560328381713)]
    [TestCase("COSH", XLError.NumberInvalid, -709.7827128933891)]
    [TestCase("TANH", -0.010556797650546046, -0.01055718984764642)]
    [TestCase("TANH", -0.9152422743765009, -1.5589012538709532)]
    [TestCase("TANH", 0.9825793749629318, 2.3672495696552227)]
    [TestCase("TANH", 1d, 800)]
    [TestCase("TANH", -1d, -800)]
    [TestCase("TANH", 0, -2.781342323134E-309)]
    [TestCase("TANH", 2.2250738585072014E-308, 2.2250738585072014E-308)]
    [TestCase("COTH", 4.49423283715579E+307, 2.2250738585072014E-308)]
    [TestCase("COTH", -1.0144836069001038, -2.467550357898035)]
    [TestCase("COTH", 2.599462646428068, 0.40555842129273767)]
    [TestCase("COTH", 1.3130352854993288, 1.000000000000003)]
    [TestCase("COTH", -1d, -800)]
    [TestCase("SECH", 1.9879070954381218E-256, -589.4678486125703)]
    [TestCase("SECH", 0.9104450969118629, 0.4399825018288084)]
    [TestCase("SECH", 0d, 709.9616837415343)]
    [TestCase("CSCH", 1.1698488389161477, 0.7748989978565897)]
    [TestCase("CSCH", 0d, -709.7827128933924)]
    [TestCase("CSCH", -4.12230724487918E-09, -19.9999999999995)]
    [TestCase("ASINH", 0d, -1.2545568233790006E-29)] // A small number has a square of zero, so the result is the logarithm of 1
    [TestCase("ASINH", XLError.NumberInvalid, -1.921747975050732E+263)]
    [TestCase("ATANH", -0.0003355422431635524, -0.0003355422305707511)]
    [TestCase("ATANH", -0.0001028801462339665, -0.00010288014587099422)]
    [TestCase("ATANH", 0.0013530128314845123, 0.0013530120058569042)]
    [TestCase("ATANH", 0.07048527293041874, 0.0703687767411924)]
    [TestCase("ACOTH", -0.27770811149141833, -3.6929999999998873)]
    [TestCase("ACOTH", -0.016152425464338732, -61.9155907974834)]
    [TestCase("ACOTH", -0.2774214096240642, -3.6966272499848865)]
    [TestCase("ACOTH", XLError.NumberInvalid, 1)]
    [TestCase("ACOT", 0d, 4.5E307)]
    [TestCase("LOG", 2.9999999999999996, 1000, 10)]
    [TestCase("LOG", 0.25120772946860337, 1.0000000000000115, 1.000000000000046)]
    [TestCase("LOG", -307.07052069430574, 8.501181837508149E-308, 10)]
    [TestCase("LOG", -217.56034620719242, 2.7520339855545755E-218, 10)]
    [TestCase("LOG", 3d, 1000)]
    [TestCase("LOG", XLError.DivisionByZero, 10, 1)]
    [TestCase("LOG10", 0.2095657328966925, 1.620189200035615)]
    [TestCase("LOG10", -0.9401827740458889, 0.11476705195025083)]
    [TestCase("SQRT", 1.0000000000000009, 1.0000000000000016)]
    [TestCase("SQRT", 1.491668146240042E-154, 2.225073858507203E-308)]
    [TestCase("COMBIN", 7.002994251619883E+64, 251, 177)]
    [TestCase("COMBIN", 38567099.99999999, 33, 9)]
    [TestCase("COMBIN", XLError.NumberInvalid, 2147483647, 1)]
    [TestCase("COMBINA", 4.093130438775144E+66, 101, 128)]
    [TestCase("COMBINA", 12638413787.999998, 7, 141)]
    [TestCase("COMBINA", 1d, 0, 0)]
    [TestCase("COMBINA", XLError.NumberInvalid, 2, -0.5)]
    [TestCase("PERMUT", 1.4851032328196069E+32, 70.47598725201168, 18.50429612968514)]
    [TestCase("PERMUT", 5.921505834325785E+91, 2519, 27)]
    [TestCase("PERMUT", 1d, 0, 0)]
    [TestCase("PERMUT", XLError.NumberInvalid, -0.5, 0)]
    [TestCase("PERMUTATIONA", 1.3817869688151116E+176, 5, 252)]
    [TestCase("PERMUTATIONA", 1.5824245182886882E+270, 54997.33251046172, 57.71141891597568)]
    [TestCase("PERMUTATIONA", 1.0000000000000001E+126, 10, 126)]
    [TestCase("PERMUTATIONA", XLError.NumberInvalid, -0.9999999999999967, 2)]
    [TestCase("FACTDOUBLE", 4.5182909772642765E+177, 191.26034743984283)]
    [TestCase("FACTDOUBLE", 6.17928225426283E+63, 84.08276504211834)]
    [TestCase("MROUND", 2.4560670570890527E-134, 2.456067057089052E-134, 8.8171856318879E-150)]
    [TestCase("MULTINOMIAL", 9.999999999999998, 2, 3)]
    [TestCase("MULTINOMIAL", 1259.999999999999, 2, 3, 4)]
    [TestCase("MULTINOMIAL", XLError.NumberInvalid, 170, 1)]
    [TestCase("POWER", 1.0000000000000001E+126, 10, 126)]
    [TestCase("POWER", 1.0000009536747712, 0.9999999999999998, -4294967296.25)]
    [TestCase("POWER", 0.47236655021487317, 0.9999999997671694, 3221225471)]
    [TestCase("POWER", 0d, -10, -573)]
    [TestCase("POWER", 0d, 0, 32766.5)]
    [TestCase("POWER", 0d, 0, 1E20)]
    [TestCase("EXP", 8.218407461554972E+307, 709)]
    [TestCase("EXP", XLError.NumberInvalid, 710)]
    [TestCase("SIN", 0.9033290432589173, 685.9946666095414)]
    [TestCase("SIN", 0.9999995822540504, 122606121.2492693)]
    [TestCase("COS", -0.011050847372216689, 149.21459997320676)]
    [TestCase("COS", 0.545449582533529, 88292255.13722742)]
    [TestCase("TAN", 1.2877273312149748, 707.7688582393143)]
    [TestCase("IMLOG10", "-3.4262425651041", 0.00037476362825309925)]
    [TestCase("IMLOG10", "0.627502427505735+1.36437635384184i", -4.241333546135849)]
    public void Function_has_the_digits_of_excel(string function, object expected, params double[] arguments)
    {
        // A number in the text of a formula can lose digits.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(arguments);
        var cells = Enumerable.Range(1, arguments.Length).Select(row => $"A{row}");
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate($"{function}({string.Join(",", cells)})"));
    }

    // DnaCalc has these rules of Excel, but no recorded result for these numbers.
    [TestCase("POWER(0.1,1E308)", XLError.NumberInvalid)]
    [TestCase("POWER(0.1,-1E308)", 0d)]
    [TestCase("POWER(10,1E308)", XLError.NumberInvalid)]
    [TestCase("ATAN2(1E-200,1E109)", XLError.NumberInvalid)]
    [TestCase("ATAN2(-1E-200,-1E109)", XLError.NumberInvalid)]
    [TestCase("EXP(1E300)", XLError.NumberInvalid)]
    [TestCase("EXP(-1E300)", 0d)]
    public void Function_accepts_an_intermediate_result_that_is_too_large(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase(-1E-20)]
    [TestCase(-800)]
    public void Result_is_not_a_negative_zero(double number)
    {
        Assert.AreEqual(0, BitConverter.DoubleToInt64Bits(number > -1 ? ElementaryMath.Asinh(number) : (double)XLWorkbook.EvaluateExpr($"CSCH({number})")));
    }

    [Test]
    public void Logarithm_and_angle_are_near_the_functions_of_the_platform()
    {
        for (var x = 1e-300; x < 1e300; x *= 1.37e3)
        {
            Assert.That(ElementaryMath.Log(x), Is.EqualTo(Math.Log(x)).Within(1).Ulps);
            Assert.That(ElementaryMath.Log10(x), Is.EqualTo(Math.Log10(x)).Within(2).Ulps);
            Assert.That(ElementaryMath.Atan(x), Is.EqualTo(Math.Atan(x)).Within(1).Ulps);
        }
    }

    [TestCase(double.PositiveInfinity, double.PositiveInfinity)]
    [TestCase(0, double.NegativeInfinity)]
    [TestCase(-1, double.NaN)]
    [TestCase(double.NaN, double.NaN)]
    public void Logarithm_accepts_a_number_without_digits(double number, double expected)
    {
        Assert.AreEqual(expected, ElementaryMath.Log(number));
        Assert.AreEqual(expected, ElementaryMath.Log10(number));
    }

    [Test]
    public void Angle_accepts_a_number_that_is_not_finite()
    {
        Assert.AreEqual(Math.PI / 2, ElementaryMath.Atan(double.PositiveInfinity));
        Assert.AreEqual(double.NaN, ElementaryMath.Atan(double.NaN));
    }
}
