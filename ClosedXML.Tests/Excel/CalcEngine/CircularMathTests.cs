using System;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("339")]
public class CircularMathTests
{
    // Excel for Windows has pi with 64 bits. The results are from Excel 365 in the repository DnaCalc/dnacalc.
    [TestCase("SIN", 65319.68442112126, -0.30508941353549895)]
    [TestCase("SIN", 10051222.531623278, -0.9999999881718938)]
    [TestCase("SIN", 42906022.06454874, 0.00010769336238196847)]
    [TestCase("SIN", 81750813.05747373, -0.0007639958180486729)]
    [TestCase("SIN", -667.1506845977168, -0.90570591745672)]
    [TestCase("SIN", -737.9421619599395, -0.32603999931526734)]
    [TestCase("COS", 32841.128628228835, 0.47047052670505796)]
    [TestCase("COS", 79963336.37281308, 0.0009226889581605571)]
    [TestCase("COS", 21098425.74594056, -0.006762232898045024)]
    [TestCase("COS", 482039.6438225036, 0.9987622760188102)]
    [TestCase("COS", 149.21460183599268, -0.011048984700021882)]
    [TestCase("COS", -12889.228170310545, -0.7475122677040177)]
    [TestCase("TAN", 65319.68442112126, -0.32036313928070387)]
    [TestCase("TAN", 9034134.87355787, 5.561564341806562)]
    [TestCase("TAN", 42906022.06454874, -0.00010769336300647476)]
    [TestCase("TAN", 81343728.62285979, -0.0009184274325275527)]
    [TestCase("TAN", -679.5820414071893, -1.5506740648675197)]
    [TestCase("TAN", -743.8030156150852, 0.9399305010766027)]
    [TestCase("COT", 41858.327589313056, -3.869037323576968)]
    [TestCase("COT", 15711967.227906307, -0.00012034082209221561)]
    [TestCase("COT", 69021294.8257204, -0.0007317411368099676)]
    [TestCase("COT", 134217727, 0.3068937771086555)]
    [TestCase("COT", -643.5088987294399, 1.756317510521957)]
    [TestCase("COT", -717.8741654514041, 0.020246872095504357)]
    [TestCase("SEC", 32841.128628228835, 2.125531660832196)]
    [TestCase("SEC", 13215028.393318785, 1.1934834554648666)]
    [TestCase("SEC", 68756832.41331388, -1988.325968206652)]
    [TestCase("SEC", 134217727, -3.408451008539125)]
    [TestCase("SEC", -629.3813815055263, 2.055992071697401)]
    [TestCase("SEC", -687.8041899469133, -1.0213022285055757)]
    [TestCase("CSC", 37926.53081612203, 1.0631861965377043)]
    [TestCase("CSC", 12583843.814067593, -3.0102710071327166)]
    [TestCase("CSC", 65271290.34256938, -25639.3505237075)]
    [TestCase("CSC", 130385420.94274253, 1.0000004742659503)]
    [TestCase("CSC", -629.1871248678499, -1.3098921109670578)]
    [TestCase("CSC", -715.3081747518746, 1.208205194509919)]
    [TestCase("COS", 1.2004841280729936E-08, 1)] // The nearest number is 1-2^-53
    [TestCase("TAN", -1.3611177655223367E-08, -1.3611177655223369E-08)]
    [TestCase("SIN", 0, 0)]
    [TestCase("SIN", Math.PI, 1.2251484549086199E-16)] // Excel for Mac has 1.2246467991473532E-16
    public void Function_has_the_result_of_excel(string function, double angle, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = angle;
        Assert.AreEqual(expected, ws.Evaluate($"{function}(A1)").GetNumber());
    }

    [Test]
    public void Small_angle_has_the_result_of_the_usual_pi()
    {
        // The two values of pi are different only after the first quarter of a circle.
        for (var angle = -0.78; angle <= 0.78; angle += 0.0103)
        {
            Assert.That(CircularMath.Sin(angle), Is.EqualTo(Math.Sin(angle)).Within(1).Ulps);
            Assert.That(CircularMath.Cos(angle), Is.EqualTo(Math.Cos(angle)).Within(1).Ulps);
            Assert.That(CircularMath.Tan(angle), Is.EqualTo(Math.Tan(angle)).Within(1).Ulps);
        }
    }

    [Test]
    public void Angle_that_is_not_finite_has_no_result()
    {
        Assert.AreEqual((double.NaN, double.NaN), CircularMath.SinCos(double.PositiveInfinity));
        Assert.AreEqual(double.NaN, CircularMath.Tan(double.NaN));
    }
}
