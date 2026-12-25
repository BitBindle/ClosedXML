using System;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("20")]
public class SpecialFunctionsTests
{
    // The expected values have 16 digits. They are calculated with a library for numbers with 60 digits (mpmath).
    [TestCase(0.5, 1e-09, 3.568248231116126e-5, 0.9999643175176888)]
    [TestCase(0.5, 3, 0.9856941215645704, 0.01430587843542964)]
    [TestCase(0.001, 5, 0.9999988490186603, 1.150981339730861e-6)]
    [TestCase(2.5, 60, 1, 3.138579772755296e-24)]
    [TestCase(30, 3, 4.277047721426897e-20, 1)]
    [TestCase(30, 31, 0.5953478209656109, 0.4046521790343891)]
    [TestCase(30, 200, 1, 9.818469937150794e-52)]
    [TestCase(700.5, 400, 3.836499432420545e-42, 1)]
    [TestCase(1e4, 10500, 0.9999995724127545, 4.275872455059647e-7)]
    [TestCase(1e6, 998000, 0.0226961140067368, 0.9773038859932632)]
    [TestCase(3, 0, 0, 1)]
    [TestCase(3, double.PositiveInfinity, 1, 0)]
    public void IncompleteGamma_has_accurate_tails(double a, double x, double lower, double upper)
    {
        var actual = SpecialFunctions.IncompleteGamma(a, x);
        Assert.AreEqual(lower, actual.Lower, lower * 1e-12);
        Assert.AreEqual(upper, actual.Upper, upper * 1e-12);
    }

    [TestCase(0.5, 0.5, 0.001, 0.02013504163337749, 0.9798649583666225)]
    [TestCase(0.5, 0.5, 0.75, 0.6666666666666667, 0.3333333333333333)]
    [TestCase(2, 0.001, 0.5, 0.0001932534630522518, 0.9998067465369477)]
    [TestCase(0.001, 2, 0.5, 0.9998067465369477, 0.0001932534630522518)]
    [TestCase(3, 1000, 0.0001, 0.0001551284533385955, 0.9998448715466614)]
    [TestCase(3, 1000, 0.05, 1, 6.891276173250969e-20)]
    [TestCase(250, 0.5, 0.9, 4.030874847254966e-13, 0.9999999999995969)]
    [TestCase(1e4, 2e4, 0.32, 4.077371734973719e-7, 0.9999995922628265)]
    [TestCase(1e4, 2e4, 0.36, 1, 1.851033931264772e-22)]
    [TestCase(40, 7, 0.2, 2.801584221560607e-22, 1)]
    [TestCase(40, 7, 0, 0, 1)]
    [TestCase(40, 7, 1, 1, 0)]
    [TestCase(1e15, 1e15, 0.5, 0.5, 0.5)]
    public void IncompleteBeta_has_accurate_tails(double a, double b, double x, double lower, double upper)
    {
        var actual = SpecialFunctions.IncompleteBeta(a, b, x, 1 - x);
        Assert.AreEqual(lower, actual.Lower, lower * 1e-12);
        Assert.AreEqual(upper, actual.Upper, upper * 1e-12);
    }

    [TestCase(1e-20, 1e-20)]
    [TestCase(-1e-20, -1e-20)]
    [TestCase(1e-5, 1.0000050000166668e-5)]
    [TestCase(0.5, 0.64872127070012815)]
    [TestCase(-0.5, -0.39346934028736658)]
    [TestCase(-800, -1)]
    [TestCase(5, 147.4131591025766)]
    public void ExpMinusOne_is_accurate(double x, double expected)
    {
        Assert.AreEqual(expected, SpecialFunctions.ExpMinusOne(x), Math.Abs(expected) * 5e-16);
    }

    [Test]
    public void Gamma_is_infinite_or_undefined_at_poles()
    {
        Assert.AreEqual(double.NaN, SpecialFunctions.Gamma(0));
        Assert.AreEqual(double.NaN, SpecialFunctions.Gamma(-3));
        Assert.AreEqual(double.PositiveInfinity, SpecialFunctions.Gamma(200));
    }

    [Test]
    public void LogBeta_is_symmetric()
    {
        // The value of 1/6 is the beta function at 2 and 2.
        Assert.AreEqual(-Math.Log(6), SpecialFunctions.LogBeta(2, 2), 1e-15);
        Assert.AreEqual(SpecialFunctions.LogBeta(0.5, 1e8), SpecialFunctions.LogBeta(1e8, 0.5));
    }

    [Test]
    public void Inverse_function_finishes_for_extreme_parameters()
    {
        foreach (var a in new[] { 1e-320, 1e-10, 0.3, 1e6, 1e12, 1e300 })
        {
            foreach (var probability in new[] { 0, double.Epsilon, 1e-300, 0.5, 1 - 1e-16, 1 })
            {
                foreach (var isUpper in new[] { true, false })
                {
                    var gamma = SpecialFunctions.InverseIncompleteGamma(a, probability, isUpper);
                    Assert.IsTrue(gamma >= 0, $"{a}, {probability}, {isUpper}");
                    foreach (var b in new[] { 1e-10, 2, 1e9 })
                    {
                        // The result is not a number if no result is found.
                        var beta = SpecialFunctions.InverseIncompleteBeta(a, b, probability, isUpper);
                        Assert.IsFalse(beta < 0, $"{a}, {b}, {probability}, {isUpper}");
                    }
                }
            }
        }
    }
}
