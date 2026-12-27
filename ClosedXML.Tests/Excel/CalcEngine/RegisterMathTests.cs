using System;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("390")]
public class RegisterMathTests
{
    [Test]
    public void Sum_near_the_middle_goes_to_the_even_number()
    {
        // The last bit of the first number is 1. The middle between it and the next number is 2^-53 larger.
        var odd = Math.BitIncrement(1.0);
        var middle = Math.ScaleB(1, -53);
        var even = Math.BitIncrement(odd);

        // The first rounding has the last bit 2^-63. A half of it goes to the middle, which is the even number.
        var near = middle - Math.ScaleB(1, -64);
        var far = middle - Math.ScaleB(1, -63);
        Assert.AreEqual(odd, odd + near);
        Assert.AreEqual(even, RegisterMath.Add(odd, near));
        Assert.AreEqual(odd, RegisterMath.Add(odd, far));
        Assert.AreEqual(-even, RegisterMath.Add(-odd, -near));
        Assert.AreEqual(1, RegisterMath.Subtract(odd, near));
        Assert.AreEqual(odd, RegisterMath.Subtract(odd, far));
    }

    [Test]
    public void Other_operations_have_the_same_two_roundings()
    {
        // The results are from a calculation with whole numbers of any size.
        Assert.AreEqual(296.0389610389611, 69.28571428571429 * 4.2727272727272725);
        Assert.AreEqual(296.038961038961, RegisterMath.Multiply(69.28571428571429, 4.2727272727272725));
        Assert.AreEqual(49.59428571428571, 112.71428571428571 / 2.272727272727273);
        Assert.AreEqual(49.594285714285704, RegisterMath.Divide(112.71428571428571, 2.272727272727273));
        Assert.AreEqual(49.34571916590131, Math.Sqrt(2435));
        Assert.AreEqual(49.345719165901315, RegisterMath.Sqrt(2435));
    }

    [Test]
    public void Logarithm_and_exponential_of_a_small_number_are_exact()
    {
        Assert.AreEqual(0, RegisterMath.LogOnePlus(1E-310));
        Assert.That(RegisterMath.LogOnePlus(4E-16), Is.EqualTo(4E-16 - 8E-32).Within(1).Ulps);
        Assert.That(RegisterMath.LogOnePlus(0.1), Is.EqualTo(0.09531017980432486).Within(1).Ulps);
        Assert.That(RegisterMath.LogOnePlus(-0.1), Is.EqualTo(-0.10536051565782631).Within(1).Ulps);
        Assert.That(RegisterMath.LogOnePlus(1), Is.EqualTo(0.6931471805599453).Within(1).Ulps);
        Assert.AreEqual(1E-17, RegisterMath.ExpMinusOne(1E-17));
        Assert.That(RegisterMath.ExpMinusOne(0.1), Is.EqualTo(0.10517091807564763).Within(1).Ulps);
        Assert.That(RegisterMath.ExpMinusOne(2), Is.EqualTo(6.38905609893065).Within(1).Ulps);
    }

    [TestCase(0.02620790378025764, 1.0265543508192714)]
    [TestCase(0.529, 1.697234225493002)]
    [TestCase(2.1651, 8.715473420617386)]
    [TestCase(1E-9, 1.000000001)]
    [TestCase(-0.7, 0.4965853037914095)]
    [TestCase(-650.5, 3.1005555878346677E-283)]
    [TestCase(-708.3964185322637, 2.2250738585080215E-308)]
    public void Exponential_has_the_rounding_errors_of_the_register(double number, double expected)
    {
        // The results are from a calculation with whole numbers of any size.
        Assert.AreEqual(expected, RegisterMath.Exp(number));
    }

    [Test]
    public void Small_result_has_the_same_rounding_as_a_large_one()
    {
        // The error of a small result is a subnormal number, so it does not have enough bits.
        const int exponent = -1020;
        var random = new Random(1);
        for (var i = 0; i < 10_000; i++)
        {
            var x = 1 + random.NextDouble();
            var y = 1 + random.NextDouble();
            Assert.AreEqual(Math.ScaleB(RegisterMath.Multiply(x, y), exponent), RegisterMath.Multiply(Math.ScaleB(x, exponent), y));
            Assert.AreEqual(Math.ScaleB(RegisterMath.Divide(x, y), exponent), RegisterMath.Divide(Math.ScaleB(x, exponent), y));
            Assert.AreEqual(RegisterMath.Divide(x, y), RegisterMath.Divide(Math.ScaleB(x, exponent), Math.ScaleB(y, exponent)));
            Assert.AreEqual(Math.ScaleB(RegisterMath.Sqrt(x), exponent / 2), RegisterMath.Sqrt(Math.ScaleB(x, exponent)));
        }
    }

    [Test]
    public void Result_without_a_near_middle_is_the_usual_one()
    {
        Assert.AreEqual(0.1 + 0.2, RegisterMath.Add(0.1, 0.2));
        Assert.AreEqual(1d / 3, RegisterMath.Divide(1, 3));
        Assert.AreEqual(0, RegisterMath.Sqrt(0));
        Assert.AreEqual(double.PositiveInfinity, RegisterMath.Multiply(1E+300, 1E+300));
        Assert.AreEqual(double.PositiveInfinity, RegisterMath.Add(1E+308, 1E+308));
        Assert.AreEqual(double.PositiveInfinity, RegisterMath.Divide(1, 0));
        Assert.AreEqual(double.NaN, RegisterMath.Sqrt(-1));
    }
}
