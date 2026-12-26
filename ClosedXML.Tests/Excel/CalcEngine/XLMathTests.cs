using System;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    public class XLMathTests
    {
        [Test]
        public void IsEven()
        {
            Assert.IsTrue(XLMath.IsEven(2));
            Assert.IsFalse(XLMath.IsEven(3));
        }

        [Test]
        public void IsOdd()
        {
            Assert.IsTrue(XLMath.IsOdd(3));
            Assert.IsFalse(XLMath.IsOdd(2));
        }

        // The limit 2^-22 is between 2.39E-7 and 2.384E-7. Excel gives FACT(10.99999976) as FACT(10), and
        // FACT(10.9999997616) as FACT(11).
        [TestCase(10.99999976, 10, 10)]
        [TestCase(10.9999997616, 11, 11)]
        [TestCase(10.00000024, 10, 10)]
        [TestCase(-10.99999976, -10, -11)]
        [TestCase(-10.9999997616, -11, -11)]
        [TestCase(-10.0000001, -10, -10)]
        [TestCase(-10.0000002, -10, -11)] // The next lower number has half of the tolerance below zero
        [Issue("20")]
        public void Nearly_whole_number_is_whole_number(double value, double whole, double lowerWhole)
        {
            Assert.AreEqual(whole, XLMath.ToWholeNumber(value));
            Assert.AreEqual(lowerWhole, XLMath.ToLowerWholeNumber(value));
        }

        [Test]
        [Issue("20")]
        public void Number_with_fraction_loses_fraction()
        {
            // The step is 1E-6, and no fraction is nearer to a whole number.
            for (var millionths = -2_000_000; millionths <= 2_000_000; millionths++)
            {
                var value = millionths / 1E6;
                if (Math.Truncate(value) != XLMath.ToWholeNumber(value) || Math.Floor(value) != XLMath.ToLowerWholeNumber(value))
                    Assert.Fail($"{value} has a different whole number.");
            }
        }

        [Test]
        [Issue("189")]
        public void Rounding_keeps_a_number_that_has_fewer_digits()
        {
            for (var hundredths = -10000; hundredths <= 10000; hundredths++)
            {
                var value = hundredths / 100d;
                Assert.AreEqual(value, XLMath.RoundUp(value, 2));
                Assert.AreEqual(value, XLMath.RoundDown(value, 2));
            }
        }

        // A double from 2^52 has no digits after the decimal point. A smaller one from 1E15 has a multiple of 0.125.
        [TestCase(8199021833575806, 2, 8199021833575806)]
        [TestCase(-8199021833575806, 2, -8199021833575806)]
        [TestCase(8199021833575806, 0, 8199021833575806)]
        [TestCase(8199021833575806, 27, 8199021833575806)]
        [TestCase(8199021833575806, 28, 8199021833575806)]
        [TestCase(9007199254740991, 1, 9007199254740991)]
        [TestCase(4503599627370495.5, 1, 4503599627370495.5)]
        [TestCase(4503599627370495.5, 0, 4503599627370496)]
        [TestCase(-4503599627370495.5, 0, -4503599627370496)]
        [TestCase(1000000000000000.125, 2, 1000000000000000.125)]
        [TestCase(1000000000000000.125, 0, 1000000000000000)]
        [TestCase(1.7E308, 2, 1.7E308)]
        [Issue("306")]
        public void Rounding_keeps_the_whole_digits_of_a_large_number(double value, int digits, double expected)
        {
            Assert.AreEqual(expected, XLMath.Round(value, digits));
        }

        [Test]
        [Issue("189")]
        public void Rounding_goes_to_the_next_number_with_the_digits()
        {
            for (var thousandths = -10000; thousandths <= 10000; thousandths++)
            {
                var value = thousandths / 1000d;
                var sign = value < 0 ? -1 : 1;
                Assert.AreEqual(decimal.Truncate(thousandths / 10m) / 100, (decimal)XLMath.RoundDown(value, 2));
                Assert.AreEqual(sign * decimal.Ceiling(sign * thousandths / 10m) / 100, (decimal)XLMath.RoundUp(value, 2));
            }
        }

        [TestCase(0, 0)]
        [TestCase(6.999999999999999, 7)]
        [TestCase(-6.999999999999999, -7)]
        [TestCase(6.99999999999, 6.99999999999)]
        [TestCase(900000000000000.625, 900000000000000.625)]
        [TestCase(1e-300, 1e-300)]
        [Issue("189")]
        public void SnapToInteger_removes_only_the_error_of_an_operation(double value, double expected)
        {
            Assert.AreEqual(expected, XLMath.SnapToInteger(value));
        }

        // The other factors have more than 15 digits, or the result is out of the range of a decimal.
        [TestCase(3, 0.1, 0.3)]
        [TestCase(-7, 0.1, -0.7)]
        [TestCase(2, 1 / 3d, 2 / 3d)]
        [TestCase(3, 1e200, 3e200)]
        [TestCase(1e15, 0.5, 5e14)]
        [Issue("189")]
        public void MultiplyStep_gives_the_decimal_result(double count, double step, double expected)
        {
            Assert.AreEqual(expected, XLMath.MultiplyStep(count, step));
        }

        // The expected values are ln(n!)-ln(sqrt(2*pi*n)*(n/e)^n) with 17 digits or more. The factorial of a number with a
        // fraction is gamma(n+1).
        [TestCase(0.5, 0.15342640972002735)]
        [TestCase(1, 0.081061466795327258)]
        [TestCase(2.5, 0.033162873519936287)]
        [TestCase(12.3, 0.0067735778227818271)]
        [TestCase(15, 0.0055547335519628014)]
        [TestCase(16, 0.0052076559196096404)]
        [TestCase(1000, 0.000083333330555556349)]
        [Issue("189")]
        public void StirlingError_is_the_error_of_the_approximation(double n, double expected)
        {
            Assert.AreEqual(expected, XLMath.StirlingError(n), 2e-15);
        }
    }
}
