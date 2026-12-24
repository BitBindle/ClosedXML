using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The standard normal distribution.
/// </summary>
internal static class NormalDistribution
{
    private static readonly double Sqrt2Pi = Math.Sqrt(2 * Math.PI);

    /// <summary>
    /// The value of the density function at <paramref name="z"/>.
    /// </summary>
    internal static double Density(double z) => Math.Exp(-z * z / 2) / Sqrt2Pi;

    /// <summary>
    /// The probability that a value is not more than <paramref name="z"/>.
    /// </summary>
    internal static double Cumulative(double z)
    {
        var tail = UpperTail(Math.Abs(z));
        return z > 0 ? 1 - tail : tail;
    }

    /// <summary>
    /// The value for which <see cref="Cumulative"/> gives the <paramref name="probability"/>.
    /// </summary>
    /// <param name="probability">A probability between 0 and 1, both exclusive.</param>
    /// <remarks>
    /// Wichura, M. J. (1988). Algorithm AS241: The Percentage Points of the Normal Distribution.
    /// The relative accuracy is about 1e-16.
    /// </remarks>
    internal static double Inverse(double probability)
    {
        ReadOnlySpan<double> centerNumerator =
        [
            2.5090809287301226727e+3, 3.3430575583588128105e+4, 6.7265770927008700853e+4, 4.5921953931549871457e+4,
            1.3731693765509461125e+4, 1.9715909503065514427e+3, 1.3314166789178437745e+2, 3.3871328727963666080e+0
        ];
        ReadOnlySpan<double> centerDenominator =
        [
            5.2264952788528545610e+3, 2.8729085735721942674e+4, 3.9307895800092710610e+4, 2.1213794301586595867e+4,
            5.3941960214247511077e+3, 6.8718700749205790830e+2, 4.2313330701600911252e+1, 1.0
        ];
        ReadOnlySpan<double> middleNumerator =
        [
            7.74545014278341407640e-4, 2.27238449892691845833e-2, 2.41780725177450611770e-1, 1.27045825245236838258e+0,
            3.64784832476320460504e+0, 5.76949722146069140550e+0, 4.63033784615654529590e+0, 1.42343711074968357734e+0
        ];
        ReadOnlySpan<double> middleDenominator =
        [
            1.05075007164441684324e-9, 5.47593808499534494600e-4, 1.51986665636164571966e-2, 1.48103976427480074590e-1,
            6.89767334985100004550e-1, 1.67638483018380384940e+0, 2.05319162663775882187e+0, 1.0
        ];
        ReadOnlySpan<double> tailNumerator =
        [
            2.01033439929228813265e-7, 2.71155556874348757815e-5, 1.24266094738807843860e-3, 2.65321895265761230930e-2,
            2.96560571828504891230e-1, 1.78482653991729133580e+0, 5.46378491116411436990e+0, 6.65790464350110377720e+0
        ];
        ReadOnlySpan<double> tailDenominator =
        [
            2.04426310338993978564e-15, 1.42151175831644588870e-7, 1.84631831751005468180e-5, 7.86869131145613259100e-4,
            1.48753612908506148525e-2, 1.36929880922735805310e-1, 5.99832206555887937690e-1, 1.0
        ];

        var q = probability - 0.5;
        if (Math.Abs(q) <= 0.425)
        {
            var center = 0.180625 - q * q;
            return q * Polynomial(centerNumerator, center) / Polynomial(centerDenominator, center);
        }

        var r = Math.Sqrt(-Math.Log(q <= 0 ? probability : 1 - probability));
        var z = r <= 5
            ? Polynomial(middleNumerator, r - 1.6) / Polynomial(middleDenominator, r - 1.6)
            : Polynomial(tailNumerator, r - 5) / Polynomial(tailDenominator, r - 5);
        return q < 0 ? -z : z;
    }

    /// <summary>
    /// The probability that a value is more than <paramref name="z"/>, for a <paramref name="z"/> that is not negative.
    /// </summary>
    private static double UpperTail(double z)
    {
        // Below 3, use the rational approximation of J. F. Hart. Above 3, its relative accuracy becomes worse than
        // 1e-14, but the continued fraction converges fast.
        if (z >= 3)
        {
            const int termCount = 150;
            var fraction = z;
            for (var term = termCount; term > 0; --term)
                fraction = z + term / fraction;

            return Density(z) / fraction;
        }

        ReadOnlySpan<double> numerator =
        [
            0.0352624965998911, 0.700383064443688, 6.37396220353165, 33.912866078383,
            112.079291497871, 221.213596169931, 220.206867912376
        ];
        ReadOnlySpan<double> denominator =
        [
            0.0883883476483184, 1.75566716318264, 16.064177579207, 86.7807322029461,
            296.564248779674, 637.333633378831, 793.826512519948, 440.413735824752
        ];
        return Math.Exp(-z * z / 2) * Polynomial(numerator, z) / Polynomial(denominator, z);
    }

    /// <summary>
    /// The value of a polynomial. The coefficient of the highest power is the first.
    /// </summary>
    private static double Polynomial(ReadOnlySpan<double> coefficients, double x)
    {
        var result = 0d;
        foreach (var coefficient in coefficients)
            result = result * x + coefficient;

        return result;
    }
}
