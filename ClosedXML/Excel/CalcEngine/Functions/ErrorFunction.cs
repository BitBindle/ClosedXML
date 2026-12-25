using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The error function and its complement.
/// </summary>
internal static class ErrorFunction
{
    /// <summary>
    /// The limit between the series and the continued fraction.
    /// </summary>
    private const double SeriesLimit = 0.5;

    /// <summary>
    /// The error function, the integral between 0 and <paramref name="x"/>.
    /// </summary>
    internal static double Erf(double x)
    {
        if (Math.Abs(x) >= SeriesLimit)
            return x > 0 ? 1 - UpperTail(x) : UpperTail(-x) - 1;

        // The series exp(-x^2)*(1 + 2x^2/3 + (2x^2)^2/(3*5) + ...) has no negative terms, so it does not lose digits.
        var sum = 1d;
        var term = 1d;
        for (var divisor = 3; term > sum * 1e-17; divisor += 2)
        {
            term *= 2 * x * x / divisor;
            sum += term;
        }

        return 2 / Math.Sqrt(Math.PI) * x * Math.Exp(-x * x) * sum;
    }

    /// <summary>
    /// The complementary error function, the integral between <paramref name="x"/> and infinity.
    /// </summary>
    internal static double Erfc(double x)
    {
        return x >= SeriesLimit ? UpperTail(x) : 1 - Erf(x);
    }

    /// <summary>
    /// The integral of the error function between two limits.
    /// </summary>
    internal static double Erf(double lowerLimit, double upperLimit)
    {
        // The difference of two values near 1 loses digits. The difference of the small tails does not.
        if (lowerLimit >= SeriesLimit && upperLimit >= SeriesLimit)
            return UpperTail(lowerLimit) - UpperTail(upperLimit);

        if (lowerLimit <= -SeriesLimit && upperLimit <= -SeriesLimit)
            return UpperTail(-upperLimit) - UpperTail(-lowerLimit);

        return Erf(upperLimit) - Erf(lowerLimit);
    }

    /// <summary>
    /// The complementary error function for a number that is not less than <see cref="SeriesLimit"/>.
    /// </summary>
    private static double UpperTail(double x)
    {
        // The result is smaller than the smallest number that is not 0.
        if (x > 28)
            return 0;

        // The continued fraction x + (1/2)/(x + (2/2)/(x + (3/2)/(x + ...))). A smaller number needs more terms.
        var fraction = x;
        for (var i = 20 + (int)(250 / (x * x)); i > 0; --i)
            fraction = x + i / 2d / fraction;

        // The square of x loses digits, and the exponential function multiplies this error. A number with few digits
        // has an exact square.
        var rounded = Math.Round(x * 16) / 16;
        var exponential = Math.Exp(-rounded * rounded) * Math.Exp(-(x - rounded) * (x + rounded));
        return exponential / (Math.Sqrt(Math.PI) * fraction);
    }
}
