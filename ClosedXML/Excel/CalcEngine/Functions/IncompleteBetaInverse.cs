using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The inverse of the regularized incomplete beta function with the steps of Excel. It is the method of Newton with short steps.
/// </summary>
/// <remarks>
/// <para>
/// The steps come from the repository <c>DnaCalc/DnaCalc</c>. See <c>THIRD-PARTY-NOTICES.md</c>. The method is from Cran, Martin
/// and Thomas (1977), Algorithm AS 109. The first value is from Abramowitz and Stegun, formulas 26.4.17, 26.5.20 and 26.5.22.
/// </para>
/// <para>
/// A result that is not finite is an error of Excel: infinity is <see cref="XLError.DivisionByZero"/>, and
/// <see cref="double.NaN"/> is <see cref="XLError.NumberInvalid"/>.
/// </para>
/// </remarks>
internal static class IncompleteBetaInverse
{
    /// <summary>
    /// The limit for the number of steps, also the ones that are too long.
    /// </summary>
    private const int MaxTrials = 700;

    /// <summary>
    /// The limit for the number of steps that change the value.
    /// </summary>
    private const int MaxSteps = 500;

    private const double Epsilon = 1d / (1L << 52);

    /// <summary>
    /// Get the value for which the lower tail has a probability.
    /// </summary>
    /// <param name="probability">The probability of the lower tail.</param>
    /// <param name="a">The first shape, a number greater than 0.</param>
    /// <param name="b">The second shape, a number greater than 0.</param>
    internal static double GetQuantile(double probability, double a, double b)
    {
        if (probability is <= 0 or >= 1)
            return double.NaN;

        // The upper tail is the lower tail of the distribution of 1-x.
        return probability > 0.5
            ? RegisterMath.GetComplement(GetLowerQuantile(1 - probability, b, a))
            : GetLowerQuantile(probability, a, b);
    }

    private static double GetLowerQuantile(double probability, double a, double b)
    {
        // The limit for the square of a step depends on the first shape and on the probability.
        var square = RegisterMath.Multiply(a, a);
        var shapeTerm = RegisterMath.Divide(10, square);
        if (!double.IsFinite(square) || !double.IsFinite(shapeTerm))
            return double.NaN;

        const double minExponent = -300;
        var exponent = RegisterMath.Subtract(RegisterMath.Subtract(-26, shapeTerm), 2 * GetPower(probability, -0.2));
        var maxSquare = Math.Min(GetPower(10, Math.Max(exponent, minExponent)), Epsilon * Epsilon);

        var x = GetStart(probability, a, b);
        var best = (X: x, Difference: double.PositiveInfinity);
        var lastCorrection = 0d;
        var lastStep = 1d;
        var maxStep = double.PositiveInfinity;
        var trials = 0;
        for (var steps = 0; ; ++steps)
        {
            var tail = IncompleteBeta.GetLowerTail(a, b, x);
            var density = ProbabilityMass.GetBetaDensity(x, a, b);
            if (!double.IsFinite(tail) || !double.IsFinite(density))
                return double.NaN;

            // Only the tail for the second shape 1 can be less than the smallest normal number.
            if (b != 1)
                tail = XLMath.ToZeroIfSubnormal(tail);

            var difference = XLMath.ToZeroIfSubnormal(RegisterMath.Subtract(tail, probability));
            var size = Math.Abs(difference);
            if (size < best.Difference)
                best = (x, size);

            if (steps >= MaxSteps)
                return GetResultOfLastStep();

            if (difference == 0)
                return best.X;

            var correction = RegisterMath.Divide(difference, density);
            var correctionSquare = GetSquare(difference, density, out var isLogarithm);
            if (!double.IsFinite(correction) || correctionSquare <= maxSquare)
                return best.X;

            if (lastCorrection != 0)
            {
                // A different sign makes the next steps shorter than the last one.
                var product = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(difference, lastCorrection));
                var isOverflow = product > 0 && double.IsInfinity(RegisterMath.Multiply(correction, lastCorrection));
                if (product <= 0 || isOverflow)
                {
                    const double minStep = 1E-300;
                    maxStep = Math.Max(Math.Abs(lastStep), minStep);
                    if (isOverflow && !isLogarithm)
                        maxStep = RegisterMath.Divide(maxStep, 3);

                    if (RegisterMath.Multiply(maxStep, maxStep) <= maxSquare)
                        return best.X;
                }
            }

            lastCorrection = correction;

            // Divide a step by 3 until it is short enough.
            double next;
            for (var factor = 1d; ; factor = RegisterMath.Divide(factor, 3))
            {
                if (++trials >= MaxTrials)
                    return GetResultOfLastStep();

                var scaled = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(factor, difference));
                if (scaled == 0)
                    return best.X;

                lastStep = RegisterMath.Divide(scaled, density);
                next = RegisterMath.Subtract(x, lastStep);
                if (Math.Abs(lastStep) < maxStep && next is > 0 and < 1)
                    break;
            }

            if (next == x)
                return best.X;

            x = next;
        }

        double GetResultOfLastStep()
        {
            // Excel divides by the probability, and a number without all digits is zero for a division.
            const double maxError = 1E-12;
            if (double.IsSubnormal(probability))
                return double.PositiveInfinity;

            return RegisterMath.Divide(best.Difference, probability) <= maxError ? best.X : double.NaN;
        }
    }

    /// <summary>
    /// Get the square of the quotient of two numbers.
    /// </summary>
    private static double GetSquare(double numerator, double denominator, out bool isLogarithm)
    {
        var numeratorSquare = RegisterMath.Multiply(numerator, numerator);
        var denominatorSquare = RegisterMath.Multiply(denominator, denominator);
        isLogarithm = !double.IsNormal(numeratorSquare) || !double.IsNormal(denominatorSquare);
        if (!isLogarithm)
            return RegisterMath.Divide(numeratorSquare, denominatorSquare);

        // A square is out of the range of a double, but the quotient can be in the range.
        var logarithm = RegisterMath.Subtract(ElementaryMath.Log(Math.Abs(numerator)), ElementaryMath.Log(denominator));
        return RegisterMath.Exp(2 * logarithm);
    }

    /// <summary>
    /// Get the first value of the search.
    /// </summary>
    /// <returns>A number between 0 and 1, or <see cref="double.NaN"/> if Excel has no first value.</returns>
    private static double GetStart(double probability, double a, double b)
    {
        // The start if a value can't be calculated.
        const double middle = 0.5;
        var z = -NormalDistribution.Inverse(probability);
        if (a > 1 && b > 1)
            return GetStartOfLargeShapes(z, a, b);

        var correctionDivisor = RegisterMath.Multiply(9, b);
        if (double.IsInfinity(correctionDivisor))
            return middle;

        var correction = RegisterMath.Divide(1, correctionDivisor);
        var root = RegisterMath.Add(
            RegisterMath.Subtract(1, correction),
            RegisterMath.Multiply(z, RegisterMath.Sqrt(correction)));
        var cube = root == 0 ? 0 : GetPower(Math.Abs(root), 3);
        if (root < 0)
        {
            if (!double.IsFinite(cube))
                return middle;

            var logarithm = RegisterMath.Add(
                RegisterMath.LogOnePlus(-probability),
                RegisterMath.Add(ElementaryMath.Log(b), IncompleteBeta.GetLogBeta(a, b)));
            var start = -RegisterMath.ExpMinusOne(RegisterMath.Divide(logarithm, b));
            return double.IsFinite(start) ? MoveInside(start) : middle;
        }

        var chiSquare = RegisterMath.Multiply(2 * b, cube);
        var numerator = RegisterMath.Subtract(RegisterMath.Add(4 * a, 2 * b), 2);
        if (numerator <= chiSquare)
        {
            var logarithm = ElementaryMath.Log(probability);
            if (b != 1)
                logarithm = RegisterMath.Add(logarithm, RegisterMath.Add(ElementaryMath.Log(a), IncompleteBeta.GetLogBeta(a, b)));

            return MoveInside(RegisterMath.Exp(RegisterMath.Divide(logarithm, a)));
        }

        if (chiSquare == 0)
            return middle;

        var ratio = RegisterMath.Divide(numerator, chiSquare);
        if (double.IsNaN(ratio))
            return middle;

        return double.IsInfinity(ratio)
            ? double.NaN
            : MoveInside(RegisterMath.Subtract(1, RegisterMath.Divide(2, RegisterMath.Add(ratio, 1))));
    }

    private static double GetStartOfLargeShapes(double z, double a, double b)
    {
        var term = RegisterMath.Divide(RegisterMath.Subtract(RegisterMath.Multiply(z, z), 3), 6);
        var reciprocalA = RegisterMath.Divide(1, RegisterMath.Subtract(RegisterMath.Multiply(2, a), 1));
        var reciprocalB = RegisterMath.Divide(1, RegisterMath.Subtract(RegisterMath.Multiply(2, b), 1));
        var mean = RegisterMath.Divide(2, RegisterMath.Add(reciprocalA, reciprocalB));
        var first = RegisterMath.Divide(RegisterMath.Multiply(z, RegisterMath.Sqrt(RegisterMath.Add(term, mean))), mean);
        var second = RegisterMath.Subtract(
            RegisterMath.Add(term, 5d / 6),
            RegisterMath.Divide(2, RegisterMath.Multiply(3, mean)));
        var w = RegisterMath.Subtract(
            first,
            RegisterMath.Multiply(RegisterMath.Subtract(reciprocalB, reciprocalA), second));
        var divisor = RegisterMath.Add(a, RegisterMath.Multiply(b, RegisterMath.Exp(2 * w)));
        if (double.IsInfinity(divisor))
            return 0.5;

        var start = RegisterMath.Divide(a, divisor);
        if (start == 1 && RegisterMath.Add(a, b) == a)
            return double.NaN;

        return MoveInside(XLMath.ToZeroIfSubnormal(start));
    }

    /// <summary>
    /// Move a value that is not between 0 and 1 into this interval.
    /// </summary>
    private static double MoveInside(double x)
    {
        const double distance = 1E-6;
        return x switch
        {
            <= 0 => distance,
            >= 1 => 1 - distance,
            _ => x
        };
    }

    private static double GetPower(double number, double power)
    {
        return RegisterMath.Exp(RegisterMath.Multiply(power, ElementaryMath.Log(number)));
    }
}
