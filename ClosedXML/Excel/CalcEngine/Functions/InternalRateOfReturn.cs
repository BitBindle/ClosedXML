using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The search of <c>IRR</c> for the rate that gives the cash flows a present value of zero.
/// </summary>
/// <remarks>
/// The search has the steps of Excel, because they determine the digits, the root and the error. The steps are from the
/// project DnaCalc. Excel uses the secant method for the discount <c>rate/(1+rate)</c>. See also <see cref="RegisterMath"/>.
/// </remarks>
internal static class InternalRateOfReturn
{
    private const double DefaultGuess = 0.1;

    internal static ScalarValue Find(CalcContext ctx, IReadOnlyList<double> cashFlows, double guess)
    {
        // The sum loses the 1 for a guess that is too large.
        var growth = RegisterMath.Add(1, guess);
        if (guess <= -1 || growth == guess)
            return XLError.IncompatibleValue;

        // The periods before the first cash flow do not change the rate.
        var start = 0;
        while (start < cashFlows.Count && cashFlows[start] == 0)
            start++;

        if (start == cashFlows.Count)
            return XLError.NumberInvalid;

        // Excel has more guesses for a search without a rate.
        if (TrySearch(ctx, cashFlows, start, RegisterMath.Divide(guess, growth), out var result))
            return result;

        if (guess != DefaultGuess && TrySearch(ctx, cashFlows, start, RegisterMath.Divide(DefaultGuess, 1 + DefaultGuess), out result))
            return result;

        if (TrySearch(ctx, cashFlows, start, -0.1, out result) || TrySearch(ctx, cashFlows, start, 2d / 3, out result))
            return result;

        return XLError.NumberInvalid;
    }

    /// <summary>
    /// Search with the secant method from one discount.
    /// </summary>
    /// <returns><c>false</c> if Excel tries the next guess, or <c>true</c> for a rate or an error.</returns>
    private static bool TrySearch(CalcContext ctx, IReadOnlyList<double> cashFlows, int start, double guess, out ScalarValue result)
    {
        // The documentation has 20 iterations. Excel finds rates that need more.
        const int maxIterations = 200;
        const double firstStep = 0.001;
        const double accuracy = 1e-7;

        // Excel accepts the last discount also if it is less exact.
        const double lastAccuracy = 1e-4;

        var previous = guess;
        if (!TryGetPresentValue(cashFlows, start, previous, out var previousValue, out var error))
        {
            result = error;
            return true;
        }

        var discount = RegisterMath.Add(guess, previousValue > 0 ? -firstStep : firstStep);
        if (!TryGetPresentValue(cashFlows, start, discount, out var value, out error))
        {
            result = error;
            return true;
        }

        var step = double.PositiveInfinity;
        for (var iteration = 0; iteration < maxIterations; iteration++)
        {
            ctx.ThrowIfCancelled();
            var change = RegisterMath.Subtract(value, previousValue);
            if (XLMath.IsZeroAsLogical(change))
            {
                // Two equal values have no secant. Excel moves the previous discount one time.
                previous = RegisterMath.Add(previous, discount > previous ? firstStep : -firstStep);
                if (!TryGetPresentValue(cashFlows, start, previous, out previousValue, out error))
                {
                    result = error;
                    return true;
                }

                change = RegisterMath.Subtract(value, previousValue);
                if (XLMath.IsZeroAsLogical(change))
                {
                    result = XLError.NumberInvalid;
                    return false;
                }
            }

            if (double.IsSubnormal(change))
            {
                result = XLError.DivisionByZero;
                return true;
            }

            var numerator = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(value, RegisterMath.Subtract(discount, previous)));
            var next = RegisterMath.Subtract(discount, RegisterMath.Divide(numerator, change));
            if (!double.IsFinite(next))
            {
                result = XLError.NumberInvalid;
                return true;
            }

            step = Math.Abs(RegisterMath.Subtract(next, discount));
            (previous, previousValue, discount) = (discount, value, next);
            if (!TryGetPresentValue(cashFlows, start, discount, out value, out error))
            {
                result = error;
                return true;
            }

            if (step < accuracy && Math.Abs(value) < accuracy)
                return TryGetRate(discount, accuracy, out result);
        }

        result = XLError.NumberInvalid;
        return step <= lastAccuracy && Math.Abs(value) <= lastAccuracy && TryGetRate(discount, lastAccuracy, out result);
    }

    /// <summary>
    /// Get the rate of a discount. There is no rate for a discount of 1 or more.
    /// </summary>
    private static bool TryGetRate(double discount, double minFactor, out ScalarValue result)
    {
        var factor = RegisterMath.Subtract(1, discount);
        var rate = RegisterMath.Subtract(RegisterMath.Divide(1, factor), 1);
        result = rate;
        return factor >= minFactor && rate > -1 && double.IsFinite(rate);
    }

    private static bool TryGetPresentValue(IReadOnlyList<double> cashFlows, int start, double discount, out double value, out XLError error)
    {
        value = 0;
        error = XLError.DivisionByZero;
        var growth = RegisterMath.Divide(1, RegisterMath.Subtract(1, discount));
        if (!double.IsFinite(growth) || growth == 0)
            return false;

        var divisor = 1d;
        for (var i = start; i < cashFlows.Count; i++)
        {
            if (i > start)
                divisor = RegisterMath.Multiply(divisor, growth);

            // A number that is too small for a double is a divisor of zero.
            if (!double.IsNormal(divisor))
                return false;

            value = RegisterMath.Add(value, XLMath.ToZeroIfSubnormal(RegisterMath.Divide(cashFlows[i], divisor)));
        }

        error = XLError.NumberInvalid;
        return double.IsFinite(value);
    }
}
