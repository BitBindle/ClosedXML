using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions of a loan or an investment with equal payments.
/// </summary>
/// <remarks>
/// The functions have the steps of Excel, so also their rounding errors. The steps are from the project DnaCalc. Each step
/// has two roundings, see <see cref="RegisterMath"/>. A result that is not finite is <c>#NUM!</c>.
/// </remarks>
internal static class Annuity
{
    /// <summary>
    /// The future value. It has the opposite sign of the present value.
    /// </summary>
    internal static ScalarValue GetFutureValue(double rate, double periods, double payment, double presentValue, bool isDue)
    {
        if (!TryGetGrowth(rate, periods, isDue, out var growth, out var annuity, out var error))
            return error;

        return ToResult(Negate(GetBalance(presentValue, payment, growth, annuity)));
    }

    internal static ScalarValue GetPresentValue(double rate, double periods, double payment, double futureValue, bool isDue)
    {
        if (!TryGetGrowth(rate, periods, isDue, out var growth, out var annuity, out var error))
            return error;

        if (growth is not { } factor)
            return ToResult(Negate(GetBalance(futureValue, payment, null, periods)));

        // A growth that is too small for a double is a divisor of zero.
        if (XLMath.ToZeroIfSubnormal(factor) == 0)
            return XLError.DivisionByZero;

        var balance = RegisterMath.Add(futureValue, Multiply(payment, annuity));
        return ToResult(XLMath.ToZeroIfSubnormal(-RegisterMath.Divide(balance, factor)));
    }

    internal static ScalarValue GetPayment(double rate, double periods, double presentValue, double futureValue, bool isDue)
    {
        if (rate == 0)
        {
            return XLMath.ToZeroIfSubnormal(periods) == 0
                ? XLError.NumberInvalid
                : ToResult(RegisterMath.Divide(-RegisterMath.Add(futureValue, presentValue), periods));
        }

        if (!TryGetBalanceQuotient(rate, periods, presentValue, futureValue, out _, out var quotient))
            return XLError.NumberInvalid;

        return ToResult(Multiply(RegisterMath.Add(quotient, futureValue), GetRateFactor(rate, isDue)));
    }

    internal static ScalarValue GetInterestPayment(double rate, double period, double periods, double presentValue, double futureValue, bool isDue)
    {
        if (!IsInRange(period, periods))
            return XLError.NumberInvalid;

        // The first payment at the start of a period has no interest. Excel does not look at the rate then.
        if (rate == 0 || (isDue && period == 1))
            return 0;

        if (!TryGetBalanceQuotient(rate, periods, presentValue, futureValue, out var logGrowth, out var quotient))
            return XLError.NumberInvalid;

        // The future value stays apart, because the interest loses its digits in a sum with a large future value.
        var discount = RegisterMath.ExpMinusOne(-Multiply(GetRemainingPeriods(period, periods), logGrowth));
        var balance = RegisterMath.Subtract(Multiply(quotient, discount), futureValue);
        return ToResult(RegisterMath.Multiply(-balance, GetRateFactor(rate, isDue)));
    }

    internal static ScalarValue GetPrincipalPayment(double rate, double period, double periods, double presentValue, double futureValue, bool isDue)
    {
        if (!IsInRange(period, periods))
            return XLError.NumberInvalid;

        // The complete payment is principal if there is no interest.
        if (rate == 0 || (isDue && period == 1))
            return GetPayment(rate, periods, presentValue, futureValue, isDue);

        if (!TryGetBalanceQuotient(rate, periods, presentValue, futureValue, out var logGrowth, out var quotient))
            return XLError.NumberInvalid;

        var discount = Math.Exp(-Multiply(GetRemainingPeriods(period, periods), logGrowth));
        return ToResult(RegisterMath.Multiply(Multiply(quotient, discount), GetRateFactor(rate, isDue)));
    }

    /// <summary>
    /// The sum of the principal parts of the payments. The periods are whole numbers.
    /// </summary>
    internal static ScalarValue GetPrincipalSum(double rate, double periods, double presentValue, double startPeriod, double endPeriod, bool isDue)
    {
        // The principal parts are a geometric series. The sum has no loop, because the number of periods has no limit.
        if (!TryGetBalanceQuotient(rate, periods, presentValue, 0, out var logGrowth, out var quotient))
            return XLError.NumberInvalid;

        var payment = Multiply(quotient, GetRateFactor(rate, isDue));
        if (!double.IsFinite(payment))
            return XLError.NumberInvalid;

        // There is no whole number between e.g. 1.2 and 1.8.
        if (startPeriod > endPeriod)
            return 0;

        var sum = 0d;
        var seriesStart = isDue ? Math.Max(startPeriod, 2) : startPeriod;
        if (seriesStart <= endPeriod)
        {
            var discount = XLMath.ToZeroIfSubnormal(Math.Exp(-RegisterMath.Multiply(periods - endPeriod + 1, logGrowth)));
            var span = -RegisterMath.ExpMinusOne(-RegisterMath.Multiply(endPeriod - seriesStart + 1, logGrowth));
            sum = Multiply(quotient, Multiply(discount, span));
            if (!isDue)
                sum = RegisterMath.Multiply(sum, RegisterMath.Add(1, rate));
        }

        // The first payment is at the start of the first period, so all of it is principal.
        if (isDue && startPeriod == 1)
            sum = RegisterMath.Add(XLMath.ToZeroIfSubnormal(sum), payment);

        return ToResult(sum);
    }

    /// <summary>
    /// The sum of the interest parts of the payments. Excel subtracts the principal parts from the payments.
    /// </summary>
    internal static ScalarValue GetInterestSum(double rate, double periods, double presentValue, double startPeriod, double endPeriod, bool isDue)
    {
        if (!GetPayment(rate, periods, presentValue, 0, isDue).TryPickNumber(out var payment, out var error))
            return error;

        // The first payment at the start of a period has no interest.
        if (isDue && startPeriod == 1)
            startPeriod = 2;

        if (startPeriod > endPeriod)
            return 0;

        if (!GetPrincipalSum(rate, periods, presentValue, startPeriod, endPeriod, isDue).TryPickNumber(out var principal, out error))
            return error;

        var payments = RegisterMath.Multiply(endPeriod - startPeriod + 1, payment);
        return ToResult(RegisterMath.Subtract(payments, XLMath.ToZeroIfSubnormal(principal)));
    }

    /// <summary>
    /// Find the rate by the secant method. The path of the search determines which root Excel finds and when it finds none.
    /// </summary>
    internal static ScalarValue FindRate(CalcContext ctx, double periods, double payment, double presentValue, double futureValue, bool isDue, double guess)
    {
        // The documentation has 20 iterations. Excel finds rates that need more.
        const int maxIterations = 200;
        const double firstStep = 0.001;
        const double accuracy = 1e-7;

        // Excel accepts the last rate also if it is less exact.
        const double lastAccuracy = 1e-4;

        var previousRate = guess;
        if (!TryGetValue(previousRate, out var previousValue, out var error))
            return error;

        var rate = RegisterMath.Add(guess, previousValue > 0 ? -firstStep : firstStep);
        if (!TryGetValue(rate, out var value, out error))
            return error;

        var step = double.PositiveInfinity;
        for (var iteration = 1; iteration <= maxIterations; iteration++)
        {
            ctx.ThrowIfCancelled();
            var difference = RegisterMath.Subtract(previousValue, value);
            if (XLMath.IsZeroAsLogical(difference))
            {
                // Two equal values have no secant. Excel moves the previous rate one time.
                previousRate = RegisterMath.Add(previousRate, rate >= previousRate ? firstStep : -firstStep);
                if (!TryGetValue(previousRate, out previousValue, out error))
                    return error;

                difference = RegisterMath.Subtract(previousValue, value);
                if (XLMath.IsZeroAsLogical(difference))
                    return XLError.NumberInvalid;
            }

            if (double.IsSubnormal(difference))
                return IsGrowthTooSmall() && IsLimitZero(iteration) ? rate : XLError.DivisionByZero;

            var numerator = Multiply(value, RegisterMath.Subtract(previousRate, rate));
            var change = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(numerator, difference));
            if (!double.IsFinite(change))
            {
                if (IsLimitZero(iteration))
                    return rate;

                if (double.IsInfinity(numerator))
                {
                    // Excel starts again near the last rate.
                    previousRate = RegisterMath.Add(rate, firstStep);
                    if (!TryGetValue(previousRate, out previousValue, out error))
                        return error;

                    continue;
                }
            }

            var nextRate = Negate(RegisterMath.Subtract(change, rate));
            if (!double.IsFinite(nextRate))
                return XLError.NumberInvalid;

            step = Math.Abs(RegisterMath.Subtract(nextRate, rate));
            (previousRate, previousValue, rate) = (rate, value, nextRate);
            if (!TryGetValue(rate, out value, out error))
                return error;

            if (step <= accuracy && Math.Abs(value) <= accuracy)
                return RegisterMath.Add(1, rate) >= accuracy ? rate : XLError.NumberInvalid;
        }

        return step <= lastAccuracy && Math.Abs(value) <= lastAccuracy && RegisterMath.Add(1, rate) >= lastAccuracy
            ? rate
            : XLError.NumberInvalid;

        // The sum of the future value and the balance at a rate. It is zero for the rate of the loan.
        bool TryGetValue(double rate, out double sum, out XLError error)
        {
            sum = 0;
            if (!TryGetGrowth(rate, periods, isDue, out var growth, out var annuity, out error))
                return false;

            sum = RegisterMath.Subtract(futureValue, Negate(GetBalance(presentValue, payment, growth, annuity)));
            error = XLError.NumberInvalid;
            return double.IsFinite(sum);
        }

        // A negative power is the reciprocal of a positive power, which can be too large.
        bool IsGrowthTooSmall() => !XLMath.Pow(RegisterMath.Add(1, rate), -periods, usesRegister: true).TryPickT0(out _, out _);

        // The growth for negative periods goes to zero for a large rate. Excel then uses the rate if the limit is zero.
        bool IsLimitZero(int iteration)
        {
            if (rate <= 0 || periods >= 0)
                return false;

            var annuity = RegisterMath.Multiply(XLMath.ToZeroIfSubnormal(RegisterMath.Divide(-1, rate)), GetTiming(rate, isDue));
            var limit = RegisterMath.Add(futureValue, GetBalance(0, payment, null, annuity));
            return Math.Abs(limit) <= (iteration == maxIterations ? lastAccuracy : accuracy);
        }
    }

    /// <summary>
    /// Get the growth of an amount and the value of payments of 1 at the end of the last period.
    /// </summary>
    /// <param name="rate">The rate.</param>
    /// <param name="periods">The number of payments.</param>
    /// <param name="isDue">Are the payments at the start of a period?</param>
    /// <param name="growth">The growth, or <c>null</c> for the rate zero.</param>
    /// <param name="annuity">The value of the payments.</param>
    /// <param name="error">The error if there is no value.</param>
    private static bool TryGetGrowth(double rate, double periods, bool isDue, out double? growth, out double annuity, out XLError error)
    {
        growth = null;
        annuity = periods;
        error = XLError.DivisionByZero;
        if (XLMath.IsZeroAsLogical(rate))
            return true;

        // The other rates below the smallest number are a divisor of zero.
        if (double.IsSubnormal(rate))
            return false;

        if (!XLMath.Pow(RegisterMath.Add(1, rate), periods, usesRegister: true).TryPickT0(out var power, out error))
            return false;

        growth = power;
        annuity = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Subtract(power, 1), rate));
        annuity = RegisterMath.Multiply(annuity, GetTiming(rate, isDue));
        return true;
    }

    private static double GetTiming(double rate, bool isDue) => isDue ? RegisterMath.Add(1, rate) : 1;

    private static double GetBalance(double amount, double payment, double? growth, double annuity)
    {
        return RegisterMath.Add(growth is { } factor ? Multiply(amount, factor) : amount, Multiply(payment, annuity));
    }

    /// <summary>
    /// Get the quotient <c>(pv+fv)/((1+rate)^-n-1)</c>. The payment and its parts are products with this quotient.
    /// </summary>
    private static bool TryGetBalanceQuotient(double rate, double periods, double presentValue, double futureValue, out double logGrowth, out double quotient)
    {
        logGrowth = rate > -1 ? RegisterMath.LogOnePlus(rate) : double.NaN;
        var exponent = -RegisterMath.Multiply(periods, logGrowth);
        var discount = RegisterMath.ExpMinusOne(exponent);
        quotient = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Add(presentValue, futureValue), discount));

        // Excel has an error for a divisor that is zero or infinite, also if the balance is zero. The divisor is -1 for an
        // exponent that is too large, but Excel has an error for it too.
        return double.IsFinite(exponent) && double.IsNormal(discount) && double.IsFinite(quotient);
    }

    /// <summary>
    /// The rate for payments at the end of a period, or the rate divided by <c>1+rate</c> for payments at its start.
    /// </summary>
    private static double GetRateFactor(double rate, bool isDue)
    {
        var reciprocal = RegisterMath.Divide(1, rate);
        return isDue && double.IsFinite(reciprocal) ? RegisterMath.Divide(1, RegisterMath.Add(1, reciprocal)) : rate;
    }

    /// <summary>
    /// The last period can be a part of a period.
    /// </summary>
    private static bool IsInRange(double period, double periods) => period >= 1 && period - 1 < periods;

    private static double GetRemainingPeriods(double period, double periods)
    {
        return RegisterMath.Subtract(RegisterMath.Add(periods, 1), period);
    }

    /// <summary>
    /// A product that is too small for a double is zero in Excel.
    /// </summary>
    private static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

    /// <summary>
    /// Excel does not change the sign of a number that it uses as zero.
    /// </summary>
    private static double Negate(double number) => XLMath.IsZeroAsLogical(number) ? number : -number;

    // The sum changes a negative zero to zero.
    private static ScalarValue ToResult(double number) => double.IsFinite(number) ? number + 0d : XLError.NumberInvalid;
}
