using System;
using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine.Functions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Financial
    {
        /// <summary>The maximum number of iterations of IRR.</summary>
        private const int MaxIterations = 20;

        /// <summary>The accuracy of the rate for IRR and of the future value for RATE.</summary>
        private const double Accuracy = 1e-7;

        /// <summary>
        /// RATE uses a series for a rate that is nearer to zero than this value.
        /// </summary>
        private const double MinSeriesRate = 1e-9;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("AMORDEGRC", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Depreciation.AmorDegrc(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6])), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the depreciation for each accounting period by using a depreciation coefficient
            ce.RegisterFunction("AMORLINC", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Depreciation.AmorLinc(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6])), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the depreciation for each accounting period
            ce.RegisterFunction("CUMIPMT", 6, 6, WithoutOmitted(AdaptWithoutLogical(6, static (_, x) => SumPeriods(x[0], x[1], x[2], x[3], x[4], x[5], principal: false)), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the cumulative interest paid between two periods
            ce.RegisterFunction("CUMPRINC", 6, 6, WithoutOmitted(AdaptWithoutLogical(6, static (_, x) => SumPeriods(x[0], x[1], x[2], x[3], x[4], x[5], principal: true)), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the cumulative principal paid on a loan between two periods
            ce.RegisterFunction("DB", 4, 5, AdaptLastTwoOptional(Db, 0, 12), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified period by using the fixed-declining balance method
            ce.RegisterFunction("DDB", 4, 5, AdaptLastTwoOptional(Ddb, 0, 2), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified period by using the double-declining balance method or some other method that you specify
            ce.RegisterFunction("DOLLARDE", 2, 2, WithoutOmitted(AdaptWithoutLogical(DollarDe), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number
            ce.RegisterFunction("DOLLARFR", 2, 2, WithoutOmitted(AdaptWithoutLogical(DollarFr), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction
            ce.RegisterFunction("EFFECT", 2, 2, WithoutOmitted(AdaptWithoutLogical(Effect), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the effective annual interest rate
            ce.RegisterFunction("FV", 3, 5, AdaptLastTwoOptional(Fv, 0, 0), FunctionFlags.Scalar); // Returns the future value of an investment
            ce.RegisterFunction("FVSCHEDULE", 2, 2, WithoutOmitted(AdaptFvSchedule(FvSchedule), 2), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Returns the future value of an initial principal after applying a series of compound interest rates
            ce.RegisterFunction("IPMT", 4, 6, AdaptLastTwoOptional(Ipmt, 0, 0), FunctionFlags.Scalar); // Returns the interest payment for an investment for a given period
            ce.RegisterFunction("IRR", 1, 2, AdaptLastOptional(Irr, 0.1), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Only, 0); // Returns the internal rate of return for a series of cash flows
            ce.RegisterFunction("ISPMT", 4, 4, Adapt(IsPmt), FunctionFlags.Scalar); // Calculates the interest paid during a specific period of an investment
            ce.RegisterFunction("MIRR", 3, 3, Adapt(Mirr), FunctionFlags.Range, AllowRange.Only, 0); // Returns the internal rate of return where positive and negative cash flows are financed at different rates
            ce.RegisterFunction("NOMINAL", 2, 2, WithoutOmitted(AdaptWithoutLogical(Nominal), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the annual nominal interest rate
            ce.RegisterFunction("NPER", 3, 5, AdaptLastTwoOptional(Nper, 0, 0), FunctionFlags.Scalar); // Returns the number of periods for an investment
            ce.RegisterFunction("NPV", 2, 255, Adapt(Npv), FunctionFlags.Range, AllowRange.Except, 0); // Returns the net present value of an investment based on a series of periodic cash flows and a discount rate
            ce.RegisterFunction("PDURATION", 3, 3, Adapt(PDuration), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the number of periods required by an investment to reach a specified value
            ce.RegisterFunction("PMT", 3, 5, AdaptLastTwoOptional(Pmt, 0, 0), FunctionFlags.Scalar); // Returns the periodic payment for an annuity
            ce.RegisterFunction("PPMT", 4, 6, AdaptLastTwoOptional(Ppmt, 0, 0), FunctionFlags.Scalar); // Returns the payment on the principal for an investment for a given period
            ce.RegisterFunction("PV", 3, 5, AdaptLastTwoOptional(Pv, 0, 0), FunctionFlags.Scalar); // Returns the present value of an investment
            ce.RegisterFunction("RATE", 3, 6, AdaptLastThreeOptional(Rate, 0, 0, 0.1), FunctionFlags.Scalar); // Returns the interest rate per period of an annuity
            ce.RegisterFunction("RRI", 3, 3, Adapt(Rri), FunctionFlags.Scalar | FunctionFlags.Future); // Returns an equivalent interest rate for the growth of an investment
            ce.RegisterFunction("SLN", 3, 3, Adapt(Sln), FunctionFlags.Scalar); // Returns the straight-line depreciation of an asset for one period
            ce.RegisterFunction("SYD", 4, 4, Adapt(Syd), FunctionFlags.Scalar); // Returns the sum-of-years' digits depreciation of an asset for a specified period
            ce.RegisterFunction("VDB", 5, 7, AdaptVdb(Depreciation.Vdb, 2), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified or partial period by using a declining balance method
            ce.RegisterFunction("XIRR", 2, 3, WithoutOmitted(WithDefaults(WithoutLogical(AdaptLastOptional(XIrr, 0.1), 2), 2, 0.1), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0, 1); // Returns the internal rate of return for a schedule of cash flows that is not necessarily periodic
            ce.RegisterFunction("XNPV", 3, 3, WithoutOmitted(WithoutLogical(Adapt(XNpv), 0), 3), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Except, 0); // Returns the net present value for a schedule of cash flows that is not necessarily periodic

            ce.RefuseRanges(
                "AMORDEGRC", "AMORLINC", "CUMIPMT", "CUMPRINC", "DOLLARDE", "DOLLARFR", "EFFECT", "FVSCHEDULE",
                "NOMINAL", "XIRR", "XNPV");
            ce.RefuseSheetRanges(XLError.IncompatibleValue, "IRR");
        }

        /// <summary>
        /// Sum the interest or the principal parts of the payments from the start period to the end period.
        /// </summary>
        private static ScalarValue SumPeriods(double rate, double numberOfPayments, double presentValue, double startPeriod, double endPeriod, double type, bool principal)
        {
            numberOfPayments = Math.Truncate(numberOfPayments);
            startPeriod = Math.Truncate(startPeriod);
            endPeriod = Math.Truncate(endPeriod);
            if (rate <= 0 || numberOfPayments <= 0 || presentValue <= 0)
                return XLError.NumberInvalid;

            if (startPeriod < 1 || startPeriod > endPeriod || endPeriod > numberOfPayments || type is not (0 or 1))
                return XLError.NumberInvalid;

            // The principal part of a payment is payment / (1 + rate)^(numberOfPayments - period + 1), so the parts are
            // a geometric series. The sum has no loop, because the number of periods has no limit.
            var discount = 1 / (1 + rate);
            var payment = -presentValue * rate / (1 - Math.Pow(discount, numberOfPayments));
            var principalSum = 0.0;
            var seriesStart = startPeriod;
            if (type != 0)
            {
                payment *= discount;
                if (startPeriod == 1)
                {
                    // The first payment is at the start of the first period, so all of it is principal.
                    principalSum = payment;
                    seriesStart = 2;
                }
            }

            if (seriesStart <= endPeriod)
                principalSum += payment * (Math.Pow(discount, numberOfPayments - endPeriod) - Math.Pow(discount, numberOfPayments - seriesStart + 1)) / rate;

            return principal ? principalSum : payment * (endPeriod - startPeriod + 1) - principalSum;
        }

        private static AnyValue Db(double cost, double salvage, double life, double period, double month)
        {
            month = Math.Truncate(month);
            if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || month is < 1 or > 12)
                return XLError.NumberInvalid;

            // Only the rate uses the fraction of the life. The error of a binary fraction is not a fraction, e.g. in 0.7/0.1.
            var wholeLife = Math.Truncate(XLMath.SnapToInteger(life));
            if (wholeLife > int.MaxValue)
                return XLError.NumberInvalid;

            period = Math.Truncate(XLMath.SnapToInteger(period));

            // An incomplete first year moves the rest of its depreciation to one extra year.
            var lastPeriod = month < 12 ? wholeLife + 1 : wholeLife;
            if (period > lastPeriod)
                return XLError.NumberInvalid;

            if (cost == 0)
                return 0;

            var rate = Math.Round(1 - Math.Pow(salvage / cost, 1 / life), 3, MidpointRounding.AwayFromZero);
            var firstDepreciation = cost * rate * month / 12;
            var isExtraPeriod = period > wholeLife;
            if (period <= 1 && !isExtraPeriod)
                return firstDepreciation;

            // Each full period leaves (1 - rate) of the value.
            var fullPeriods = Math.Max(period - 2, 0);
            var value = (cost - firstDepreciation) * Math.Pow(1 - rate, fullPeriods);
            return isExtraPeriod
                ? value * rate * (12 - month) / 12
                : value * rate;
        }

        private static AnyValue Ddb(double cost, double salvage, double life, double period, double factor)
        {
            if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || factor <= 0 || period > life)
                return XLError.NumberInvalid;

            // The rate can't take more than the full value in the first period.
            var rate = Math.Min(factor / life, 1);
            var startValue = period <= 1 ? cost : cost * Math.Pow(1 - rate, period - 1);
            var endValue = period <= 1 ? cost * (1 - rate) : cost * Math.Pow(1 - rate, period);

            return Math.Max(startValue - Math.Max(endValue, salvage), 0);
        }

        private static ScalarValue DollarDe(CalcContext ctx, double fractionalDollar, double fraction)
        {
            if (!TryGetDollarFraction(fraction, out var denominator, out var scale, out var error))
                return error;

            var integer = Math.Truncate(fractionalDollar);
            return integer + (fractionalDollar - integer) * scale / denominator;
        }

        private static ScalarValue DollarFr(CalcContext ctx, double decimalDollar, double fraction)
        {
            if (!TryGetDollarFraction(fraction, out var denominator, out var scale, out var error))
                return error;

            var integer = Math.Truncate(decimalDollar);
            return integer + (decimalDollar - integer) * denominator / scale;
        }

        /// <summary>
        /// Get the denominator of a price and the power of ten that moves the numerator after the decimal point. A
        /// denominator from 11 to 100 has a numerator with two digits.
        /// </summary>
        private static bool TryGetDollarFraction(double fraction, out double denominator, out double scale, out XLError error)
        {
            denominator = Math.Truncate(fraction);
            scale = Math.Pow(10, Math.Ceiling(Math.Log10(denominator)));
            error = fraction < 0 ? XLError.NumberInvalid : XLError.DivisionByZero;
            return denominator >= 1;
        }

        private static ScalarValue Effect(CalcContext ctx, double nominalRate, double periodsPerYear)
        {
            periodsPerYear = Math.Truncate(periodsPerYear);
            if (nominalRate <= 0 || periodsPerYear < 1)
                return XLError.NumberInvalid;

            var rate = Math.Pow(1 + nominalRate / periodsPerYear, periodsPerYear) - 1;
            return double.IsInfinity(rate) ? XLError.NumberInvalid : rate;
        }

        private static AnyValue Fv(double rate, double numberOfPayments, double pmt, double presentValue, double type)
        {
            if (numberOfPayments == 0)
                return -presentValue;

            return FvInternal(rate, numberOfPayments, pmt, presentValue, type);
        }

        private static double FvInternal(double rate, double numberOfPayments, double pmt, double presentValue, double type)
        {
            if (rate == 0.0)
                return -(pmt * numberOfPayments + presentValue);

            if (type != 0.0)
                pmt *= (1 + rate);

            return -(pmt * (Math.Pow(1 + rate, numberOfPayments) - 1) / rate + presentValue * Math.Pow(1 + rate, numberOfPayments));
        }

        private static ScalarValue FvSchedule(CalcContext ctx, double principal, AnyValue schedule)
        {
            var futureValue = principal;
            foreach (var value in ctx.GetNonBlankValues(schedule))
            {
                ctx.ThrowIfCancelled();
                if (!value.TryPickNumberOrBlank(out var rate, out var error))
                    return error;

                futureValue *= 1 + rate;
            }

            return futureValue;
        }

        private static AnyValue Ipmt(double rate, double period, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            if (numberOfPayments <= 0 || rate <= -1)
                return XLError.NumberInvalid;

            numberOfPayments = Math.Ceiling(numberOfPayments);

            if (period < 1 || period > numberOfPayments)
                return XLError.NumberInvalid;

            var payment = PmtInternal(rate, numberOfPayments, presentValue, futureValue, type);
            return IpmtInternal(rate, period, payment, presentValue, type);
        }

        private static double IpmtInternal(double rate, double period, double payment, double presentValue, double type)
        {
            if (type != 0.0)
            {
                // The first payment is at the start of the first period, so there is no interest yet.
                if (period <= 1)
                    return 0;

                return FvInternal(rate, period - 1, payment, presentValue, type) * rate / (1 + rate);
            }

            return FvInternal(rate, period - 1, payment, presentValue, type) * rate;
        }

        private static AnyValue Irr(CalcContext ctx, AnyValue values, double guess)
        {
            if (guess <= -1)
                return XLError.IncompatibleValue;

            // Excel returns an error value, but not the error of the only cell.
            if (values.TryPickSingleError(ctx, out var singleError))
                return values.IsError ? singleError : XLError.IncompatibleValue;

            if (!TallyNumbers.Default.Tally(ctx, new[] { values }, new Statistical.ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return error;

            var cashFlows = state.Values;
            if (!cashFlows.Exists(static x => x > 0) || !cashFlows.Exists(static x => x < 0))
                return XLError.NumberInvalid;

            return FindRate(ctx, guess, rate =>
            {
                var value = 0.0;
                var derivative = 0.0;
                for (var i = 0; i < cashFlows.Count; i++)
                {
                    var discount = Math.Pow(1 + rate, i);
                    value += cashFlows[i] / discount;
                    derivative -= i * cashFlows[i] / (discount * (1 + rate));
                }

                return (value, derivative);
            });
        }

        private static ScalarValue IsPmt(CalcContext ctx, double rate, double period, double numberOfPayments, double presentValue)
        {
            if (numberOfPayments == 0)
                return XLError.DivisionByZero;

            return presentValue * rate * (period / numberOfPayments - 1);
        }

        private static AnyValue Mirr(CalcContext ctx, AnyValue values, double financeRate, double reinvestRate)
        {
            if (!TallyNumbers.Default.Tally(ctx, new[] { values }, new Statistical.ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return error;

            // Without an income, the full amount of the payments is lost and Excel returns -100%. Its documentation has the
            // error #DIV/0! for this case.
            var cashFlows = state.Values;
            if (cashFlows.Count < 2 || !cashFlows.Exists(static x => x < 0))
                return XLError.DivisionByZero;

            // The payments use the finance rate to the first period, the income uses the reinvest rate to the last period.
            var lastPeriod = cashFlows.Count - 1;
            var payments = 0.0;
            var income = 0.0;
            for (var i = 0; i <= lastPeriod; i++)
            {
                if (cashFlows[i] < 0)
                    payments += cashFlows[i] / Math.Pow(1 + financeRate, i);
                else
                    income += cashFlows[i] * Math.Pow(1 + reinvestRate, lastPeriod - i);
            }

            // A rate of -100% has no present value.
            if (double.IsInfinity(payments))
                return XLError.DivisionByZero;

            var rate = Math.Pow(-income / payments, 1.0 / lastPeriod) - 1;
            if (double.IsNaN(rate) || double.IsInfinity(rate))
                return XLError.DivisionByZero;

            return rate;
        }

        private static ScalarValue Nominal(CalcContext ctx, double effectiveRate, double periodsPerYear)
        {
            periodsPerYear = Math.Truncate(periodsPerYear);
            if (effectiveRate <= 0 || periodsPerYear < 1)
                return XLError.NumberInvalid;

            return (Math.Pow(1 + effectiveRate, 1 / periodsPerYear) - 1) * periodsPerYear;
        }

        private static AnyValue Nper(double rate, double pmt, double presentValue, double futureValue, double type)
        {
            if (rate == 0.0)
            {
                if (pmt == 0.0)
                    return XLError.NumberInvalid;

                return -(presentValue + futureValue) / pmt;
            }

            if (rate <= -1)
                return XLError.NumberInvalid;

            if (type != 0.0)
                pmt *= (1 + rate);

            // (1 + rate)^nper = (pmt - fv * rate) / (pv * rate + pmt)
            var growth = (pmt - futureValue * rate) / (presentValue * rate + pmt);
            if (!(growth > 0) || double.IsInfinity(growth))
                return XLError.NumberInvalid;

            return Math.Log(growth) / Math.Log(1 + rate);
        }

        private static AnyValue Npv(CalcContext ctx, double rate, AnyValue[] values)
        {
            if (rate == -1)
                return XLError.DivisionByZero;

            if (!TallyNumbers.Default.Tally(ctx, values, new NpvState(rate, 0, 0)).TryPickT0(out var state, out var error))
                return error;

            return state.Sum;
        }

        private static ScalarValue PDuration(CalcContext ctx, double rate, double presentValue, double futureValue)
        {
            if (rate <= 0 || presentValue <= 0 || futureValue <= 0)
                return XLError.NumberInvalid;

            return (Math.Log(futureValue) - Math.Log(presentValue)) / XLMath.LogOnePlus(rate);
        }

        private static AnyValue Pmt(double rate, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            if (numberOfPayments == 0 || rate <= -1)
                return XLError.NumberInvalid;

            return PmtInternal(rate, numberOfPayments, presentValue, futureValue, type);
        }

        private static double PmtInternal(double rate, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            if (rate == 0.0)
                return -(presentValue + futureValue) / numberOfPayments;

            const int paymentAtTheEndOfPeriod = 0;
            const int paymentAtTheBeginningOfPeriod = 1;
            var timingOffset = type != 0.0 ? paymentAtTheBeginningOfPeriod : paymentAtTheEndOfPeriod;

            return (-futureValue - presentValue * Math.Pow(1.0 + rate, numberOfPayments)) /
               (1 + rate * timingOffset) / ((Math.Pow(1.0 + rate, numberOfPayments) - 1) / rate);
        }

        private static AnyValue Ppmt(double rate, double period, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            if (numberOfPayments <= 0 || rate <= -1)
                return XLError.NumberInvalid;

            numberOfPayments = Math.Ceiling(numberOfPayments);

            if (period < 1 || period > numberOfPayments)
                return XLError.NumberInvalid;

            var payment = PmtInternal(rate, numberOfPayments, presentValue, futureValue, type);
            return payment - IpmtInternal(rate, period, payment, presentValue, type);
        }

        private static AnyValue Pv(double rate, double numberOfPayments, double pmt, double futureValue, double type)
        {
            if (rate <= -1)
                return XLError.NumberInvalid;

            if (rate == 0.0)
                return -(futureValue + pmt * numberOfPayments);

            if (type != 0.0)
                pmt *= (1 + rate);

            // A growth that is too small for a double is a divisor of zero.
            var growth = Math.Pow(1 + rate, numberOfPayments);
            if (growth == 0)
                return XLError.DivisionByZero;

            var presentValue = -(futureValue + pmt * (growth - 1) / rate) / growth;
            if (double.IsNaN(presentValue) || double.IsInfinity(presentValue))
                return XLError.NumberInvalid;

            return presentValue;
        }

        private static AnyValue Rate(CalcContext ctx, double numberOfPayments, double pmt, double presentValue, double futureValue, double type, double guess)
        {
            if (guess <= -1)
                return XLError.IncompatibleValue;

            if (numberOfPayments <= 0)
                return XLError.NumberInvalid;

            // Amounts with the same sign can't have the sum zero for a rate greater than -1.
            var hasPositiveAmount = pmt > 0 || presentValue > 0 || futureValue > 0;
            var hasNegativeAmount = pmt < 0 || presentValue < 0 || futureValue < 0;
            if (!hasPositiveAmount || !hasNegativeAmount)
                return XLError.NumberInvalid;

            // Without a value for the guess, the secant method can't start or continue.
            var timing = type != 0.0 ? 1 : 0;
            var size = Math.Max(Math.Abs(pmt), Math.Max(Math.Abs(presentValue), Math.Abs(futureValue)));
            if (!TryFindRateBySecants(ctx, guess, GetFutureValue, Accuracy * Math.Min(1, size), out var result))
            {
                // The equation of the present value has the same roots and the same signs, but its values are not large
                // for a positive rate.
                result = FindRateNearGuess(ctx, guess, rate =>
                {
                    var (first, second, third) = GetTerms(rate);

                    // The terms are zero only when they are too small for a double. So their sum has no sign.
                    return first == 0 && second == 0 && third == 0 ? double.NaN : first + second + third;
                });
            }

            return IsRoot(result) ? result.ToAnyValue() : XLError.NumberInvalid;

            // pv * (1 + rate)^nper + pmt * (1 + rate * type) * ((1 + rate)^nper - 1) / rate + fv
            double GetFutureValue(double rate)
            {
                if (Math.Abs(rate) < MinSeriesRate)
                {
                    // The perpetuity is too large here, so the difference has no digits of the rate.
                    var valueAtZero = presentValue + pmt * numberOfPayments + futureValue;
                    var derivativeAtZero = presentValue * numberOfPayments + pmt * (numberOfPayments * (numberOfPayments - 1) / 2 + timing * numberOfPayments);
                    return valueAtZero + derivativeAtZero * rate;
                }

                var growth = Math.Pow(1 + rate, numberOfPayments);
                var perpetuity = pmt * (1 + rate * timing) / rate;
                return growth * (presentValue + perpetuity) - perpetuity + futureValue;
            }

            // The terms of the present value, the payments and the future value.
            (double, double, double) GetTerms(double rate)
            {
                if (rate < -MinSeriesRate)
                {
                    var growth = Math.Pow(1 + rate, numberOfPayments);
                    return (presentValue * growth, pmt * (1 + rate * timing) * (growth - 1) / rate, futureValue);
                }

                // The quotient loses all its digits for a rate near zero, so use the first terms of its series.
                var discount = Math.Pow(1 + rate, -numberOfPayments);
                var annuity = rate < MinSeriesRate
                    ? numberOfPayments - numberOfPayments * (numberOfPayments + 1) / 2 * rate
                    : (1 - discount) / rate;
                return (presentValue, pmt * (1 + rate * timing) * annuity, futureValue * discount);
            }

            // The terms of a root cancel out. If a term is too small for a double, the sign changes, but the other terms
            // stay.
            bool IsRoot(ScalarValue value)
            {
                if (!value.TryPickNumber(out var rate))
                    return false;

                const double maxError = 0.001;
                var (first, second, third) = GetTerms(rate);
                var size = Math.Abs(first) + Math.Abs(second) + Math.Abs(third);
                return size > 0 && Math.Abs(first + second + third) <= maxError * size;
            }
        }

        private static ScalarValue Rri(CalcContext ctx, double numberOfPeriods, double presentValue, double futureValue)
        {
            if (numberOfPeriods <= 0)
                return XLError.NumberInvalid;

            if (presentValue == futureValue)
                return 0;

            if (presentValue == 0)
                return XLError.NumberInvalid;

            return Math.Pow(futureValue / presentValue, 1 / numberOfPeriods) - 1;
        }

        private static ScalarValue Sln(CalcContext ctx, double cost, double salvage, double life)
        {
            if (life == 0)
                return XLError.DivisionByZero;

            return (cost - salvage) / life;
        }

        private static ScalarValue Syd(CalcContext ctx, double cost, double salvage, double life, double period)
        {
            if (salvage < 0 || !IsPositive(life) || !IsPositive(period) || IsPositive(period - life))
                return XLError.NumberInvalid;

            var sumOfYears = XLMath.ToZeroIfSubnormal(life * (life + 1) / 2);
            if (sumOfYears == 0 || !double.IsFinite(sumOfYears))
                return XLError.DivisionByZero;

            // The calculation of the remaining life loses the same digits as Excel for a very long life.
            return XLMath.ToZeroIfSubnormal(XLMath.ToZeroIfSubnormal(cost - salvage) * (life + 1 - period) / sumOfYears);

            static bool IsPositive(double number) => number > 0 && !XLMath.IsZeroAsLogical(number);
        }

        /// <summary>
        /// Excel divides an interval in half until it is short. It does not use the exact root, so the last digits of the
        /// result depend on the guess. The interval also determines which root Excel finds and when it finds none.
        /// </summary>
        private static AnyValue XIrr(CalcContext ctx, AnyValue values, AnyValue dates, double guess)
        {
            if (guess <= -1)
                return XLError.NumberInvalid;

            if (!GetDatedCashFlows(ctx, values, dates, isXnpv: false).TryPickT0(out var cashFlows, out var error))
                return error;

            if (cashFlows.Count == 1)
                return XLError.NoValueAvailable;

            if (!cashFlows.Exists(static x => x.Amount > 0) || !cashFlows.Exists(static x => x.Amount < 0))
                return XLError.NumberInvalid;

            // Amounts of zero at the start have no effect on the rate.
            var first = cashFlows.FindIndex(static x => x.Amount != 0);
            var (firstAmount, firstYears) = cashFlows[first];
            var target = Math.Abs(firstAmount);

            const int maxIterations = 100;
            const double defaultStart = 1e-5;
            var start = guess == 0 ? defaultStart : Math.Abs(guess);
            var iteration = 0;
            double low, high;

            // The interval for a positive rate starts at zero and grows until the present value is small enough.
            var isPositive = guess >= 0 && Math.Abs(GetPresentValue(0)) >= target;
            if (isPositive)
            {
                (low, high) = (0, start);
                while (GetPresentValue(high) > target)
                {
                    if (++iteration >= maxIterations)
                        return XLError.NumberInvalid;

                    (low, high) = (high, 2 * high);
                }
            }
            else
            {
                // For a start of 1 or more, this is the power of a negative number.
                var startValue = GetPresentValue(-start);
                if (!double.IsFinite(startValue))
                    return XLError.NumberInvalid;

                if (startValue > target)
                    (low, high) = (-start, 0);
                else if (start < 1)
                    (low, high) = (-1, -start);
                else
                    return XLError.NumberInvalid;
            }

            for (; iteration < maxIterations; iteration++)
            {
                var half = (high - low) / 2;
                var middle = low + half;
                var value = GetPresentValue(middle);
                if (double.IsNaN(value))
                    return XLError.NumberInvalid;

                // Excel does not check the present value in a positive interval. An interval without a root gives a rate of about 0.
                const double accuracy = 1e-8;
                var isShort = half <= accuracy / 2 + accuracy * Math.Abs(middle);
                if (isShort && (isPositive || Math.Abs(value - target) <= 2 * accuracy * target))
                    return middle;

                if (value > target)
                    low = middle;
                else
                    high = middle;
            }

            return XLError.NumberInvalid;

            // The present value of all amounts after the first one. Its sign is opposite to the sign of the first amount.
            double GetPresentValue(double rate)
            {
                var sum = 0.0;
                for (var i = first + 1; i < cashFlows.Count; i++)
                {
                    ctx.ThrowIfCancelled();
                    var (amount, years) = cashFlows[i];
                    sum += amount / Math.Pow(1 + rate, years - firstYears);
                }

                return firstAmount < 0 ? sum : -sum;
            }
        }

        private static AnyValue XNpv(CalcContext ctx, double rate, AnyValue values, AnyValue dates)
        {
            // Excel does not accept the rate 0. Its documentation does not say this.
            if (rate <= 0)
                return XLError.NumberInvalid;

            if (!GetDatedCashFlows(ctx, values, dates, isXnpv: true).TryPickT0(out var cashFlows, out var error))
                return error;

            var sum = 0.0;
            foreach (var (amount, years) in cashFlows)
            {
                ctx.ThrowIfCancelled();
                sum += amount / Math.Pow(1 + rate, years);
            }

            return sum;
        }

        /// <summary>
        /// Get the cash flows of <c>XIRR</c> and <c>XNPV</c>. A year has 365 days and starts at the first date.
        /// </summary>
        /// <remarks>
        /// <c>XNPV</c> ignores blank cells and cells with a text in the values, but not their dates. <c>XIRR</c> accepts
        /// dates before the first date, although its documentation has the error <c>#NUM!</c> for them.
        /// </remarks>
        private static OneOf<List<(double Amount, double Years)>, XLError> GetDatedCashFlows(CalcContext ctx, AnyValue values, AnyValue dates, bool isXnpv)
        {
            // XIRR uses a blank cell as an amount of 0, so the lists get an item for each cell.
            if (CalcContext.GetItemCount(values) > Array.MaxItems || CalcContext.GetItemCount(dates) > Array.MaxItems)
                return XLError.NumberInvalid;

            var ignoresCells = isXnpv && values.IsReference;
            var amounts = new List<double>();
            foreach (var value in ctx.GetAllValues(values))
            {
                ctx.ThrowIfCancelled();
                if (ignoresCells && (value.IsBlank || value.IsText))
                    continue;

                if (!ToNumber(value).TryPickT0(out var amount, out var error))
                    return error;

                amounts.Add(amount);
            }

            var cashFlows = new List<(double Amount, double Years)>(amounts.Count);
            var firstDate = 0.0;
            foreach (var value in ctx.GetAllValues(dates))
            {
                ctx.ThrowIfCancelled();
                if (!ToNumber(value).TryPickT0(out var date, out var error))
                    return error;

                if (date < 0 || date >= ctx.DateSystemUpperLimit)
                    return XLError.IncompatibleValue;

                date = Math.Truncate(date);
                if (cashFlows.Count == 0)
                    firstDate = date;

                if ((isXnpv && date < firstDate) || cashFlows.Count == amounts.Count)
                    return XLError.NumberInvalid;

                cashFlows.Add((amounts[cashFlows.Count], (date - firstDate) / 365));
            }

            if (cashFlows.Count != amounts.Count)
                return XLError.NumberInvalid;

            return cashFlows;

            OneOf<double, XLError> ToNumber(ScalarValue value)
            {
                return value.IsLogical ? XLError.IncompatibleValue : value.ToNumber(ctx);
            }
        }

        /// <summary>
        /// Find a root of a function by Newton's method, as IRR does in Excel.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="guess">The first estimate of the rate.</param>
        /// <param name="function">The value of the function and its derivative for a rate.</param>
        private static AnyValue FindRate(CalcContext ctx, double guess, Func<double, (double Value, double Derivative)> function)
        {
            var rate = guess;
            for (var iteration = 0; iteration < MaxIterations; iteration++)
            {
                ctx.ThrowIfCancelled();
                var (value, derivative) = function(rate);
                var nextRate = rate - value / derivative;
                if (double.IsNaN(nextRate) || double.IsInfinity(nextRate))
                    return XLError.NumberInvalid;

                if (Math.Abs(nextRate - rate) < Accuracy)
                    return nextRate;

                rate = nextRate;
            }

            return XLError.NumberInvalid;
        }

        /// <summary>
        /// Find a root of a function by the secant method, as RATE does in Excel. The path of the search determines which
        /// root Excel finds and when it finds none.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="guess">The first estimate of the rate.</param>
        /// <param name="function">The function.</param>
        /// <param name="accuracy">The search ends when the value of the function is nearer to zero than this value.</param>
        /// <param name="result">The rate, or <c>#NUM!</c> when the search ends without a root.</param>
        /// <returns><c>false</c> when a value of the function is too large for a double.</returns>
        private static bool TryFindRateBySecants(CalcContext ctx, double guess, Func<double, double> function, double accuracy, out ScalarValue result)
        {
            // The documentation has 20 iterations. Excel finds rates that need more.
            const int maxIterations = 200;
            const double firstStep = 1e-3;

            // The value of a function with large terms can stay above the accuracy. Then the rate does not change.
            const double minStep = 1e-10;

            result = XLError.NumberInvalid;
            var previousRate = guess;
            var previousValue = function(previousRate);
            var rate = previousValue > 0 ? guess - firstStep : guess + firstStep;
            for (var iteration = 0; iteration < maxIterations; iteration++)
            {
                ctx.ThrowIfCancelled();
                if (rate <= -1)
                    return true;

                var value = double.IsFinite(rate) ? function(rate) : double.NaN;
                if (!double.IsFinite(previousValue) || !double.IsFinite(value))
                    return false;

                if (iteration > 0 && (Math.Abs(value) < accuracy || Math.Abs(rate - previousRate) < minStep))
                {
                    result = rate;
                    return true;
                }

                (previousRate, previousValue, rate) = (rate, value, (previousRate * value - rate * previousValue) / (value - previousValue));
            }

            return true;
        }

        /// <summary>
        /// Find the root of a function that is nearest to the guess. The method looks for a change of the sign on both
        /// sides of the guess. Then it divides the interval in half until the rate is exact.
        /// </summary>
        /// <remarks>
        /// The value of the function can be infinite, because its sign is enough. A value that is not a number has no
        /// sign, so the search on that side stops there.
        /// </remarks>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="guess">The estimate of the rate.</param>
        /// <param name="function">A continuous function for each rate greater than -1.</param>
        /// <param name="maxLogarithm">The largest change of the logarithm of 1+rate from the guess to the root.</param>
        internal static ScalarValue FindRateNearGuess(CalcContext ctx, double guess, Func<double, double> function, double maxLogarithm = 20)
        {
            if (guess <= -1)
                return XLError.NumberInvalid;

            var guessValue = function(guess);
            if (double.IsNaN(guessValue))
                return XLError.NumberInvalid;

            if (guessValue == 0)
                return guess;

            // Go through the logarithm of 1+rate, so the steps are short near -1 and long for a large rate.
            const double firstStep = 0.001;
            const double stepGrowth = 1.1;
            var center = Math.Log(1 + guess);
            var isPositive = guessValue > 0;
            var low = guess;
            var high = guess;
            var searchesLow = true;
            var searchesHigh = true;
            for (var distance = firstStep; distance < maxLogarithm && (searchesLow || searchesHigh); distance = distance * stepGrowth + firstStep)
            {
                ctx.ThrowIfCancelled();
                if (searchesHigh)
                {
                    var nextHigh = Math.Exp(center + distance) - 1;
                    var nextValue = double.IsFinite(nextHigh) ? function(nextHigh) : double.NaN;
                    if (double.IsNaN(nextValue))
                        searchesHigh = false;
                    else if (nextValue > 0 != isPositive)
                        return Bisect(high, nextHigh);

                    high = nextHigh;
                }

                if (searchesLow)
                {
                    var nextLow = Math.Exp(center - distance) - 1;
                    var nextValue = nextLow > -1 ? function(nextLow) : double.NaN;
                    if (double.IsNaN(nextValue))
                        searchesLow = false;
                    else if (nextValue > 0 != isPositive)
                        return Bisect(low, nextLow);

                    low = nextLow;
                }
            }

            return XLError.NumberInvalid;

            ScalarValue Bisect(double sameSide, double otherSide)
            {
                // Stop when the interval is as short as the distance of two doubles. The largest double needs fewer than
                // 1100 steps.
                const int maxSteps = 1100;
                for (var step = 0; step < maxSteps && Math.Abs(otherSide - sameSide) > 1e-15 * Math.Max(1, Math.Abs(sameSide)); step++)
                {
                    ctx.ThrowIfCancelled();
                    var middle = sameSide + (otherSide - sameSide) / 2;
                    if (function(middle) > 0 == isPositive)
                        sameSide = middle;
                    else
                        otherSide = middle;
                }

                // The value is not a number when the amounts are too large for a double.
                return double.IsFinite(function(otherSide)) ? otherSide : XLError.NumberInvalid;
            }
        }

        private readonly record struct NpvState(double Rate, double Sum, int Period) : ITallyState<NpvState>
        {
            public NpvState Tally(double number) => new(Rate, Sum + number / Math.Pow(1 + Rate, Period + 1), Period + 1);
        }
    }
}
